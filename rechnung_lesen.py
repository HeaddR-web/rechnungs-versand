"""Rechnungsversand, Teil 1: eine Rechnungs-PDF der Kasse lesen.

Gelesen wird über die Position auf der Seite, nicht über die Reihenfolge im Text:
Der Wert eines Feldes ist das, was in derselben Zeile rechts neben seiner Beschriftung
steht ("F I R M E N N U M M E R" -> Kundennummer, "Rechnungsnummer:", "Datum:",
"Z U  Z A H L E N D E R  B E T R A G"). Vermessen an einer Muster-Kassenrechnung.

Grundsatz: lieber anhalten als raten. Alles, was nicht eindeutig ist, kommt als Eintrag
in "fehler" zurück, und eine Rechnung mit Fehler wird vom Dienst nie verschickt.
- Kopf steht auf mehreren Seiten: alle müssen dieselbe Kunden- und Rechnungsnummer tragen.
- Folgeseiten tragen "R.-Nr: ... vom ... Firma: ...": muss dazu passen.
- Dateiname "<Rechnungsnr>_<Kundennr>_<Name>.pdf": muss dazu passen, wenn er so aufgebaut ist.

Die PDF kommt von außen (USB-Stick): nur normale Dateien, Größen- und Seitengrenze,
jeder Lesefehler wird zu einem Fehler-Eintrag und nie zu einem Absturz.
"""
from __future__ import annotations

import datetime
import hashlib
import io
import os
import re
import stat
import sys
from decimal import Decimal, InvalidOperation
from typing import Any

_HIER = os.path.dirname(os.path.abspath(__file__))
_LIB = os.path.join(_HIER, "lib")
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)

MAX_BYTES = 20 * 1024 * 1024      # eine Rechnung der Kasse hat rund 150 KB
MAX_SEITEN = 300
MAX_STUECKE_SEITE = 5000          # Textstücke je Seite (echte Kassenseite: ~600)
MAX_STUECKE_DATEI = 60000         # Schutz vor präparierten PDFs, die das Programm lahmlegen sollen
MAX_XML = 3 * 1024 * 1024
ZEILEN_TOLERANZ = 4               # Punkte; gemessen: Beschriftung und Wert liegen 0 bis 2 auseinander
SPALTE_EMPFAENGER_BIS = 300       # Punkte von links; rechts davon beginnt der Nummernblock (330)

DATEINAME = re.compile(r"^(\d{1,9})_(\d{1,9})(?:[_ .-].*)?\.pdf$", re.IGNORECASE)
FOLGESEITE = re.compile(r"R\.\s*-?\s*Nr\.?\s*:\s*(\d{1,9})\s+vom\s+(\d{2}\.\d{2}\.\d{4})\s+Firma\s*:\s*(\d{1,9})\b")
# "von 14.09.2026 bis 30.09.2026" (ältere Kasse) oder "vom 03.11.2026 bis 25.11.2026" (neuere Kasse)
ZEITRAUM = re.compile(r"\bvo[nm]\s+(\d{2}\.\d{2}\.\d{4})\s+bis\s+(\d{2}\.\d{2}\.\d{4})\b")
# Rechnungen mit Einzel-Lastschrift haben statt "ZU ZAHLENDER BETRAG" diesen Satz:
# "Den Rechnungsbetrag 129,60 werden wir am 05.10.2026 von Ihrem Konto" (ältere Kasse)
# "Den Rechnungsbetrag 129,60 EUR werden wir am 05.10.2026 von ihrem Konto" (neuere Kasse)
ABBUCHUNG = re.compile(r"Den Rechnungsbetrag\s+(-?\d{1,3}(?:\.\d{3})*,\d{2}|-?\d+,\d{2})\s*(?:EUR|€)?\s+werden wir am\s+"
                       r"(\d{2}\.\d{2}\.\d{4})\s+von [Ii]hrem Konto")
MANDAT = re.compile(r"Mandats-ID\s+([A-Za-z0-9+?/:().,'-]{1,35})\s+vom\s+(\d{2}\.\d{2}\.\d{4})")
KONTO_KUNDE = re.compile(r"IBAN:\s*([A-Z]{2}\d{2}[A-Z0-9]{10,30})\s+BIC:\s*([A-Z0-9]{8,11})\s+abbuchen")
BETRAG = re.compile(r"^-?\d{1,3}(?:\.\d{3})*,\d{2}$|^-?\d+,\d{2}$")
NUR_ZIFFERN = re.compile(r"^\d{1,9}$")
DATUM = re.compile(r"^\d{2}\.\d{2}\.\d{4}$")

# Beschriftungen, verglichen ohne Leerzeichen und in Großbuchstaben (siehe _kompakt). Je Feld eine Menge, weil
# verschiedene Ausgaben derselben Kasse sie leicht anders drucken: "Datum:" / "Rechnungsdatum :",
# "R E C H N U N G S B E T R A G" mit oder ohne Doppelpunkt. Der Doppelpunkt ist nur dort Pflicht, wo das Wort
# auch anderswo allein steht (z. B. "Datum" als Spaltenkopf im Lieferschein). Gelesen wird ohnehin nur ein Wert,
# der zum Feld passt (Ziffern, Datum, Betrag); alles andere wird zum Fehler und hält die Rechnung an.
M_KUNDE = frozenset({"FIRMENNUMMER", "FIRMENNUMMER:"})
M_RECHNUNG = frozenset({"RECHNUNGSNUMMER:", "RECHNUNGS-NR.:", "RECHNUNGS-NR:", "RECHNUNGSNR.:", "RECHNUNGSNR:"})
M_DATUM = frozenset({"DATUM:", "RECHNUNGSDATUM:"})
M_ZAHLBETRAG = frozenset({"ZUZAHLENDERBETRAG", "ZUZAHLENDERBETRAG:"})
M_RECHNUNGSBETRAG = frozenset({"RECHNUNGSBETRAG", "RECHNUNGSBETRAG:"})
ANREDEN = {"FIRMA", "HERRN", "HERR", "FRAU", "EHELEUTE", "FAMILIE"}   # Zeile über dem Namen im Anschriftfeld


# Eine Seite: Textstücke als (Höhe, Abstand von links, Text). Zeile: Höhe und ihre Stücke von links nach rechts.
Stuecke = list[tuple[float, float, str]]
Zeilen = list[tuple[float, list[tuple[float, str]]]]


class _Stueck(tuple):
    """(y, x, text) wie bisher, dazu die Schriftgröße (0 = unbekannt). Entpacken mit y, x, t = s geht weiter."""
    groesse = 0.0


def _kompakt(text: str) -> str:
    return re.sub(r"\s+", "", text).upper()


def nummer(text: str) -> str:
    """'000042' -> '42'. Kunden- und Rechnungsnummern werden ohne führende Nullen verglichen."""
    return str(int(text))


def datum_ok(text: str) -> bool:
    if not DATUM.match(text or ""):
        return False
    try:
        datetime.datetime.strptime(text, "%d.%m.%Y")
    except ValueError:
        return False
    return True


def betrag_zahl(text: str) -> Decimal | None:
    """'1.234,56' -> Decimal('1234.56'); None, wenn es kein Betrag ist."""
    if not BETRAG.match(text or ""):
        return None
    try:
        return Decimal(text.replace(".", "").replace(",", "."))
    except InvalidOperation:
        return None


def datei_bytes(pfad: str) -> tuple[bytes, None] | tuple[None, str]:
    """Liest die Datei einmal ganz. Gibt (bytes, None) oder (None, Fehlertext) zurück."""
    try:
        st = os.lstat(pfad)
    except OSError as e:
        return None, "Datei nicht lesbar (%s)" % (e.strerror or "Fehler")
    if not stat.S_ISREG(st.st_mode):
        return None, "keine normale Datei (Verknüpfung oder Ordner)"
    if st.st_size == 0:
        return None, "Datei ist leer"
    if st.st_size > MAX_BYTES:
        return None, "Datei ist größer als %d MB" % (MAX_BYTES // (1024 * 1024))
    try:
        with open(pfad, "rb") as f:
            roh = f.read(MAX_BYTES + 1)
    except OSError as e:
        return None, "Datei nicht lesbar (%s)" % (e.strerror or "Fehler")
    if len(roh) > MAX_BYTES:
        return None, "Datei ist größer als %d MB" % (MAX_BYTES // (1024 * 1024))
    return roh, None


def _seiten_stuecke(roh: bytes) -> list[Stuecke]:
    """PDF-Bytes -> Liste je Seite mit (y, x, text). Wirft ValueError mit lesbarem Grund."""
    try:
        from pypdf import PdfReader
    except ImportError:
        raise ValueError("Programmteil pypdf fehlt (Ordner lib unvollständig)") from None
    try:
        leser = PdfReader(io.BytesIO(roh))
        if leser.is_encrypted:
            raise ValueError("PDF ist mit Passwort geschützt")
        anzahl = len(leser.pages)
        if anzahl == 0:
            raise ValueError("PDF hat keine Seiten")
        if anzahl > MAX_SEITEN:
            raise ValueError("PDF hat mehr als %d Seiten" % MAX_SEITEN)
        seiten, gesamt = [], 0
        for seite in leser.pages:
            stuecke: Stuecke = []

            def besucher(text: str, cm: list[float], tm: list[float], font_dict: Any, font_size: float,
                         _s: list[Any] = stuecke) -> None:
                t = (text or "").strip()
                if t and len(_s) <= MAX_STUECKE_SEITE:
                    try:
                        s = _Stueck((float(tm[5]), float(tm[4]), t[:500]))
                    except (TypeError, ValueError, IndexError):
                        return
                    try:
                        s.groesse = round(abs(float(font_size) * float(tm[3] or 1)), 1)
                    except (TypeError, ValueError, IndexError):
                        pass
                    _s.append(s)

            seite.extract_text(visitor_text=besucher)
            gesamt += len(stuecke)
            if len(stuecke) > MAX_STUECKE_SEITE or gesamt > MAX_STUECKE_DATEI:
                raise ValueError("PDF enthält ungewöhnlich viel Text (keine normale Rechnung)")
            seiten.append(stuecke)
        return seiten
    except ValueError:
        raise
    except Exception as e:
        raise ValueError("PDF nicht lesbar (%s)" % type(e).__name__) from e


def _zeilen(stuecke: Stuecke) -> list[Any]:
    """Stücke zu Zeilen bündeln (gleiche Höhe), je Zeile von links nach rechts."""
    zeilen: list[Any] = []
    for y, x, t in sorted(stuecke, key=lambda s: (-s[0], s[1])):
        if zeilen and abs(zeilen[-1][0] - y) <= ZEILEN_TOLERANZ:
            zeilen[-1][1].append((x, t))
        else:
            zeilen.append([y, [(x, t)]])
    for z in zeilen:
        z[1].sort()
    return zeilen


def _werte_neben(stuecke: Stuecke, marken: frozenset[str]) -> list[str]:
    """Alle Werte, die in derselben Zeile rechts neben einer der Beschriftungen 'marken' stehen."""
    werte = []
    for y, x, t in stuecke:
        if _kompakt(t) not in marken:
            continue
        rechts = sorted((x2, t2) for y2, x2, t2 in stuecke
                        if abs(y2 - y) <= ZEILEN_TOLERANZ and x2 > x)
        werte.append(" ".join(t2 for _, t2 in rechts).strip())
    return werte


def _empfaenger(stuecke: Stuecke) -> list[str]:
    """Anschriftfeld links neben dem Nummernblock.

    Unten endet es auf Höhe des Nummernblocks (Kunden- bzw. Rechnungsnummer). Oben endet es an der klein gedruckten
    Absenderzeile des Fensterumschlags: Die gehört der Station selbst und darf nie als Empfänger gelten, sonst
    passte z. B. ein Kunde namens "Muster" zu jeder Rechnung der Station Muster. Ältere Kasse: Anschrift beginnt auf
    Höhe der Rechnungsnummer. Neuere Kasse: Sie beginnt höher ("Firma", Name, Straße), auf Höhe der Nummern steht
    nur noch der Ort. Deshalb geht es nur dann nach oben weiter, wenn dort höchstens eine Zeile steht; bei der
    älteren Kasse bleibt alles wie bisher. Ohne bekannte Schriftgrößen geht es nie nach oben weiter."""
    y_k = [y for y, x, t in stuecke if _kompakt(t) in M_KUNDE]
    y_r = [y for y, x, t in stuecke if _kompakt(t) in M_RECHNUNG]
    if len(y_k) != 1 or len(y_r) != 1:
        return []
    unten, oben = min(y_k[0], y_r[0]), max(y_k[0], y_r[0])
    links = [s for s in stuecke if s[1] < SPALTE_EMPFAENGER_BIS and s[0] >= unten - ZEILEN_TOLERANZ]
    block = [s for s in links if s[0] <= oben + ZEILEN_TOLERANZ]
    groessen = [getattr(s, "groesse", 0) for s in block]
    if block and all(groessen) and len(_zeilen(block)) < 2:
        schrift = max(groessen)
        # nach oben weiter, solange die Zeilen dicht folgen und in Anschrift-Größe gedruckt sind
        darueber = sorted((s for s in links if s[0] > oben + ZEILEN_TOLERANZ), key=lambda s: s[0])
        grenze = max(s[0] for s in block)
        for y in sorted(z[0] for z in _zeilen(darueber)):
            zeile = [s for s in darueber if abs(s[0] - y) <= ZEILEN_TOLERANZ]
            if y - grenze > 30 or y > oben + 80 or any(getattr(s, "groesse", 0) < schrift - 1 for s in zeile):
                break
            block += zeile
            grenze = y
    return [" ".join(t for _, t in z[1]) for z in _zeilen(block)]


def lies_seiten(seiten: list[Stuecke], dateiname: str) -> dict[str, Any]:
    """Kern ohne Dateizugriff: Seiten-Stücke plus Dateiname -> Ergebnis.

    Ergebnis: dict mit rechnungsnummer, kundennummer, datum, von, bis, betrag (Text wie
    auf der Rechnung), empfaenger (Zeilen), seiten, fehler (Liste), hinweise (Liste).
    """
    fehler, hinweise = [], []
    kunden, rechnungen, daten = set(), set(), set()
    zahlbetraege, rechnungsbetraege, zeitraeume, abbuchungen = [], [], [], []
    empfaenger: list[str] = []
    anzeige: dict[str, str] = {}                   # Rechnungsnummer so, wie sie gedruckt ist (mit Nullen)
    kopfseiten = 0

    for nr, stuecke in enumerate(seiten, 1):
        k = _werte_neben(stuecke, M_KUNDE)
        r = _werte_neben(stuecke, M_RECHNUNG)
        d = _werte_neben(stuecke, M_DATUM)
        if k or r:
            kopfseiten += 1
            if len(k) != 1 or len(r) != 1:
                fehler.append("Seite %d: Kopf unvollständig oder doppelt" % nr)
            for w in k:
                if NUR_ZIFFERN.match(w):
                    kunden.add(nummer(w))
                else:
                    fehler.append("Seite %d: Kundennummer nicht lesbar (%r)" % (nr, w[:30]))
            for w in r:
                if NUR_ZIFFERN.match(w):
                    rechnungen.add(nummer(w))
                    anzeige.setdefault(nummer(w), w)
                else:
                    fehler.append("Seite %d: Rechnungsnummer nicht lesbar (%r)" % (nr, w[:30]))
            for w in d:
                if datum_ok(w):
                    daten.add(w)
                else:
                    fehler.append("Seite %d: Rechnungsdatum nicht lesbar (%r)" % (nr, w[:30]))
            if not empfaenger:
                empfaenger = _empfaenger(stuecke)
        zugeordnet = bool(k or r)
        for w in _werte_neben(stuecke, M_ZAHLBETRAG):
            zahlbetraege.append((nr, w))
        for w in _werte_neben(stuecke, M_RECHNUNGSBETRAG):
            rechnungsbetraege.append((nr, w))
        for z in _zeilen(stuecke):
            zeile = " ".join(t for _, t in z[1])
            m = FOLGESEITE.search(zeile)
            if m:
                zugeordnet = True
                rechnungen.add(nummer(m.group(1)))
                kunden.add(nummer(m.group(3)))
                if datum_ok(m.group(2)):
                    daten.add(m.group(2))
                else:
                    fehler.append("Seite %d: Datum der Folgeseite nicht lesbar" % nr)
            m = ZEITRAUM.search(zeile)
            if m:
                zeitraeume.append((m.group(1), m.group(2)))
            m = ABBUCHUNG.search(zeile)
            if m:
                abbuchungen.append((m.group(1), m.group(2)))
        if not zugeordnet and any(seiten):
            # Eine Seite ohne Kopf und ohne Folgeseiten-Zeile kann zu einem anderen Kunden
            # gehören (angehängter Scan). Dann geht die ganze Datei nicht raus.
            fehler.append("Seite %d: gehört erkennbar zu keiner Rechnung (kein Kopf, keine Folgeseiten-Zeile)" % nr)

    if not any(seiten):
        fehler.append("PDF enthält keinen lesbaren Text (Scan oder Bild?)")
    elif kopfseiten == 0:
        fehler.append("kein Rechnungskopf gefunden (anderes Formular?)")

    if len(kunden) > 1:
        fehler.append("mehrere Kundennummern in einer Datei: %s" % ", ".join(sorted(kunden)))
    if len(rechnungen) > 1:
        fehler.append("mehrere Rechnungsnummern in einer Datei: %s" % ", ".join(sorted(rechnungen)))
    if len(daten) > 1:
        fehler.append("mehrere Rechnungsdaten in einer Datei: %s" % ", ".join(sorted(daten)))
    if not kunden and kopfseiten:
        fehler.append("Kundennummer nicht gefunden")
    if not rechnungen and kopfseiten:
        fehler.append("Rechnungsnummer nicht gefunden")
    if not daten and kopfseiten:
        fehler.append("Rechnungsdatum nicht gefunden")

    kunde = sorted(kunden)[0] if len(kunden) == 1 else ""
    rechnung = sorted(rechnungen)[0] if len(rechnungen) == 1 else ""
    datum = sorted(daten)[0] if len(daten) == 1 else ""

    betrag = ""
    abbuchung = {}
    if len(abbuchungen) > 1:
        fehler.append("mehrere Abbuchungs-Sätze in einer Datei (mehrere Rechnungen?)")
    elif abbuchungen:
        abbuchung = {"betrag": abbuchungen[0][0], "datum": abbuchungen[0][1]}
    if len(zahlbetraege) == 1 and betrag_zahl(zahlbetraege[0][1]) is not None:
        betrag = zahlbetraege[0][1]
        if (betrag_zahl(betrag) or 0) < 0:
            hinweise.append("Zahlbetrag ist negativ (Gutschrift?)")
        gleich = [w for _, w in rechnungsbetraege if betrag_zahl(w) is not None]
        if len(gleich) == 1 and betrag_zahl(gleich[0]) != betrag_zahl(betrag):
            hinweise.append("Rechnungsbetrag %s und Zahlbetrag %s weichen ab" % (gleich[0], betrag))
        if abbuchung and betrag_zahl(abbuchung["betrag"]) != betrag_zahl(betrag):
            fehler.append("Abbuchungsbetrag %s ≠ Zahlbetrag %s" % (abbuchung["betrag"], betrag))
    elif not zahlbetraege:
        # Einzel-Lastschrift: keine Zeile "ZU ZAHLENDER BETRAG". Dann gilt der Rechnungsbetrag – aber
        # nur, wenn der Abbuchungs-Satz genau denselben Betrag nennt (zwei unabhängige Stellen).
        gleich = [w for _, w in rechnungsbetraege if betrag_zahl(w) is not None]
        if len(gleich) == 1 and len(rechnungsbetraege) == 1 and abbuchung:
            if betrag_zahl(gleich[0]) == betrag_zahl(abbuchung["betrag"]):
                betrag = gleich[0]
                if (betrag_zahl(betrag) or 0) < 0:
                    hinweise.append("Zahlbetrag ist negativ (Gutschrift?)")
            else:
                fehler.append("Rechnungsbetrag %s und Abbuchungsbetrag %s weichen ab" % (gleich[0], abbuchung["betrag"]))
        elif len(rechnungsbetraege) > 1:
            fehler.append("mehrere Rechnungsbeträge in einer Datei (mehrere Rechnungen?)")
        elif kopfseiten:
            fehler.append("Zahlbetrag nicht gefunden (Rechnungsseite fehlt?)")
    elif len(zahlbetraege) > 1:
        fehler.append("mehrere Zahlbeträge in einer Datei (mehrere Rechnungen?)")
    else:
        fehler.append("Zahlbetrag nicht lesbar (%r)" % zahlbetraege[0][1][:30])

    von = bis = ""
    eindeutig = sorted(set(zeitraeume))
    if len(eindeutig) == 1 and datum_ok(eindeutig[0][0]) and datum_ok(eindeutig[0][1]):
        von, bis = eindeutig[0]
    elif len(eindeutig) > 1:
        hinweise.append("mehrere Leistungszeiträume gefunden, keiner übernommen")
    elif kopfseiten:
        hinweise.append("Leistungszeitraum nicht gefunden")

    m = DATEINAME.match(dateiname or "")
    if m:
        if rechnung and nummer(m.group(1)) != rechnung:
            fehler.append("Dateiname sagt Rechnung %s, in der PDF steht %s"
                          % (nummer(m.group(1)), rechnung))
        if kunde and nummer(m.group(2)) != kunde:
            fehler.append("Dateiname sagt Kunde %s, in der PDF steht %s"
                          % (nummer(m.group(2)), kunde))
    else:
        hinweise.append("Dateiname ohne Nummern, nur die PDF selbst wurde geprüft")

    return {
        "rechnungsnummer": rechnung, "rechnungsnummer_anzeige": anzeige.get(rechnung, rechnung),
        "kundennummer": kunde, "datum": datum,
        "von": von, "bis": bis, "betrag": betrag,
        "empfaenger": empfaenger, "seiten": len(seiten),
        "abbuchung": abbuchung,
        "fehler": fehler, "hinweise": hinweise,
    }


# ---------- Details für die E-Rechnung (Kassen-Format) ----------
# Liest alles, was eine E-Rechnung (EN 16931) braucht: jede Lieferschein-Position, die
# Steueraufteilung der Rechnungsseite, Verkäufer- und Zahlungsangaben aus der Fußzeile.
# Nichts wird geschätzt: Passt eine Summe nicht auf den Cent, ist die E-Rechnung nicht möglich.

P_ZEILE_BELEG = re.compile(r"^\d{6}$")
P_TAG = re.compile(r"^(\d{2})\.(\d{2})\.$")
P_PREIS = re.compile(r"^-?\d{1,6},\d{3}$")
P_MENGE = re.compile(r"^-?\d{1,7}(?:,\d{1,3})?$")
P_LEGENDE = re.compile(r"\b([A-F])=\s*(\d{1,2},\d{2})%")
P_MWST = re.compile(r"^MwSt\.?\s+([A-F])\s+(\d{1,2},\d{2})\s*%$", re.I)        # "MwSt A 19,00%" / "MwSt. A 19,00%"
# Steuernummer der Station. Ältere Kasse: "Steuer-Nr. Station: 111/222/33333    Steuernummer der Ölgesellschaft: …".
# Neuere Kasse: "StNr. > : 111 222 33333" (">" = Station, wie bei den Shop-Positionen) und "StNr. # : UID:DE…"
# ("#" = Ölgesellschaft, wie bei den Kraftstoff-Positionen). Die Nummer mit "#" gehört NIE der Station.
P_STNR_STATION = re.compile(r"^(?:Steuer-?\s*Nr\.?\s*Station\s*:|St\.?\s*-?\s*Nr\.?\s*>\s*:)\s*(.+)$", re.I)
P_PLZ = re.compile(r"^(\d{5})\s+(.+)$")
KATEGORIEN_ERLAUBT = {"GESAMTSUMMESHOP", "SONSTIGES", "BARANTEIL", "GESAMTSUMMEZUBEHÖR/TEILE"}
KRAFTSTOFF = re.compile(r"kraftstoff|diesel|super\b|super\s*plus|benzin|e10\b|e5\b|lpg|autogas|adblue|schmierstoff|motor[öo]l", re.I)


def _dez(text: str) -> Decimal:
    return Decimal(text.replace(".", "").replace(",", "."))


def _zeilentexte(stuecke: Stuecke) -> Zeilen:
    return [(z[0], [(x, t) for x, t in z[1]]) for z in _zeilen(stuecke)]


ZAHLUNGSWOERTER = ("SEPA", "MANDATSREFERENZ", "MANDATS-ID", "ZAHLBAR", "ÜBERWEIS", "ABBUCHEN")


def _lies_position(teile: list[tuple[float, str]], x_bez: float, seite: int) -> dict[str, Any] | None:
    """Eine Lieferschein-Zeile -> Position, oder None, wenn ein Pflichtfeld fehlt."""
    i_preis = next((i for i, (_, t) in enumerate(teile) if P_PREIS.match(t)), None)
    if i_preis is None:
        return None
    i_typ = next((i for i, (_, t) in enumerate(teile) if i > i_preis and re.match(r"^[A-F]$", t)), None)
    tag = next((t for _, t in teile if P_TAG.match(t)), None)
    if i_typ is None or tag is None:
        return None
    betrag = betrag_zahl(teile[i_typ - 1][1])
    menge = [t for _, t in teile[i_preis + 1:i_typ - 1]]
    bez = " ".join(t for x, t in teile[:i_preis] if x >= x_bez - 3)
    if len(menge) != 1 or not P_MENGE.match(menge[0]) or betrag is None or not bez:
        return None
    vor = [t for x, t in teile[:i_preis] if x < x_bez - 3]
    return {
        "beleg": teile[0][1], "tag": tag, "artnr": vor[-1] if vor and re.match(r"^\d{1,14}$", vor[-1]) else "",
        "bezeichnung": bez, "preis": _dez(teile[i_preis][1]), "menge": _dez(menge[0]), "betrag": betrag,
        "typ": teile[i_typ][1], "seite": seite,
    }


def _ist_rechnungsseite(stuecke: Stuecke) -> bool:
    texte = [_kompakt(t) for _, _, t in stuecke]
    return any(t.startswith("RECHNUNG-") for t in texte) and any(t in M_ZAHLBETRAG | M_RECHNUNGSBETRAG for t in texte)


def _lies_positionen(zeilen: Zeilen, seite: int, fehler: list[str]) -> list[dict[str, Any]]:
    """Alle Positionen einer Lieferschein-Seite. Seiten ohne Spaltenkopf (Bezeichnung, Preis) haben keine."""
    kopfzeile = next((teile for _, teile in zeilen if {"Bezeichnung", "Preis"} <= {t for _, t in teile}), None)
    if not kopfzeile:
        return []
    x_bez = next(x for x, t in kopfzeile if t == "Bezeichnung")
    positionen = []
    for _, teile in zeilen:
        if not teile or not P_ZEILE_BELEG.match(teile[0][1]):
            continue
        p = _lies_position(teile, x_bez, seite)
        if p:
            positionen.append(p)
        else:
            fehler.append("Seite %d: Position nicht lesbar (%s)" % (seite, " ".join(t for _, t in teile)[:60]))
    return positionen


def _lies_kategorien(zeilen: Zeilen) -> list[tuple[str, Decimal]]:
    """Summenzeilen zwischen "Betrag EUR" und "Gesamtsumme Waren" -> [(Beschriftung, Betrag)]."""
    kategorien, im_block = [], False
    for _, teile in zeilen:
        if _kompakt(" ".join(t for _, t in teile)) == "BETRAGEUR":
            im_block = True
        elif im_block:
            if _kompakt(teile[0][1]).startswith("GESAMTSUMMEWAREN"):
                break
            wert = betrag_zahl(teile[-1][1])
            if wert is not None:
                kategorien.append((teile[0][1], wert))
    return kategorien


def _lies_mwst(zeilen: Zeilen) -> dict[str, dict[str, Decimal]]:
    """Steueraufteilung -> {Typ: {"satz", "netto", "steuer", "brutto"}} (nur, was wirklich dasteht)."""
    felder = {"GESAMTSUMMEVERKAUFOHNE": "netto", "GESAMTSUMME": "steuer", "GESAMTSUMMEVERKAUFINCL.": "brutto"}
    mwst: dict[str, dict[str, Decimal]] = {}
    for _, teile in zeilen:
        if len(teile) < 3:
            continue
        m, wert = P_MWST.match(teile[1][1].strip()), betrag_zahl(teile[-1][1])
        feld = felder.get(_kompakt(teile[0][1]))
        if m and wert is not None and feld:
            mwst.setdefault(m.group(1), {"satz": _dez(m.group(2))})[feld] = wert
    return mwst


def _lies_zahlung(zeilen: Zeilen, verkaeufer: dict[str, Any], fehler: list[str]) -> None:
    """Lastschrift, Mandat, Konto des Kunden und der Zahlungstext."""
    zahl_text = []
    for _, teile in zeilen:
        text = " ".join(t for _, t in teile)
        k = _kompakt(text)
        if k == "BETRAGEUR":
            continue
        if "SEPA-LASTSCHRIFT" in k or ABBUCHUNG.search(text):
            verkaeufer["lastschrift"] = True
        # Einzel-Lastschrift: Mandat und Konto des Kunden stehen ausdrücklich auf der Rechnung
        m = MANDAT.search(text)
        if m:
            if verkaeufer["mandat"] and verkaeufer["mandat"] != m.group(1):
                fehler.append("zwei verschiedene Mandats-IDs auf der Rechnungsseite")
            verkaeufer["mandat"] = m.group(1)
        m = KONTO_KUNDE.search(text)
        if m:
            verkaeufer["kunde_iban"] = m.group(1)
        if any(w in k for w in ZAHLUNGSWOERTER) or ABBUCHUNG.search(text):
            zahl_text.append(text.strip())
    verkaeufer["zahlungstext"] = " ".join(zahl_text)[:500]


def _lies_stammdaten(zeilen: Zeilen, verkaeufer: dict[str, Any]) -> None:
    """Name (oberste Zeile), Steuernummern, Gläubiger-ID, Mail und die Anschrift links unten."""
    oben = max(y for y, _ in zeilen)
    fuss_links = []
    for y, teile in zeilen:
        if y == oben:
            verkaeufer["name"] = " ".join(t for _, t in teile)
        for x, t in teile:
            tt = t.strip()
            m = P_STNR_STATION.match(tt)
            if m:
                nr = re.split(r"\s{2,}|Steuernummer der", m.group(1))[0].strip()
                if re.match(r"^\d[\d /]{6,18}\d$", nr):
                    verkaeufer["steuernummer"] = nr
            m = re.search(r"UCI\s*-\s*Nr\.:\s*(DE\d{2}ZZZ\d{11})", tt)
            if m:
                verkaeufer["glaeubiger_id"] = m.group(1)
            if re.match(r"^[\w.+-]+@[\w-]+\.[\w.]+$", tt):
                verkaeufer["email"] = tt
            m = re.search(r"USt-?Id(?:Nr)?\.?:?\s*(DE\d{9})", tt)
            if m:
                verkaeufer["ust_id"] = m.group(1)
            if x < 160 and y < 120:
                fuss_links.append((y, tt))
    for _, t in sorted(fuss_links, reverse=True):
        m = P_PLZ.match(t)
        if m and not verkaeufer["plz"]:
            verkaeufer["plz"], verkaeufer["ort"] = m.group(1), m.group(2)
        elif re.search(r"\d", t) and not verkaeufer["strasse"] and not re.match(r"^St(?:euer|\.?\s*-?\s*Nr)", t):
            verkaeufer["strasse"] = t


def _wert_unter(stuecke: Stuecke, marke: str) -> str:
    """Wert direkt unter einer Beschriftung (gleiche Spalte, nächste Zeile darunter)."""
    for y, x, t in stuecke:
        if _kompakt(t) == marke:
            drunter = sorted((y - y2, t2.strip()) for y2, x2, t2 in stuecke
                             if abs(x2 - x) <= 6 and 0 < y - y2 <= 20)
            if drunter:
                return drunter[0][1]
    return ""


def _wert_daneben(stuecke: Stuecke, marke: str) -> str:
    """Neuere Kasse: Beschriftung und Wert in einem Stück ("IBAN: DE89…"), nur in der Fußzeile. Die Zeile mit
    dem Konto des Kunden ("IBAN: … BIC: … abbuchen.") passt nicht, weil dort mehr steht."""
    werte = {m.group(1) for y, _, t in stuecke if y < 130
             for m in [re.match(r"^" + marke + r"\s*([A-Z0-9 ]{8,40})$", t.strip())] if m}
    return werte.pop() if len(werte) == 1 else ""


def _lies_bank(stuecke: Stuecke, verkaeufer: dict[str, Any]) -> None:
    iban = re.sub(r"\s", "", _wert_unter(stuecke, "IBAN:") or _wert_daneben(stuecke, "IBAN:"))
    bic = re.sub(r"\s", "", _wert_unter(stuecke, "BIC:") or _wert_daneben(stuecke, "BIC:"))
    if re.match(r"^[A-Z]{2}\d{2}[A-Z0-9]{10,30}$", iban):
        verkaeufer["iban"] = iban
    if re.match(r"^[A-Z]{6}[A-Z0-9]{2}(?:[A-Z0-9]{3})?$", bic):
        verkaeufer["bic"] = bic


def _lies_kaeufer(zeilen: list[str]) -> dict[str, Any]:
    """Anschriftenfeld -> Name, Straße, PLZ, Ort."""
    kaeufer = {"name": "", "strasse": "", "plz": "", "ort": ""}
    treffer = [(i, m) for i, m in enumerate(P_PLZ.match(z) for z in zeilen) if m]
    if not treffer:
        return kaeufer
    i_plz, m = treffer[-1]
    kaeufer["plz"], kaeufer["ort"] = m.groups()
    namen = list(zeilen[:i_plz])
    if len(namen) > 1 and _kompakt(namen[0]) in ANREDEN:     # "Firma" / "Herrn" über dem Namen
        namen.pop(0)
    if namen and re.search(r"\d", namen[-1]):
        kaeufer["strasse"] = namen.pop()
    kaeufer["name"] = " ".join(namen)
    return kaeufer


def _pruefe_kraftstoff(kategorien: list[tuple[str, Decimal]], positionen: list[dict[str, Any]]) -> list[str]:
    fehler = []
    for label, _ in kategorien:
        if _kompakt(label) not in KATEGORIEN_ERLAUBT:
            if KRAFTSTOFF.search(label):
                fehler.append("enthält Kraftstoff („%s“): der wird im Namen der Ölgesellschaft verkauft, "
                              "dafür darf diese E-Rechnung nicht die Station als Verkäufer nennen" % label)
            else:
                fehler.append("unbekannte Summenzeile „%s“ auf der Rechnungsseite" % label)
    for p in positionen:
        if KRAFTSTOFF.search(p["bezeichnung"]):
            fehler.append("Position „%s“ ist Kraftstoff (Verkauf im Namen der Ölgesellschaft)" % p["bezeichnung"])
            break
    return fehler


def _pruefe_summen(positionen: list[dict[str, Any]], raten: dict[str, Decimal], mwst: dict[str, dict[str, Decimal]],
                   zahlbetrag_text: str | None) -> list[str]:
    """Rechnet die Rechnung nach: Positionen gegen Steueraufteilung, Steuer gegen Satz, alles gegen den Zahlbetrag."""
    fehler = []
    if not positionen:
        fehler.append("keine Lieferschein-Positionen gefunden")
    je_typ: dict[str, Any] = {}
    for p in positionen:
        if p["typ"] not in raten:
            fehler.append("Steuertyp %s ohne Satz in der Legende" % p["typ"])
            break
        je_typ[p["typ"]] = je_typ.get(p["typ"], Decimal(0)) + p["betrag"]
    for typ, brutto in je_typ.items():
        # 0 %-Positionen (z. B. Lotto): ob und wie sie in die E-Rechnung dürfen, entscheidet erechnung.erzeuge
        # anhand des eingestellten Befreiungsgrunds – hier wird nur gelesen und nachgerechnet.
        m = mwst.get(typ)
        if not m or not all(k in m for k in ("netto", "steuer", "brutto")):
            fehler.append("Steueraufteilung für Typ %s fehlt auf der Rechnungsseite" % typ)
            continue
        if m["satz"] != raten.get(typ):
            fehler.append("Steuersatz Typ %s passt nicht zur Legende" % typ)
        if m["brutto"] != brutto:
            fehler.append("Positionen Typ %s ergeben %s, auf der Rechnung stehen %s" % (typ, brutto, m["brutto"]))
        if m["netto"] + m["steuer"] != m["brutto"]:
            fehler.append("Netto + Steuer ≠ Brutto bei Typ %s" % typ)
        if abs(m["netto"] * m["satz"] / 100 - m["steuer"]) > Decimal("0.01"):
            fehler.append("Steuerbetrag Typ %s passt nicht zum Satz" % typ)
    for typ in mwst:
        if typ not in je_typ:
            fehler.append("Steueraufteilung nennt Typ %s, aber keine Position hat ihn" % typ)
    gesamt = sum(je_typ.values(), Decimal(0))
    zahlbetrag = betrag_zahl(zahlbetrag_text or "")
    if zahlbetrag is None or gesamt != zahlbetrag:
        fehler.append("Summe aller Positionen (%s) ≠ Zahlbetrag (%s)" % (gesamt, zahlbetrag_text))
    return fehler


def _pruefe_verkaeufer(verkaeufer: dict[str, Any]) -> list[str]:
    fehler = []
    if not verkaeufer["steuernummer"] and not verkaeufer["ust_id"]:
        fehler.append("Steuernummer des Verkäufers nicht gefunden")
    if not (verkaeufer["name"] and verkaeufer["plz"] and verkaeufer["ort"]):
        fehler.append("Anschrift des Verkäufers nicht vollständig")
    if verkaeufer["lastschrift"] and not verkaeufer["glaeubiger_id"]:
        fehler.append("Lastschrift ohne Gläubiger-ID")
    return fehler


def lies_kasse_details(seiten: list[Stuecke], kopf: dict[str, Any]) -> tuple[dict[str, Any] | None, list[str]]:
    """seiten: Stücke je Seite; kopf: Ergebnis von lies_seiten. -> (details, fehler)."""
    fehler: list[str] = []
    positionen, raten = [], {}
    rechnungsseite, rechnungsstuecke = None, []
    for nr, stuecke in enumerate(seiten, 1):
        zeilen = _zeilentexte(stuecke)
        for _, teile in zeilen:
            for m in P_LEGENDE.finditer(" ".join(t for _, t in teile)):
                raten[m.group(1)] = _dez(m.group(2))
        if _ist_rechnungsseite(stuecke):
            rechnungsseite, rechnungsstuecke = zeilen, stuecke
        else:
            positionen += _lies_positionen(zeilen, nr, fehler)
    if rechnungsseite is None:
        return None, ["Rechnungsseite mit Steueraufteilung nicht gefunden"]

    verkaeufer = {"name": "", "strasse": "", "plz": "", "ort": "", "steuernummer": "", "ust_id": "",
                  "iban": "", "bic": "", "glaeubiger_id": "", "email": "", "lastschrift": False, "zahlungstext": "",
                  "mandat": "", "kunde_iban": ""}
    _lies_stammdaten(rechnungsseite, verkaeufer)
    _lies_zahlung(rechnungsseite, verkaeufer, fehler)
    _lies_bank(rechnungsstuecke, verkaeufer)
    kategorien, mwst = _lies_kategorien(rechnungsseite), _lies_mwst(rechnungsseite)

    fehler += _pruefe_kraftstoff(kategorien, positionen)
    fehler += _pruefe_summen(positionen, raten, mwst, kopf.get("betrag"))
    fehler += _pruefe_verkaeufer(verkaeufer)
    return {"positionen": positionen, "raten": raten, "mwst": mwst, "verkaeufer": verkaeufer,
            "kaeufer": _lies_kaeufer(kopf.get("empfaenger") or []),
            "kategorien": [(kat, str(b)) for kat, b in kategorien]}, fehler


def eingebettete_xml(roh: bytes) -> str:
    """Hat die PDF schon eine E-Rechnung (factur-x.xml / zugferd-invoice.xml / xrechnung.xml)? -> Name oder ''."""
    try:
        from pypdf import PdfReader
        anh = PdfReader(io.BytesIO(roh)).attachments
        for n in anh:
            if n.lower() in ("factur-x.xml", "zugferd-invoice.xml", "xrechnung.xml"):
                return n
    except Exception:  # noqa: BLE001, S110 (unlesbar heißt keine E-Rechnung gefunden)
        pass
    return ""


# ---------- Allgemeine Rechnungen (andere Programme) ----------
# Greift nur, wenn das Kassen-Formular nicht erkannt wurde. Gesucht wird nach üblichen
# Beschriftungen. Auch hier gilt: nicht eindeutig -> Fehler, die Rechnung geht nicht raus.

_ZAHL = r"(-?\d{1,3}(?:\.\d{3})*,\d{2}|-?\d+,\d{2})"
A_KUNDE = re.compile(r"\b(?:Kunden|Kd|Debitoren|Mitglieds|Kontakt)[\s.-]*(?:nummer|nr)\b\.?\s*[:#]?\s*(\d{1,9})\b", re.I)
A_RECHNUNG = re.compile(r"\bRechnungs?[\s.-]*(?:nummer|nr)\b\.?\s*[:#]?\s*([A-Za-z]{0,4}[-/]?\d[\dA-Za-z/-]{0,24})", re.I)
A_DATUM = re.compile(r"\b(?:Rechnungsdatum|Belegdatum|Datum)\b\s*[:]?\s*(\d{1,2}\.\d{1,2}\.\d{4})", re.I)
A_ZEITRAUM = re.compile(r"\b(?:Leistungszeitraum|Zeitraum|Abrechnungszeitraum)\b\s*[:]?\s*(?:vom\s+)?(\d{2}\.\d{2}\.\d{4})\s*(?:-|–|bis)\s*(\d{2}\.\d{2}\.\d{4})", re.I)
# Reihenfolge = Vorrang: was zu zahlen ist, schlägt Zwischensummen.
A_BETRAEGE = [re.compile(r"\b" + b + r"\b[^0-9\n]{0,20}?" + _ZAHL, re.I) for b in (
    r"zu\s+zahlen(?:der\s+Betrag)?", r"Zahlbetrag", r"Rechnungsbetrag", r"Gesamtbetrag(?:\s+brutto)?",
    r"Endbetrag", r"Bruttobetrag", r"Gesamtsumme", r"Summe\s+brutto", r"Gesamt\s+brutto")]


def _datum_norm(text: str) -> str:
    try:
        return datetime.datetime.strptime(text, "%d.%m.%Y").strftime("%d.%m.%Y")
    except ValueError:
        return ""


def lies_allgemein(seiten: list[Stuecke], dateiname: str) -> dict[str, Any]:
    fehler, hinweise = [], []
    zeilen_je_seite = [[" ".join(t for _, t in z[1]) for z in _zeilen(s)] for s in seiten]
    text = "\n".join("\n".join(z) for z in zeilen_je_seite)
    kunden = {nummer(m) for m in A_KUNDE.findall(text)}
    rechnungen = {m.strip("-/") for m in A_RECHNUNG.findall(text)}
    daten = {d for d in (_datum_norm(m) for m in A_DATUM.findall(text)) if d}
    if not kunden:
        fehler.append("Kundennummer nicht gefunden (gesucht: „Kundennummer“, „Kunden-Nr.“, „Kd.-Nr.“)")
    elif len(kunden) > 1:
        fehler.append("mehrere Kundennummern in einer Datei: %s" % ", ".join(sorted(kunden)))
    if not rechnungen:
        fehler.append("Rechnungsnummer nicht gefunden (gesucht: „Rechnungsnummer“, „Rechnung Nr.“)")
    elif len(rechnungen) > 1:
        fehler.append("mehrere Rechnungsnummern in einer Datei: %s" % ", ".join(sorted(rechnungen)[:4]))
    if not daten:
        fehler.append("Rechnungsdatum nicht gefunden")
    elif len(daten) > 1:
        # Häufig stehen Liefer- und Rechnungsdatum da: das mit "Rechnungsdatum" beschriftete gewinnt.
        genau = {_datum_norm(m) for m in re.findall(r"\bRechnungsdatum\b\s*[:]?\s*(\d{1,2}\.\d{1,2}\.\d{4})", text, re.I)}
        genau.discard("")
        if len(genau) == 1:
            daten = genau
        else:
            fehler.append("mehrere Daten gefunden, Rechnungsdatum nicht eindeutig: %s" % ", ".join(sorted(daten)[:4]))
    betrag = ""
    for muster in A_BETRAEGE:
        werte = {w for w in muster.findall(text) if betrag_zahl(w) is not None}
        if len(werte) == 1:
            betrag = werte.pop()
            break
        if len(werte) > 1:
            # letzte Nennung ist bei Summenblöcken die Endsumme
            alle = [w for w in muster.findall(text) if betrag_zahl(w) is not None]
            betrag = alle[-1]
            hinweise.append("mehrere Beträge gefunden, übernommen: %s" % betrag)
            break
    if not betrag:
        fehler.append("Rechnungsbetrag nicht gefunden")
    elif (betrag_zahl(betrag) or 0) < 0:
        hinweise.append("Betrag ist negativ (Gutschrift?)")
    von = bis = ""
    z = sorted(set(A_ZEITRAUM.findall(text)) | set(ZEITRAUM.findall(text)))
    if len(z) == 1:
        von, bis = z[0]
    leer = [str(i) for i, s in enumerate(seiten, 1) if not s]
    if leer and text.strip():
        hinweise.append("Seite %s hat keinen lesbaren Text (Scan oder Bild?). Bitte ansehen, ob sie wirklich zu "
                        "dieser Rechnung gehört" % ", ".join(leer)[:40])
    if not text.strip():
        fehler = ["PDF enthält keinen lesbaren Text (Scan oder Bild?)"]
    elif not kunden and not rechnungen and not betrag:
        fehler = ["Das sieht nicht wie eine Rechnung aus (keine Kundennummer, Rechnungsnummer oder Betrag gefunden)"]
    rechnung = sorted(rechnungen)[0] if len(rechnungen) == 1 else ""
    kopf = " ".join(zeilen_je_seite[0][:40]) if zeilen_je_seite else ""
    return {
        "rechnungsnummer": rechnung, "rechnungsnummer_anzeige": rechnung,
        "kundennummer": sorted(kunden)[0] if len(kunden) == 1 else "",
        "datum": sorted(daten)[0] if len(daten) == 1 else "",
        "von": von, "bis": bis, "betrag": betrag,
        "empfaenger": [], "kopftext": kopf[:2000], "format": "allgemein",
        "seiten": len(seiten), "fehler": fehler, "hinweise": hinweise,
    }


def lies_bytes(roh: bytes, dateiname: str) -> dict[str, Any]:
    """PDF-Bytes -> Ergebnis wie lies_seiten, dazu sha256 und Größe."""
    leer = {"rechnungsnummer": "", "rechnungsnummer_anzeige": "", "kundennummer": "", "datum": "", "von": "", "bis": "",
            "betrag": "", "empfaenger": [], "seiten": 0, "fehler": [], "hinweise": []}
    try:
        seiten = _seiten_stuecke(roh)
    except ValueError as e:
        erg = dict(leer)
        erg["fehler"] = [str(e)]
    else:
        kasse = any(_werte_neben(s, M_KUNDE) or _werte_neben(s, M_RECHNUNG) for s in seiten)
        if kasse or not any(seiten):
            erg = lies_seiten(seiten, dateiname)
            erg["format"] = "kasse"
            if kasse and not erg["fehler"]:
                try:
                    erg["details"], erg["erechnung_fehler"] = lies_kasse_details(seiten, erg)
                except Exception as e:  # noqa: BLE001 (nie abstürzen, dann eben keine E-Rechnung)
                    erg["details"], erg["erechnung_fehler"] = None, ["Details nicht lesbar (%s)" % type(e).__name__]
        else:
            erg = lies_allgemein(seiten, dateiname)
        anhang = eingebettete_xml(roh)
        erg["xml_vorhanden"] = anhang
        if anhang:
            try:
                from pypdf import PdfReader
                x = PdfReader(io.BytesIO(roh)).attachments[anhang][0]
                erg["_xml"] = x if len(x) <= MAX_XML else b""
            except Exception:  # noqa: BLE001 (None heißt weiter unten nicht prüfbar)
                erg["_xml"] = None
    erg["sha256"] = hashlib.sha256(roh).hexdigest()
    erg["bytes"] = len(roh)
    return erg


def lies_rechnung(pfad: str) -> dict[str, Any]:
    """Pfad -> Ergebnis. Wirft nie, Fehler stehen im Ergebnis."""
    name = os.path.basename(pfad)
    roh, grund = datei_bytes(pfad)
    if roh is None:
        return {"datei": name, "rechnungsnummer": "", "rechnungsnummer_anzeige": "", "kundennummer": "", "datum": "",
                "von": "", "bis": "", "betrag": "", "empfaenger": [], "seiten": 0,
                "fehler": [grund], "hinweise": [], "sha256": "", "bytes": 0}
    erg = lies_bytes(roh, name)
    erg["datei"] = name
    return erg


if __name__ == "__main__":
    import json
    for p in sys.argv[1:]:
        print(json.dumps(lies_rechnung(p), ensure_ascii=False, indent=2))
