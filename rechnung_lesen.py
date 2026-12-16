# -*- coding: utf-8 -*-
"""Rechnungsversand, Teil 1: eine Rechnungs-PDF der Kasse lesen.

Gelesen wird über die Position auf der Seite, nicht über die Reihenfolge im Text:
Der Wert eines Feldes ist das, was in derselben Zeile rechts neben seiner Beschriftung
steht ("F I R M E N N U M M E R" -> Kundennummer, "Rechnungsnummer:", "Datum:",
"Z U  Z A H L E N D E R  B E T R A G"). Vermessen am Muster 009001_000201_Muster.pdf.

Grundsatz: lieber anhalten als raten. Alles, was nicht eindeutig ist, kommt als Eintrag
in "fehler" zurück, und eine Rechnung mit Fehler wird vom Dienst nie verschickt.
- Kopf steht auf mehreren Seiten: alle müssen dieselbe Kunden- und Rechnungsnummer tragen.
- Folgeseiten tragen "R.-Nr: ... vom ... Firma: ...": muss dazu passen.
- Dateiname "<Rechnungsnr>_<Kundennr>_<Name>.pdf": muss dazu passen, wenn er so aufgebaut ist.

Die PDF kommt von außen (USB-Stick): nur normale Dateien, Größen- und Seitengrenze,
jeder Lesefehler wird zu einem Fehler-Eintrag und nie zu einem Absturz.
"""
import datetime
import hashlib
import io
import os
import re
import stat
import sys
from decimal import Decimal, InvalidOperation

_HIER = os.path.dirname(os.path.abspath(__file__))
_LIB = os.path.join(_HIER, "lib")
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)

MAX_BYTES = 20 * 1024 * 1024      # eine Rechnung der Kasse hat rund 150 KB
MAX_SEITEN = 300
ZEILEN_TOLERANZ = 4               # Punkte; gemessen: Beschriftung und Wert liegen 0 bis 2 auseinander
SPALTE_EMPFAENGER_BIS = 300       # Punkte von links; rechts davon beginnt der Nummernblock (330)

DATEINAME = re.compile(r"^(\d{1,9})_(\d{1,9})(?:[_ .-].*)?\.pdf$", re.IGNORECASE)
FOLGESEITE = re.compile(r"R\.-Nr:\s*(\d{1,9})\s+vom\s+(\d{2}\.\d{2}\.\d{4})\s+Firma:\s*(\d{1,9})\b")
ZEITRAUM = re.compile(r"\bvon\s+(\d{2}\.\d{2}\.\d{4})\s+bis\s+(\d{2}\.\d{2}\.\d{4})\b")
BETRAG = re.compile(r"^-?\d{1,3}(?:\.\d{3})*,\d{2}$|^-?\d+,\d{2}$")
NUR_ZIFFERN = re.compile(r"^\d{1,9}$")
DATUM = re.compile(r"^\d{2}\.\d{2}\.\d{4}$")

M_KUNDE = "FIRMENNUMMER"
M_RECHNUNG = "RECHNUNGSNUMMER:"
M_DATUM = "DATUM:"
M_ZAHLBETRAG = "ZUZAHLENDERBETRAG"
M_RECHNUNGSBETRAG = "RECHNUNGSBETRAG"


def _kompakt(text):
    return re.sub(r"\s+", "", text).upper()


def nummer(text):
    """'000201' -> '201'. Kunden- und Rechnungsnummern werden ohne führende Nullen verglichen."""
    return str(int(text))


def datum_ok(text):
    if not DATUM.match(text or ""):
        return False
    try:
        datetime.datetime.strptime(text, "%d.%m.%Y")
    except ValueError:
        return False
    return True


def betrag_zahl(text):
    """'1.234,56' -> Decimal('1234.56'); None, wenn es kein Betrag ist."""
    if not BETRAG.match(text or ""):
        return None
    try:
        return Decimal(text.replace(".", "").replace(",", "."))
    except InvalidOperation:
        return None


def datei_bytes(pfad):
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


def _seiten_stuecke(roh):
    """PDF-Bytes -> Liste je Seite mit (y, x, text). Wirft ValueError mit lesbarem Grund."""
    try:
        from pypdf import PdfReader
    except ImportError:
        raise ValueError("Programmteil pypdf fehlt (Ordner lib unvollständig)")
    try:
        leser = PdfReader(io.BytesIO(roh))
        if leser.is_encrypted:
            raise ValueError("PDF ist mit Passwort geschützt")
        anzahl = len(leser.pages)
        if anzahl == 0:
            raise ValueError("PDF hat keine Seiten")
        if anzahl > MAX_SEITEN:
            raise ValueError("PDF hat mehr als %d Seiten" % MAX_SEITEN)
        seiten = []
        for seite in leser.pages:
            stuecke = []

            def besucher(text, cm, tm, font_dict, font_size, _s=stuecke):
                t = (text or "").strip()
                if t:
                    try:
                        _s.append((float(tm[5]), float(tm[4]), t))
                    except (TypeError, ValueError, IndexError):
                        pass

            seite.extract_text(visitor_text=besucher)
            seiten.append(stuecke)
        return seiten
    except ValueError:
        raise
    except Exception as e:  # pypdf wirft bei kaputten Dateien sehr verschiedene Fehler
        raise ValueError("PDF nicht lesbar (%s)" % type(e).__name__)


def _zeilen(stuecke):
    """Stücke zu Zeilen bündeln (gleiche Höhe), je Zeile von links nach rechts."""
    zeilen = []
    for y, x, t in sorted(stuecke, key=lambda s: (-s[0], s[1])):
        if zeilen and abs(zeilen[-1][0] - y) <= ZEILEN_TOLERANZ:
            zeilen[-1][1].append((x, t))
        else:
            zeilen.append([y, [(x, t)]])
    for z in zeilen:
        z[1].sort()
    return zeilen


def _werte_neben(stuecke, marke):
    """Alle Werte, die in derselben Zeile rechts neben der Beschriftung 'marke' stehen."""
    werte = []
    for y, x, t in stuecke:
        if _kompakt(t) != marke:
            continue
        rechts = sorted((x2, t2) for y2, x2, t2 in stuecke
                        if abs(y2 - y) <= ZEILEN_TOLERANZ and x2 > x)
        werte.append(" ".join(t2 for _, t2 in rechts).strip())
    return werte


def _empfaenger(stuecke):
    """Adressblock links neben dem Nummernblock (zwischen Kundennummer- und Rechnungsnummer-Zeile)."""
    y_k = [y for y, x, t in stuecke if _kompakt(t) == M_KUNDE]
    y_r = [y for y, x, t in stuecke if _kompakt(t) == M_RECHNUNG]
    if len(y_k) != 1 or len(y_r) != 1:
        return []
    unten, oben = min(y_k[0], y_r[0]), max(y_k[0], y_r[0])
    block = [s for s in stuecke
             if s[1] < SPALTE_EMPFAENGER_BIS
             and unten - ZEILEN_TOLERANZ <= s[0] <= oben + ZEILEN_TOLERANZ]
    return [" ".join(t for _, t in z[1]) for z in _zeilen(block)]


def lies_seiten(seiten, dateiname):
    """Kern ohne Dateizugriff: Seiten-Stücke plus Dateiname -> Ergebnis.

    Ergebnis: dict mit rechnungsnummer, kundennummer, datum, von, bis, betrag (Text wie
    auf der Rechnung), empfaenger (Zeilen), seiten, fehler (Liste), hinweise (Liste).
    """
    fehler, hinweise = [], []
    kunden, rechnungen, daten = set(), set(), set()
    zahlbetraege, rechnungsbetraege, zeitraeume = [], [], []
    empfaenger = []
    anzeige = {}                   # Rechnungsnummer so, wie sie gedruckt ist (mit Nullen)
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
    if len(zahlbetraege) == 1 and betrag_zahl(zahlbetraege[0][1]) is not None:
        betrag = zahlbetraege[0][1]
        if betrag_zahl(betrag) < 0:
            hinweise.append("Zahlbetrag ist negativ (Gutschrift?)")
        gleich = [w for _, w in rechnungsbetraege if betrag_zahl(w) is not None]
        if len(gleich) == 1 and betrag_zahl(gleich[0]) != betrag_zahl(betrag):
            hinweise.append("Rechnungsbetrag %s und Zahlbetrag %s weichen ab" % (gleich[0], betrag))
    elif not zahlbetraege:
        if kopfseiten:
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
        "fehler": fehler, "hinweise": hinweise,
    }


def lies_bytes(roh, dateiname):
    """PDF-Bytes -> Ergebnis wie lies_seiten, dazu sha256 und Größe."""
    leer = {"rechnungsnummer": "", "rechnungsnummer_anzeige": "", "kundennummer": "", "datum": "", "von": "", "bis": "",
            "betrag": "", "empfaenger": [], "seiten": 0, "fehler": [], "hinweise": []}
    try:
        seiten = _seiten_stuecke(roh)
    except ValueError as e:
        erg = dict(leer)
        erg["fehler"] = [str(e)]
    else:
        erg = lies_seiten(seiten, dateiname)
    erg["sha256"] = hashlib.sha256(roh).hexdigest()
    erg["bytes"] = len(roh)
    return erg


def lies_rechnung(pfad):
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
