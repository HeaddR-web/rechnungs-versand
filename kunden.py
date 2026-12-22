"""Rechnungsversand, Teil 2: die Kundentabelle (kunden.xlsx) lesen.

Spalten (Kopfzeile in Zeile 1, Reihenfolge egal, Groß/Klein egal):
  Kundennummer | Name | E-Mail | Anrede | Versand | E-Rechnung
- E-Mail: eine Adresse, mehrere mit Strichpunkt oder Komma getrennt.
- Anrede: frei, z.B. "Sehr geehrter Herr Huber". Leer heißt "Sehr geehrte Damen und Herren".
- Versand: "nein" schaltet den Kunden ab (z.B. Kunde will Papier). Leer oder "ja" heißt senden.
- E-Rechnung (freiwillig): "nein" = Rechnungen dieses Kunden gehen als normale PDF ohne E-Rechnung
  raus (z. B. Privatkunden, Lotto, Eigenverbrauch). Leer oder "ja" = mit E-Rechnung.

Die Tabelle ist eine Eingabe von außen: Jede Zeile wird streng geprüft. Eine Kundennummer,
die zweimal vorkommt, gilt für BEIDE Zeilen als ungültig, damit nie geraten wird, welche stimmt.
"""
from __future__ import annotations

import os
import re
import sys
from typing import Any

_HIER = os.path.dirname(os.path.abspath(__file__))
_LIB = os.path.join(_HIER, "lib")
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)

MAX_ZEILEN = 5000
MAX_MAILS_JE_KUNDE = 5
STANDARD_ANREDE = "Sehr geehrte Damen und Herren"
SPALTEN = ("Kundennummer", "Name", "E-Mail", "Anrede", "Versand", "E-Rechnung")
JA = ("", "ja", "j", "x", "1", "true", "wahr")
NEIN = ("nein", "n", "0", "false", "falsch")

# bewusst eng: Buchstaben, Ziffern und . _ % + - vor dem @, Domain mit Punkt, keine Umlaute.
MAIL = re.compile(r"^[A-Za-z0-9._%+\-]{1,64}@[A-Za-z0-9](?:[A-Za-z0-9.\-]{0,251}[A-Za-z0-9])?\.[A-Za-z]{2,24}$")
STEUERZEICHEN = re.compile("[\\x00-\\x1f\\x7f\\u0085\\u2028\\u2029]")

_KOPF = {
    "kundennummer": "nr", "kundennr": "nr", "kundennr.": "nr", "kunden-nr": "nr", "kunden-nr.": "nr",
    "firmennummer": "nr", "nummer": "nr", "nr": "nr", "nr.": "nr",
    "name": "name", "kunde": "name", "firma": "name",
    "e-mail": "mail", "email": "mail", "mail": "mail", "e-mail-adresse": "mail", "mailadresse": "mail",
    "anrede": "anrede",
    "versand": "versand", "senden": "versand", "aktiv": "versand",
    "e-rechnung": "erechnung", "erechnung": "erechnung", "zugferd": "erechnung",
}


def mail_ok(adresse: object) -> bool:
    # fullmatch statt match: "$" ließe sonst einen Zeilenumbruch am Ende durch
    return isinstance(adresse, str) and bool(MAIL.fullmatch(adresse)) and ".." not in adresse and len(adresse) <= 254


TIPPFEHLER = {
    "gmial.com": "gmail.com", "gmai.com": "gmail.com", "gmail.de": "gmail.com", "gmal.com": "gmail.com", "gmail.con": "gmail.com",
    "googlemail.de": "googlemail.com", "web.ed": "web.de", "wbe.de": "web.de", "we.de": "web.de", "web.com": "web.de",
    "gmx.ed": "gmx.de", "gmx.dee": "gmx.de", "gxm.de": "gmx.de", "t-onlien.de": "t-online.de", "tonline.de": "t-online.de",
    "t-online.com": "t-online.de", "hotmial.com": "hotmail.com", "hotmail.con": "hotmail.com", "outlok.com": "outlook.com",
    "outlook.con": "outlook.com", "yahooo.de": "yahoo.de", "yaho.de": "yahoo.de", "freenet.com": "freenet.de",
}


def tippfehler(adresse: str) -> str:
    """-> Hinweistext bei typischen Vertippern in der Domain, sonst ''."""
    dom = adresse.rsplit("@", 1)[-1].lower() if "@" in adresse else ""
    if dom in TIPPFEHLER:
        return "Tippfehler? Meinten Sie …@%s" % TIPPFEHLER[dom]
    if re.search(r"\.(con|cmo|dee|ed|dde|nte|ocm)$", dom):
        return "Endung „.%s“ sieht nach einem Tippfehler aus" % dom.rsplit(".", 1)[-1]
    return ""


def _zelle(wert: object) -> str:
    if wert is None:
        return ""
    if isinstance(wert, float) and wert == int(wert):
        wert = int(wert)          # Excel liefert 201 gern als 201.0
    return str(wert).strip()


def lies_kunden(pfad: str) -> tuple[dict[str, dict[str, Any]], list[str]]:
    """-> (kunden, probleme).

    kunden: {"201": {"nr", "name", "mails": [..], "anrede", "versand": bool, "zeile"}}
    probleme: Liste lesbarer Sätze (Zeile, Grund). Zeilen mit Problem stehen NICHT in kunden.
    Lässt sich die Datei gar nicht lesen, ist kunden leer und probleme nennt den Grund.
    """
    if not os.path.isfile(pfad):
        return {}, ["Kundentabelle fehlt: %s" % os.path.basename(pfad)]
    try:
        from openpyxl import load_workbook
    except ImportError:
        return {}, ["Programmteil openpyxl fehlt (Ordner lib unvollständig)"]
    try:
        buch = load_workbook(pfad, read_only=True, data_only=True)
    except PermissionError:
        return {}, ["Kundentabelle ist gesperrt. Bitte in Excel schließen und neu einlesen."]
    except Exception as e:  # noqa: BLE001 (openpyxl wirft bei kaputten Dateien sehr verschiedene Fehler)
        return {}, ["Kundentabelle nicht lesbar (%s)" % type(e).__name__]
    try:
        blatt = buch.worksheets[0]
        zeilen = blatt.iter_rows(values_only=True)
        try:
            kopf = next(zeilen)
        except StopIteration:
            return {}, ["Kundentabelle ist leer"]
        spalte: dict[str, int] = {}
        for i, wert in enumerate(kopf):
            art = _KOPF.get(_zelle(wert).lower())
            if art and art in spalte:
                return {}, ["Kundentabelle: Spalte %r in Zeile 1 gibt es doppelt (dieselbe Bedeutung wie Spalte %d). "
                            "Bitte eine davon löschen." % (_zelle(wert)[:30], spalte[art] + 1)]
            if art:
                spalte[art] = i
        fehlend = [n for n, a in (("Kundennummer", "nr"), ("E-Mail", "mail")) if a not in spalte]
        if fehlend:
            return {}, ["Kundentabelle: Spalte fehlt in Zeile 1: %s" % ", ".join(fehlend)]

        def hole(zeile: tuple[Any, ...], art: str) -> str:
            i = spalte.get(art)
            return _zelle(zeile[i]) if i is not None and i < len(zeile) else ""

        gesehen: dict[str, Any] = {}
        kunden, probleme, doppelt = {}, [], set()
        for znr, zeile in enumerate(zeilen, 2):
            if znr > MAX_ZEILEN + 1:
                return {}, ["Kundentabelle: mehr als %d Zeilen. Sie wird nicht benutzt, bitte kürzen." % MAX_ZEILEN]
            if not any(_zelle(w) for w in zeile):
                continue
            nr_roh, name, mail_roh = hole(zeile, "nr"), hole(zeile, "name"), hole(zeile, "mail")
            anrede, versand_roh = hole(zeile, "anrede"), hole(zeile, "versand").lower()
            er_roh = hole(zeile, "erechnung").lower()
            if not re.match(r"^\d{1,9}$", nr_roh):
                probleme.append("Zeile %d: Kundennummer %r ist keine Zahl" % (znr, nr_roh[:20]))
                continue
            nr = str(int(nr_roh))
            if nr in gesehen:
                doppelt.add(nr)
                probleme.append("Zeile %d: Kundennummer %s steht schon in Zeile %d, beide Zeilen gelten nicht"
                                % (znr, nr, gesehen[nr]))
                continue
            gesehen[nr] = znr
            if versand_roh in ("", "ja", "j", "x", "1", "true", "wahr"):
                versand = True
            elif versand_roh in ("nein", "n", "0", "false", "falsch"):
                versand = False
            else:
                probleme.append("Zeile %d (Kunde %s): Versand %r verstehe ich nicht (ja oder nein)"
                                % (znr, nr, versand_roh[:20]))
                continue
            if er_roh not in JA and er_roh not in NEIN:
                probleme.append("Zeile %d (Kunde %s): E-Rechnung %r verstehe ich nicht (ja oder nein)"
                                % (znr, nr, er_roh[:20]))
                continue
            if STEUERZEICHEN.search(name) or STEUERZEICHEN.search(anrede) or STEUERZEICHEN.search(mail_roh):
                probleme.append("Zeile %d (Kunde %s): Zeilenumbruch oder Steuerzeichen in einer Zelle" % (znr, nr))
                continue
            mails = [m.strip() for m in re.split(r"[;,]", mail_roh) if m.strip()]
            if versand and not mails:
                probleme.append("Zeile %d (Kunde %s): keine E-Mail-Adresse" % (znr, nr))
                continue
            if len(mails) > MAX_MAILS_JE_KUNDE:
                probleme.append("Zeile %d (Kunde %s): mehr als %d E-Mail-Adressen" % (znr, nr, MAX_MAILS_JE_KUNDE))
                continue
            kaputt = [m for m in mails if not mail_ok(m)]
            if kaputt:
                probleme.append("Zeile %d (Kunde %s): E-Mail-Adresse ungültig: %s" % (znr, nr, kaputt[0][:60]))
                continue
            if len({m.lower() for m in mails}) != len(mails):
                probleme.append("Zeile %d (Kunde %s): dieselbe E-Mail-Adresse doppelt" % (znr, nr))
                continue
            kunden[nr] = {"nr": nr, "name": name[:120], "mails": mails,
                          "anrede": (anrede or STANDARD_ANREDE)[:120], "versand": versand, "zeile": znr,
                          "erechnung": er_roh in JA}
        for nr in doppelt:
            kunden.pop(nr, None)
        return kunden, probleme
    except Exception as e:  # noqa: BLE001 (openpyxl liest erst hier wirklich)
        return {}, ["Kundentabelle nicht lesbar (%s)" % type(e).__name__]
    finally:
        try:
            buch.close()
        except Exception:  # noqa: BLE001, S110 (Schließen darf das Ergebnis nicht verwerfen)
            pass


def pruefe_eingabe(nr: object, name: object, mail: object, anrede: object, versand: bool | str | None,
                   erechnung: bool | str | None = True) -> tuple[dict[str, Any], list[str]]:
    """Ein Kunde aus dem Programm (nicht aus Excel). -> (werte, fehler). Dieselben Regeln wie lies_kunden.
    erechnung: False = Rechnungen dieses Kunden ohne E-Rechnung (None zählt als True)."""
    fehler = []
    if erechnung is None:
        erechnung = True
    if erechnung is not True and erechnung is not False:
        fehler.append("E-Rechnung muss an oder aus sein.")
    nr, name, mail, anrede = (_zelle(x) if not isinstance(x, str) else x.strip() for x in (nr, name, mail, anrede))
    if not re.match(r"^\d{1,9}$", nr):
        fehler.append("Die Kundennummer muss eine Zahl sein (die FIRMENNUMMER auf der Rechnung).")
    else:
        nr = str(int(nr))
    if len(name) > 120:
        fehler.append("Der Name ist zu lang (höchstens 120 Zeichen).")
    if len(anrede) > 120:
        fehler.append("Die Anrede ist zu lang (höchstens 120 Zeichen).")
    if any(STEUERZEICHEN.search(x) for x in (name, mail, anrede)):
        fehler.append("Bitte keine Zeilenumbrüche in den Feldern.")
    if any(x.startswith("=") for x in (name, anrede)):
        fehler.append("Name und Anrede dürfen nicht mit „=“ beginnen (Excel hielte das für eine Formel).")
    mails = [m.strip() for m in re.split(r"[;,\s]+", mail) if m.strip()]
    if versand is not True and versand is not False:
        fehler.append("Versand muss an oder aus sein.")
    if versand is True and not mails:
        fehler.append("Bitte eine E-Mail-Adresse eintragen.")
    if len(mails) > MAX_MAILS_JE_KUNDE:
        fehler.append("Höchstens %d E-Mail-Adressen je Kunde." % MAX_MAILS_JE_KUNDE)
    kaputt = [m for m in mails if not mail_ok(m)]
    if kaputt:
        fehler.append("Diese E-Mail-Adresse stimmt nicht: %s" % kaputt[0][:60])
    if len({m.lower() for m in mails}) != len(mails):
        fehler.append("Dieselbe E-Mail-Adresse steht doppelt drin.")
    return {"nr": nr, "name": name, "mail": "; ".join(mails), "anrede": anrede,
            "versand": versand is True, "erechnung": erechnung is not False}, fehler


def _spalten(blatt: Any) -> dict[str, int]:
    kopf = next(blatt.iter_rows(min_row=1, max_row=1, values_only=True), ()) or ()
    spalte = {}
    for i, wert in enumerate(kopf):
        art = _KOPF.get(_zelle(wert).lower())
        if art and art not in spalte:
            spalte[art] = i
    return spalte


def alle_zeilen(pfad: str) -> list[dict[str, Any]]:
    """Alle nicht leeren Zeilen roh, für die Anzeige im Programm.
    -> [{"zeile", "nr", "name", "mail", "anrede", "versand", "problem"}], gültig laut lies_kunden."""
    kunden, probleme = lies_kunden(pfad)
    if not os.path.isfile(pfad):
        return []
    from openpyxl import load_workbook
    try:
        buch = load_workbook(pfad, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 (ohne lesbare Tabelle keine Vorschläge)
        return []
    try:
        blatt = buch.worksheets[0]
        spalte = _spalten(blatt)
        if "nr" not in spalte:
            return []
        def hole(z: tuple[Any, ...], a: str) -> str:
            return _zelle(z[spalte[a]]) if a in spalte and spalte[a] < len(z) else ""
        aus = []
        for znr, z in enumerate(blatt.iter_rows(min_row=2, values_only=True), 2):
            if znr > MAX_ZEILEN + 1:
                break
            if not any(_zelle(w) for w in z):
                continue
            nr = hole(z, "nr")
            nr_norm = str(int(nr)) if re.match(r"^\d{1,9}$", nr) else nr
            ok = nr_norm in kunden and kunden[nr_norm]["zeile"] == znr
            problem = ""
            if not ok:
                praefix = "Zeile %d" % znr
                problem = next((p.split(": ", 1)[-1] for p in probleme if p.startswith(praefix + ":") or p.startswith(praefix + " ")), "ungültig")
            v = hole(z, "versand").lower()
            # Nur eindeutiges "ja" gilt als ja. Alles Unklare ("Papier", "keine Mail") als nein,
            # sonst würde es beim Zurückschreiben (Bearbeiten eines anderen Kunden) zu "ja".
            aus.append({"zeile": znr, "nr": nr_norm, "name": hole(z, "name"), "mail": hole(z, "mail"),
                        "anrede": hole(z, "anrede"), "versand": v in JA,
                        # "nein" nur bei eindeutigem nein; Unklares bleibt beim Zurückschreiben unverändert als ja
                        "erechnung": hole(z, "erechnung").lower() not in NEIN,
                        "problem": problem})
        return aus
    finally:
        try:
            buch.close()
        except Exception:  # noqa: BLE001, S110 (Schließen darf das Ergebnis nicht verwerfen)
            pass


def schreibe_zeilen(pfad: str, zeilen: list[dict[str, Any]]) -> None:
    """Schreibt die Kundenliste zurück nach kunden.xlsx (Blatt 1, ab Zeile 2). Anleitung und
    Formatierung der Kopfzeile bleiben. Erst in eine Nebendatei, dann tauschen.
    Eigene Zusatzspalten (z. B. Notizen, Telefon) bleiben erhalten: Jede Zeile mit "zeile"
    (Zeilennummer aus alle_zeilen) nimmt ihre übrigen Zellen mit.
    Wirft PermissionError, wenn Excel die Datei offen hat, ValueError bei zu großer Tabelle."""
    vorlage_anlegen(pfad)
    from openpyxl import load_workbook
    buch = load_workbook(pfad)
    blatt = buch.worksheets[0]
    spalte = _spalten(blatt)
    for art, titel in (("nr", "Kundennummer"), ("name", "Name"), ("mail", "E-Mail"),
                       ("anrede", "Anrede"), ("versand", "Versand"), ("erechnung", "E-Rechnung")):
        if art not in spalte:
            spalte[art] = blatt.max_column if blatt.max_column > 1 or blatt.cell(1, 1).value else 0
            blatt.cell(row=1, column=spalte[art] + 1, value=titel)
    eigene = set(spalte.values())
    breite = blatt.max_column
    # Zusatzspalten je alter Zeile merken (Rohwerte, auch Formeln)
    alt = {}
    belegt = 0
    for znr in range(2, blatt.max_row + 1):
        werte = [blatt.cell(row=znr, column=c + 1).value for c in range(breite)]
        if any(_zelle(w) for w in werte):
            belegt += 1
        alt[znr] = {c: werte[c] for c in range(breite) if c not in eigene and werte[c] is not None}
    if belegt > MAX_ZEILEN:
        raise ValueError("Die Kundentabelle hat mehr als %d Zeilen und wird nicht überschrieben." % MAX_ZEILEN)
    if blatt.max_row >= 2:
        blatt.delete_rows(2, blatt.max_row - 1)

    def setze(r: int, c: int, wert: object) -> Any:
        zelle = blatt.cell(row=r, column=c + 1, value=wert)
        if isinstance(wert, str) and wert.startswith("="):
            zelle.data_type = "s"      # Text bleibt Text, wird nie zur Formel
        return zelle

    for i, k in enumerate(zeilen, 2):
        setze(i, spalte["nr"], int(k["nr"]) if k["nr"].isdigit() else k["nr"])
        setze(i, spalte["name"], k["name"] or None)
        setze(i, spalte["mail"], k["mail"] or None)
        setze(i, spalte["anrede"], k["anrede"] or None)
        setze(i, spalte["versand"], "ja" if k["versand"] else "nein")
        setze(i, spalte["erechnung"], "nein" if k.get("erechnung") is False else "ja")
        for c, wert in alt.get(k.get("zeile") or 0, {}).items():
            blatt.cell(row=i, column=c + 1, value=wert)
    tmp = pfad + ".neu.xlsx"
    buch.save(tmp)
    try:
        os.replace(tmp, pfad)
    except OSError:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


def vorlage_anlegen(pfad: str) -> bool:
    """Legt eine leere Kundentabelle mit Kopfzeile an. Überschreibt nie eine vorhandene."""
    if os.path.exists(pfad):
        return False
    from openpyxl import Workbook
    from openpyxl.styles import Font
    buch = Workbook()
    blatt = buch.active
    blatt.title = "Kunden"
    blatt.append(list(SPALTEN))
    for zelle in blatt[1]:
        zelle.font = Font(bold=True)
    for buchstabe, breite in (("A", 16), ("B", 34), ("C", 40), ("D", 34), ("E", 10), ("F", 12)):
        blatt.column_dimensions[buchstabe].width = breite
    blatt.freeze_panes = "A2"
    hilfe = buch.create_sheet("Anleitung")
    for zeile in (
        "Kundennummer: die Nummer, die auf der Rechnung unter FIRMENNUMMER steht (führende Nullen egal).",
        "Name: nur zur Kontrolle in der Liste.",
        "E-Mail: eine Adresse. Mehrere mit Strichpunkt trennen.",
        "Anrede: z.B. Sehr geehrter Herr Huber. Leer = Sehr geehrte Damen und Herren.",
        "Versand: nein = dieser Kunde bekommt keine Mail. Leer oder ja = senden.",
        "E-Rechnung: nein = Rechnung als normale PDF ohne E-Rechnung (z. B. Privatkunde, Lotto). Leer oder ja = mit.",
        "Jede Kundennummer darf nur einmal vorkommen.",
        "Nach dem Speichern im Programm auf 'Neu einlesen' klicken.",
    ):
        hilfe.append([zeile])
    hilfe.column_dimensions["A"].width = 110
    buch.save(pfad)
    return True
