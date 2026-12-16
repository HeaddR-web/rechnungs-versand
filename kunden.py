# -*- coding: utf-8 -*-
"""Rechnungsversand, Teil 2: die Kundentabelle (kunden.xlsx) lesen.

Spalten (Kopfzeile in Zeile 1, Reihenfolge egal, Groß/Klein egal):
  Kundennummer | Name | E-Mail | Anrede | Versand
- E-Mail: eine Adresse, mehrere mit Strichpunkt oder Komma getrennt.
- Anrede: frei, z.B. "Sehr geehrter Herr Huber". Leer heißt "Sehr geehrte Damen und Herren".
- Versand: "nein" schaltet den Kunden ab (z.B. Kunde will Papier). Leer oder "ja" heißt senden.

Die Tabelle ist eine Eingabe von außen: Jede Zeile wird streng geprüft. Eine Kundennummer,
die zweimal vorkommt, gilt für BEIDE Zeilen als ungültig, damit nie geraten wird, welche stimmt.
"""
import os
import re
import sys

_HIER = os.path.dirname(os.path.abspath(__file__))
_LIB = os.path.join(_HIER, "lib")
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)

MAX_ZEILEN = 5000
MAX_MAILS_JE_KUNDE = 5
STANDARD_ANREDE = "Sehr geehrte Damen und Herren"
SPALTEN = ("Kundennummer", "Name", "E-Mail", "Anrede", "Versand")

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
}


def mail_ok(adresse):
    return bool(MAIL.match(adresse)) and ".." not in adresse and len(adresse) <= 254


def _zelle(wert):
    if wert is None:
        return ""
    if isinstance(wert, float) and wert == int(wert):
        wert = int(wert)          # Excel liefert 201 gern als 201.0
    return str(wert).strip()


def lies_kunden(pfad):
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
    except Exception as e:
        return {}, ["Kundentabelle nicht lesbar (%s)" % type(e).__name__]
    try:
        blatt = buch.worksheets[0]
        zeilen = blatt.iter_rows(values_only=True)
        try:
            kopf = next(zeilen)
        except StopIteration:
            return {}, ["Kundentabelle ist leer"]
        spalte = {}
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

        def hole(zeile, art):
            i = spalte.get(art)
            return _zelle(zeile[i]) if i is not None and i < len(zeile) else ""

        kunden, probleme, gesehen, doppelt = {}, [], {}, set()
        for znr, zeile in enumerate(zeilen, 2):
            if znr > MAX_ZEILEN + 1:
                return {}, ["Kundentabelle: mehr als %d Zeilen. Sie wird nicht benutzt, bitte kürzen." % MAX_ZEILEN]
            if not any(_zelle(w) for w in zeile):
                continue
            nr_roh, name, mail_roh = hole(zeile, "nr"), hole(zeile, "name"), hole(zeile, "mail")
            anrede, versand_roh = hole(zeile, "anrede"), hole(zeile, "versand").lower()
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
            if len(set(m.lower() for m in mails)) != len(mails):
                probleme.append("Zeile %d (Kunde %s): dieselbe E-Mail-Adresse doppelt" % (znr, nr))
                continue
            kunden[nr] = {"nr": nr, "name": name[:120], "mails": mails,
                          "anrede": (anrede or STANDARD_ANREDE)[:120], "versand": versand, "zeile": znr}
        for nr in doppelt:
            kunden.pop(nr, None)
        return kunden, probleme
    except Exception as e:
        return {}, ["Kundentabelle nicht lesbar (%s)" % type(e).__name__]
    finally:
        try:
            buch.close()
        except Exception:
            pass


def vorlage_anlegen(pfad):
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
    for buchstabe, breite in (("A", 16), ("B", 34), ("C", 40), ("D", 34), ("E", 10)):
        blatt.column_dimensions[buchstabe].width = breite
    blatt.freeze_panes = "A2"
    hilfe = buch.create_sheet("Anleitung")
    for zeile in (
        "Kundennummer: die Nummer, die auf der Rechnung unter FIRMENNUMMER steht (führende Nullen egal).",
        "Name: nur zur Kontrolle in der Liste.",
        "E-Mail: eine Adresse. Mehrere mit Strichpunkt trennen.",
        "Anrede: z.B. Sehr geehrter Herr Huber. Leer = Sehr geehrte Damen und Herren.",
        "Versand: nein = dieser Kunde bekommt keine Mail. Leer oder ja = senden.",
        "Jede Kundennummer darf nur einmal vorkommen.",
        "Nach dem Speichern im Programm auf 'Neu einlesen' klicken.",
    ):
        hilfe.append([zeile])
    hilfe.column_dimensions["A"].width = 110
    buch.save(pfad)
    return True
