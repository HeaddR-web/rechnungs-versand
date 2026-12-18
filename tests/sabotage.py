# -*- coding: utf-8 -*-
"""Sabotage-Lauf: baut je Mutant eine absichtlich kaputte Kopie des Programms und lässt den
Prüfstand dagegen laufen. Gefangen gilt ein Mutant nur, wenn der Prüfstand mindestens eine
FEHLER-Zeile druckt. ABSTURZ oder Exit-Code allein zählen nicht.

Aufruf:  python3 tests/sabotage.py [-j PARALLEL] [nummer ...]
Jede Stelle muss im Code genau einmal vorkommen, sonst wird der Mutant nicht gebaut (zählt als nicht gefangen).
"""
import concurrent.futures
import os
import shutil
import subprocess
import sys
import tempfile

HIER = os.path.dirname(os.path.abspath(__file__))
QUELLE = os.path.dirname(HIER)

# (Name, Datei, alter Text, neuer Text)
MUTANTEN = [
    # ---- Lokaler Dienst: nur die eigene Seite darf ihn bedienen
    ("Token wird nicht geprüft", "dienst.py",
     "if not secrets.compare_digest(t, token_b):", "if False:"),
    ("Host wird nicht geprüft (DNS-Rebinding)", "dienst.py",
     "if host not in erlaubt:", "if False:"),
    ("Origin wird nicht geprüft", "dienst.py",
     'if o is not None and o != "http://" + host:', "if False:"),
    ("Sec-Fetch-Site (Schnittstelle) wird nicht geprüft", "dienst.py",
     'if sfs is not None and sfs != "same-origin":', "if False:"),
    ("Sec-Fetch-Site (Seite) wird nicht geprüft", "dienst.py",
     'elif sfs not in (None, "none", "same-origin"):', "elif False:"),
    ("Größengrenze der Anfrage aufgeweicht", "dienst.py",
     "MAX_ANFRAGE = 64 * 1024", "MAX_ANFRAGE = 1024 * 1024"),
    ("Fremder Dienst auf dem gemerkten Port gilt als eigener", "dienst.py",
     'if isinstance(beweis, str) and hmac.compare_digest(beweis, sitzungs_beweis(token, nonce)):',
     "if isinstance(beweis, str):"),
    # ---- Zuordnung: lieber anhalten als raten
    ("Name aus der Kundenliste muss nicht auf der Rechnung stehen", "dienst.py",
     "elif not all(w in auf_rechnung for w in worte):", "elif False:"),
    ("Papierkunde wird nicht gesperrt", "dienst.py",
     'elif not kunde["versand"]:', "elif False:"),
    ("Doppelte Rechnungsnummer im Ordner fällt nicht auf", "dienst.py",
     '            if andere:\n                erg["fehler"].append("dieselbe Rechnungsnummer',
     '            if False:\n                erg["fehler"].append("dieselbe Rechnungsnummer'),
    ("Dateiname nennt anderen Kunden: fällt nicht auf", "rechnung_lesen.py",
     "if kunde and nummer(m.group(2)) != kunde:", "if False:"),
    ("Verknüpfungen werden gelesen", "rechnung_lesen.py",
     "if not stat.S_ISREG(st.st_mode):", "if False:"),
    ("Seite ohne Kopf und ohne Folgeseiten-Zeile wird mitgeschickt", "rechnung_lesen.py",
     "if not zugeordnet and any(seiten):", "if False:"),
    ("Kraftstoff-Position wird nicht gesperrt", "rechnung_lesen.py",
     'if KRAFTSTOFF.search(p["bezeichnung"]):', "if False:"),
    # ---- Kundentabelle
    ("Zeilengrenze der Kundentabelle schneidet nur ab", "kunden.py",
     'return {}, ["Kundentabelle: mehr als %d Zeilen. Sie wird nicht benutzt, bitte kürzen." % MAX_ZEILEN]', "break"),
    ("Doppelte Spalte: die letzte gewinnt still", "kunden.py",
     "if art and art in spalte:", "if False:"),
    ("Doppelte Kundennummer sperrt nicht", "kunden.py",
     "doppelt.add(nr)", "pass"),
    # ---- E-Rechnung
    ("Verletzte EN-16931-Regel gilt nur als Hinweis", "erechnung.py",
     "(warnungen if nur_info else fehler).append(eintrag)", "warnungen.append(eintrag)"),
    ("Eingebettete XML mit DTD wird angenommen", "erechnung.py",
     'if b"<!doctype" in bytes(xml).lower() or b"<!entity" in kopf:', "if False:"),
    ("Endkontrolle der fertigen PDF fällt weg", "dienst.py",
     "probleme = self._endkontrolle(r, anhang)", "probleme = []"),
    # ---- Versand und Protokoll
    ("Senden ohne Freigabe des Mailtexts", "dienst.py",
     'elif not text["freigegeben"]:', "elif False:"),
    ("Schon gesendet sperrt im Lauf nicht mehr", "dienst.py",
     "if stand in versand.BLOCKIERT and kennung not in erneut:", "if False:"),
    ("Unklar sperrt nicht mehr", "versand.py",
     'BLOCKIERT = ("gesendet", "unklar")', 'BLOCKIERT = ("gesendet",)'),
    ("Geänderte Datei wird trotzdem gesendet", "dienst.py",
     'if hashlib.sha256(roh).hexdigest() != alt["sha256"]:', "if False:"),
    ("Testmail ohne [TEST]", "dienst.py",
     'betreff = "[TEST] " + betreff', "pass"),
    ("Kopie an die eigene Adresse fällt weg", "dienst.py",
     'for a in ([e["adresse"]] if e["kopie"] else []) + list(e.get("kopie_an") or []):',
     'for a in list(e.get("kopie_an") or []):'),
    ("Teilablehnung gilt als gesendet", "versand.py",
     "if any(k in abgelehnt for k in kunden):", "if False:"),
    ("Abgelehnte Kundenadresse gilt als unklar", "versand.py",
     "if all(k in abgelehnt for k in kunden):", "if False:"),
    ("Abgerissener Versuch zählt nur als letzte Zeile", "versand.py",
     'if z["status"] == "begonnen" and (i + 1 == len(g) or g[i + 1]["status"] == "begonnen"):',
     'if z["status"] == "begonnen" and i + 1 == len(g):'),
    ("Leeres Protokoll gilt als in Ordnung", "versand.py",
     "        if not roh:\n", "        if not roh:\n            return [], None\n        if False:\n"),
    ("Formel im Protokoll wird nicht entschärft", "versand.py",
     """return "'" + t if t[:1] in ("=", "+", "-", "@", "\\t") else t""", "return t"),
    ("Unbekannter Platzhalter im Mailtext wird angenommen", "versand.py",
     'fehler.append("unbekannter Platzhalter {%s}" % name[:30])', "pass"),
    ("Nach Ablehnungen in Folge wird zu spät angehalten", "dienst.py",
     "MAX_FEHL_FOLGE = 3", "MAX_FEHL_FOLGE = 4"),
    ("Abbrechen weckt die Pause nicht", "dienst.py",
     'self.abbruch.wait(e["pause"])', 'time.sleep(e["pause"])'),
    ("Grenze je Verbindung: keine neue Verbindung nach 451", "versand.py",
     "if self._vorlaeufig and self._in_sitzung > 0:", "if False:"),
    ("Zweiter PC mit demselben Datenordner wird nicht gesperrt", "dienst.py",
     'if s.get("pc") != socket.gethostname() and time.time() - float(s.get("zeit", 0)) < 7200:', "if False:"),
    ("Rechnung im Archiv, aber nicht im Protokoll: geht noch einmal raus", "dienst.py",
     'if (alt["rechnungsnummer"], alt["datum"]) == (erg["rechnungsnummer"], erg["datum"]):', "if False:"),
    # ---- Mailserver
    ("Unverschlüsselt auch zu fremden Servern", "versand.py",
     'if sicherheit == "keine" and server not in LOKAL:', "if False:"),
    ("Zertifikat des Mailservers wird nicht geprüft", "versand.py",
     "s.starttls(context=ssl.create_default_context())", "s.starttls(context=ssl._create_unverified_context())"),
    # ---- Sicherung
    ("Gespeicherte Anmeldung wird mitgesichert", "sicherung.py",
     'NICHT = {"zugang.dat", "versand-laeuft.json", KONFIG}', 'NICHT = {"versand-laeuft.json", KONFIG}'),
    ("Aufräumen löscht einen Stand zu viel", "sicherung.py",
     "MAX_STAENDE = 60", "MAX_STAENDE = 59"),
    ("Fremder Stick wird beschrieben", "sicherung.py",
     "        if self._marke(ziel) != self.kennung:\n            raise OrtFehler(",
     "        if False:\n            raise OrtFehler("),
    # ---- Nachtrag: Rechnung lesen und nachrechnen
    ("Dateiname nennt andere Rechnungsnummer: fällt nicht auf", "rechnung_lesen.py",
     "if rechnung and nummer(m.group(1)) != rechnung:", "if False:"),
    ("Mehrere Rechnungsnummern in einer Datei werden angenommen", "rechnung_lesen.py",
     "    if len(rechnungen) > 1:\n", "    if False:\n"),
    ("Summe der Positionen muss nicht zum Zahlbetrag passen", "rechnung_lesen.py",
     "if zahlbetrag is None or gesamt != zahlbetrag:", "if zahlbetrag is None:"),
    ("Positionen je Steuersatz werden nicht nachgerechnet", "rechnung_lesen.py",
     'if m["brutto"] != brutto:', "if False:"),
    ("Steuerbetrag wird nicht gegen den Satz geprüft", "rechnung_lesen.py",
     'if abs(m["netto"] * m["satz"] / 100 - m["steuer"]) > Decimal("0.01"):', "if False:"),
    ("Abbuchungsbetrag darf vom Zahlbetrag abweichen", "rechnung_lesen.py",
     'if abbuchung and betrag_zahl(abbuchung["betrag"]) != betrag_zahl(betrag):', "if False:"),
    ("Zwei verschiedene Mandate auf einer Rechnung", "rechnung_lesen.py",
     'if verkaeufer["mandat"] and verkaeufer["mandat"] != m.group(1):', "if False:"),
    ("Rechnungssumme der Kassen-XML wird nicht mit der PDF verglichen", "erechnung.py",
     "if brutto is not None and pdf_betrag is not None and brutto != pdf_betrag:", "if False:"),
    # ---- Nachtrag: Eingaben und Zugang
    ("Name mit „=“ wird als Formel angenommen", "kunden.py",
     'if any(x.startswith("=") for x in (name, anrede)):', "if False:"),
    ("„=“ wird beim Speichern zur Excel-Formel", "kunden.py",
     'zelle.data_type = "s"      # Text bleibt Text, wird nie zur Formel', "pass"),
    ("Betreff mit Zeilenumbruch wird gespeichert", "versand.py",
     'if re.search("[\\\\r\\\\n]", betreff) or _STEUER.search(betreff):', "if False:"),
    ("Cookie wird nicht geprüft", "dienst.py",
     'if name == "rv" and secrets.compare_digest(wert.encode("utf-8", "surrogateescape"), token_b):',
     'if name == "rv":'),
    ("Anmeldung im Browser: Rückruf ohne passenden state wird angenommen", "zugang.py",
     'ok = q.get("state", [""])[0] == state and "code" in q', 'ok = "code" in q'),
    ("Sicherungskopie wird nicht zurückgelesen und verglichen", "sicherung.py",
     "if f.read() != roh:", "if False:"),
    ("Grenze je Verbindung ausgeschaltet", "versand.py",
     "if self._in_sitzung >= MAX_JE_VERBINDUNG:", "if False:"),
]


def lauf(nr, name, datei, alt, neu):
    ziel = tempfile.mkdtemp(prefix="rv-mutant-%02d-" % nr)
    try:
        for n in os.listdir(QUELLE):
            if n.endswith((".py", ".html", ".ico")):
                shutil.copy(os.path.join(QUELLE, n), ziel)
        pfad = os.path.join(ziel, datei)
        with open(pfad, "r", encoding="utf-8") as f:
            text = f.read()
        if text.count(alt) != 1:
            return False, "M%02d NICHT GEBAUT (Stelle %d-mal gefunden): %s" % (nr, text.count(alt), name)
        with open(pfad, "w", encoding="utf-8") as f:
            f.write(text.replace(alt, neu))
        aus = subprocess.run([sys.executable, os.path.join(HIER, "pruefstand.py"), "--quelle", ziel],
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=900).stdout.decode("utf-8", "replace")
    finally:
        shutil.rmtree(ziel, ignore_errors=True)
    fehler = [z for z in aus.splitlines() if z.startswith("FEHLER")]
    absturz = sum(1 for z in aus.splitlines() if z.startswith("ABSTURZ"))
    if fehler:
        return True, "M%02d GEFANGEN (%d FEHLER, %d ABSTURZ): %s\n      %s" % (nr, len(fehler), absturz, name, fehler[0][:150])
    return False, "M%02d DURCHGERUTSCHT (0 FEHLER, %d ABSTURZ): %s" % (nr, absturz, name)


def main():
    args = sys.argv[1:]
    parallel = 4
    if "-j" in args:
        i = args.index("-j")
        parallel = int(args[i + 1])
        del args[i:i + 2]
    wahl = [int(a) for a in args] or list(range(1, len(MUTANTEN) + 1))
    with concurrent.futures.ThreadPoolExecutor(max_workers=parallel) as pool:
        ergebnisse = pool.map(lambda nr: lauf(nr, *MUTANTEN[nr - 1]), wahl)
        gut = 0
        for gefangen, zeile in ergebnisse:
            print(zeile, flush=True)
            gut += gefangen
    print("SABOTAGE: %d von %d gefangen" % (gut, len(wahl)))
    return 0 if gut == len(wahl) else 1


if __name__ == "__main__":
    sys.exit(main())
