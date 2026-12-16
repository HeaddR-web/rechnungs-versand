# -*- coding: utf-8 -*-
"""Sabotage-Probe: baut je Mutant eine absichtlich kaputte Kopie des Programms und lässt den
Prüfstand dagegen laufen. Gefangen gilt ein Mutant nur, wenn der Prüfstand mindestens eine
FEHLER-Zeile druckt. ABSTURZ oder Exit-Code allein zählen nicht.

Aufruf:  python3 tests/sabotage.py [nummer ...]
"""
import os
import shutil
import subprocess
import sys
import tempfile

HIER = os.path.dirname(os.path.abspath(__file__))
QUELLE = os.path.dirname(HIER)

# (Name, Datei, alter Text, neuer Text)
MUTANTEN = [
    ("Token wird nicht geprüft", "dienst.py",
     "if not secrets.compare_digest(t, token_b):", "if False:"),
    ("Host wird nicht geprüft", "dienst.py",
     "if host not in erlaubt:", "if False:"),
    ("Origin wird nicht geprüft", "dienst.py",
     'if o is not None and o != "http://" + host:', "if False:"),
    ("Sec-Fetch-Site (Schnittstelle) wird nicht geprüft", "dienst.py",
     'if sfs is not None and sfs != "same-origin":', "if False:"),
    ("Sec-Fetch-Site (Seite) wird nicht geprüft", "dienst.py",
     'elif sfs not in (None, "none", "same-origin"):', "elif False:"),
    ("Größengrenze der Anfrage aufgeweicht", "dienst.py",
     "MAX_ANFRAGE = 64 * 1024", "MAX_ANFRAGE = 64 * 1024 + 1"),
    ("Dateigrenze aufgeweicht", "dienst.py",
     "MAX_DATEIEN = 500", "MAX_DATEIEN = 501"),
    ("Senden ohne Freigabe des Mailtexts", "dienst.py",
     'elif not text["freigegeben"]:', "elif False:"),
    ("Schon gesendet sperrt im Lauf nicht mehr", "dienst.py",
     "if stand in versand.BLOCKIERT and kennung not in erneut:", "if False:"),
    ("Haken 'noch einmal' wird ignoriert", "dienst.py",
     "if stand in versand.BLOCKIERT and kennung not in erneut:", "if stand in versand.BLOCKIERT:"),
    ("Unklar sperrt nicht mehr", "versand.py",
     'BLOCKIERT = ("gesendet", "unklar")', 'BLOCKIERT = ("gesendet",)'),
    ("Geänderte Datei wird trotzdem gesendet", "dienst.py",
     'if hashlib.sha256(roh).hexdigest() != alt["sha256"]:', "if False:"),
    ("Testmail ohne [TEST]", "dienst.py",
     'betreff = "[TEST] " + betreff', "pass"),
    ("Kopie an die eigene Adresse fällt weg", "dienst.py",
     '([e["adresse"]] if e["kopie"] and e["adresse"] not in empfaenger else [])', "[]"),
    ("Verknüpfungen werden gelesen", "rechnung_lesen.py",
     "if not stat.S_ISREG(st.st_mode):", "if False:"),
    ("Teilablehnung gilt als gesendet", "versand.py",
     "if any(k in abgelehnt for k in kunden):", "if False:"),
    ("Abgelehnte Kundenadresse gilt als unklar", "versand.py",
     "if all(k in abgelehnt for k in kunden):", "if False:"),
    ("Seite ohne Kopf und ohne Folgeseiten-Zeile wird mitgeschickt", "rechnung_lesen.py",
     "if not zugeordnet and any(seiten):", "if False:"),
    ("Kennung ohne Empfänger-Zuordnung (alter Tab sendet an neue Adresse)", "dienst.py",
     '+ "\\0" + zuordnung)', ")"),
    ("Zeilengrenze der Kundentabelle schneidet nur ab", "kunden.py",
     'return {}, ["Kundentabelle: mehr als %d Zeilen. Sie wird nicht benutzt, bitte kürzen." % MAX_ZEILEN]', "break"),
    ("Zeilengrenze der Kundentabelle aufgeweicht", "kunden.py",
     "MAX_ZEILEN = 5000", "MAX_ZEILEN = 5001"),
    ("Doppelte Spalte: die letzte gewinnt still", "kunden.py",
     "if art and art in spalte:", "if False:"),
    ("Abgerissener Versuch zählt nur als letzte Zeile", "versand.py",
     'if z["status"] == "begonnen" and (i + 1 == len(g) or g[i + 1]["status"] == "begonnen"):',
     'if z["status"] == "begonnen" and i + 1 == len(g):'),
    ("Leeres Protokoll gilt als in Ordnung", "versand.py",
     "        if not roh:\n", "        if not roh:\n            return [], None\n        if False:\n"),
    ("Abbruch wird nur vor der Pause geprüft", "dienst.py",
     """                if not erste and e["pause"] > 0:
                    self.abbruch.wait(e["pause"])   # Abbrechen weckt die Pause sofort
                erste = False
                if self.abbruch.is_set():   # nach der Pause prüfen, nicht davor
                    schluss = "Abgebrochen. Der Rest wurde nicht gesendet."
                    break
""",
     """                if self.abbruch.is_set():
                    schluss = "Abgebrochen. Der Rest wurde nicht gesendet."
                    break
                if not erste and e["pause"] > 0:
                    time.sleep(e["pause"])
                erste = False
"""),
    ("Abbrechen weckt die Pause nicht", "dienst.py",
     "self.abbruch.wait(e[\"pause\"])", "time.sleep(e[\"pause\"])"),
    ("Beenden mitten im Versand erlaubt", "dienst.py",
     """            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Erst abwarten oder abbrechen.")""",
     """            if False:
                raise Fehler(409, "Gerade läuft ein Versand. Erst abwarten oder abbrechen.")"""),
    ("Beenden sperrt neue Sendeläufe nicht (Merker wird nicht gesetzt)", "dienst.py",
     """Bitte erst dort wählen oder abbrechen.")
            self.beendet = True""",
     """Bitte erst dort wählen oder abbrechen.")"""),
    ("Beendet-Merker wird beim Senden nicht geprüft", "dienst.py",
     "            if self.beendet:\n                raise Fehler(409, \"Das Programm wird gerade beendet.\")\n            if self.einst_fehler:",
     "            if self.einst_fehler:"),
    ("Beenden-Weg ruft die Sperre nicht auf", "dienst.py",
     "                kern.beenden()\n", ""),
    ("Datenordner: Setup-Marke wird nicht geprüft", "dienst.py",
     "if windows and ist_installiert(programmordner):", "if windows:"),
    ("Datenordner: auch außerhalb von Windows nach LOCALAPPDATA", "dienst.py",
     "if windows and ist_installiert(programmordner):", "if ist_installiert(programmordner):"),
    ("Datenordner: relatives LOCALAPPDATA wird benutzt", "dienst.py",
     "if not appdata or not os.path.isabs(appdata):", "if not appdata:"),
    ("Ordner-Dialog Windows öffnet ein Konsolenfenster", "dienst.py",
     'return [ps, "-NoProfile", "-STA", "-EncodedCommand", kodiert], CREATE_NO_WINDOW',
     'return [ps, "-NoProfile", "-STA", "-EncodedCommand", kodiert], 0'),
    ("Ordner-Dialog: Startflags kommen nicht beim Aufruf an", "dienst.py",
     "timeout=900, creationflags=flags)", "timeout=900)"),
    ("Ordner-Dialog Windows nimmt weiter tkinter (altes Verhalten)", "dienst.py",
     "    if windows:\n        ps = os.path.join(", "    if False:\n        ps = os.path.join("),
    ("Ohne Konsole keine Umleitung ins Log (altes Verhalten, stürzt bei pythonw ab)", "dienst.py",
     """    if OHNE_KONSOLE:
        log_gut = ausgabe_ins_log(daten)
    print("Rechnungsversand %s""", """    print("Rechnungsversand %s"""),
    ("Hinweis aufs schwarze Fenster auch ohne Konsole", "dienst.py",
     "    if not OHNE_KONSOLE:\n        print(\"Dieses Fenster", "    if True:\n        print(\"Dieses Fenster"),
    ("Version fehlt im Stand", "dienst.py",
     '"version": VERSION, ', ""),
    ("Programmordner fehlt im Suchpfad (mitgeliefertes Python findet kunden.py nicht)", "dienst.py",
     "sys.path.insert(0, ORDNER)\n", ""),
    # ---- Runde 2
    ("Datenordner: bei fehlendem LOCALAPPDATA Rückfall in den Programmordner (altes Verhalten)", "dienst.py",
     "        if not appdata or not os.path.isabs(appdata):\n            raise StartFehler(",
     "        if not appdata or not os.path.isabs(appdata):\n            return programmordner\n            raise StartFehler("),
    ("Installiert-Erkennung nur über die Marke, mitgeliefertes Python zählt nicht", "dienst.py",
     '            or os.path.isfile(os.path.join(os.path.dirname(programmordner), "python", "pythonw.exe")))',
     "            or False)"),
    ("Ordner-Dialog: Rückgabecode wird nicht geprüft (altes Verhalten)", "dienst.py",
     "            if erg.returncode != 0:", "            if False:"),
    ("Ordner-Dialog Windows: Skriptfehler endet mit Exit 0", "dienst.py",
     '"} catch { exit 3 }\\n"', '"} catch { exit 0 }\\n"'),
    ("Ordner-Dialog: Zustand wird nach dem Fenster nicht neu geprüft", "dienst.py",
     '                if self.lauf["aktiv"]:\n                    raise Fehler(409, "Inzwischen',
     '                if False:\n                    raise Fehler(409, "Inzwischen'),
    ("Beenden trotz offenem Auswahlfenster", "dienst.py",
     "            if self.dialog_schloss.locked():", "            if False:"),
    ("Versand-Faden startet nicht: 'Versand läuft' bleibt stehen", "dienst.py",
     '                self.lauf["aktiv"] = False\n                self.lauf["fehler"] = "Der Versand ließ',
     '                self.lauf["fehler"] = "Der Versand ließ'),
    ("Beenden: kein Herunterfahren, wenn die Antwort nicht rausgeht (altes Verhalten)", "dienst.py",
     "                finally:\n                    # Auch wenn die Antwort",
     "                except ZeroDivisionError:\n                    pass\n                else:\n                    # Auch wenn die Antwort"),
    ("Belegter Port gilt immer als eigenes Programm (altes Verhalten)", "dienst.py",
     "            if ist_eigener_dienst(port):", "            if True:"),
    ("Eigenes laufendes Programm wird nicht erkannt", "dienst.py",
     "            if ist_eigener_dienst(port):", "            if False:"),
    ("Alte Fassung auf dem Port gilt als eigenes Programm (Kennung nur am Namen geprüft)", "dienst.py",
     '(r.getheader("Server") or "").strip() == KENNUNG', '(r.getheader("Server") or "").startswith("Rechnungsversand")'),
    ("Fehlende Programmdatei wird beim Start nicht gemeldet", "dienst.py",
     "    if IMPORT_FEHLER:", "    if False:"),
    ("Importe ohne Abfangen (altes Verhalten, nackter Absturz)", "dienst.py",
     "except Exception as _ex:                    # noqa: BLE001", "except ZeroDivisionError as _ex:"),
    ("Start trotz offener Übernahme", "dienst.py",
     "    if os.path.exists(os.path.join(os.path.dirname(daten), UEBERNAHME_OFFEN)):", "    if False:"),
    ("Offene Übernahme wird erst nach dem Log geprüft (Log und daten entstehen)", "dienst.py",
     "    if os.path.exists(os.path.join(os.path.dirname(daten), UEBERNAHME_OFFEN)):",
     "    os.makedirs(daten, exist_ok=True)\n    if os.path.exists(os.path.join(os.path.dirname(daten), UEBERNAHME_OFFEN)):"),
    ("Auswahlfenster öffnet sich noch nach dem Beenden", "dienst.py",
     '                if self.beendet:\n                    raise Fehler(409, "Das Programm wird gerade beendet.")\n            try:',
     "            try:"),
]


def lauf(nr, name, datei, alt, neu):
    ziel = tempfile.mkdtemp(prefix="rv-mutant-%02d-" % nr)
    for n in os.listdir(QUELLE):
        if n.endswith((".py", ".html")):
            shutil.copy(os.path.join(QUELLE, n), ziel)
    pfad = os.path.join(ziel, datei)
    with open(pfad, "r", encoding="utf-8") as f:
        text = f.read()
    if text.count(alt) != 1:
        print("M%02d NICHT GEBAUT (Stelle %d-mal gefunden): %s" % (nr, text.count(alt), name))
        return False
    with open(pfad, "w", encoding="utf-8") as f:
        f.write(text.replace(alt, neu))
    aus = subprocess.run([sys.executable, os.path.join(HIER, "pruefstand.py"), "--quelle", ziel],
                         stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=600).stdout.decode("utf-8", "replace")
    fehler = [z for z in aus.splitlines() if z.startswith("FEHLER")]
    absturz = sum(1 for z in aus.splitlines() if z.startswith("ABSTURZ"))
    if fehler:
        print("M%02d GEFANGEN (%d FEHLER, %d ABSTURZ): %s\n      %s" % (nr, len(fehler), absturz, name, fehler[0][:150]))
        return True
    print("M%02d DURCHGERUTSCHT (0 FEHLER, %d ABSTURZ): %s" % (nr, absturz, name))
    return False


def main():
    wahl = [int(a) for a in sys.argv[1:]] or list(range(1, len(MUTANTEN) + 1))
    gut = sum(1 for nr in wahl if lauf(nr, *MUTANTEN[nr - 1]))
    print("SABOTAGE: %d von %d gefangen" % (gut, len(wahl)))
    return 0 if gut == len(wahl) else 1


if __name__ == "__main__":
    sys.exit(main())
