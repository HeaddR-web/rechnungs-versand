"""Demo ohne echte Mails und ohne echte Daten.

Legt in einem Temp-Ordner erfundene Rechnungen, eine Kundentabelle und einen Attrappen-Mailserver
auf 127.0.0.1 an und startet darauf das normale Programm. Einige Fälle sind absichtlich faul:
unbekannter Kunde, doppelte Rechnung, Papierkunde, falscher Dateiname, abgelehnte Adresse,
Verbindung reißt beim Senden.

Aufruf:  python3 demo.py [--port 47830] [--kein-browser]
"""
import argparse
import os
import sys
import tempfile
import threading

HIER = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HIER)
sys.path.insert(0, os.path.join(HIER, "tests"))
import dienst                # noqa: E402
import pruefstand as p       # noqa: E402

PASSWORT = "demo"            # gilt nur für die Attrappe
KUNDEN = [                   # Kundennummer, Name, E-Mail, Anrede, Versand
    (301, "Gärtnerei Lindenhof", "buero@lindenhof.example", "Sehr geehrte Frau Linden", ""),
    (302, "Dachbau Sonnleitner GmbH", "rechnung@sonnleitner.example", "Sehr geehrter Herr Sonnleitner", ""),
    (303, "Kurierdienst Flink", "post@flink.example; buchhaltung@flink.example", "", "ja"),
    (304, "Malerbetrieb Farbenfroh", "info@farbenfroh.example", "", ""),
    (305, "Schreinerei Eichholz", "eichholz@holz.example", "Sehr geehrter Herr Eichholz", "nein"),
    (306, "Elektro Funke KG", "alt@funke.example", "", ""),
    (307, "Pflegedienst Morgenrot", "verwaltung@morgenrot.example", "", ""),
]
RECHNUNGEN = [               # Nummer, Kunde, Name auf der Rechnung, Betrag
    (9101, 301, "Gärtnerei Lindenhof", "412,80"),
    (9102, 302, "Dachbau Sonnleitner GmbH", "1.286,45"),
    (9103, 303, "Kurierdienst Flink", "2.304,10"),
    (9104, 304, "Malerbetrieb Farbenfroh", "198,37"),
    (9105, 305, "Schreinerei Eichholz", "265,00"),      # will Papier
    (9106, 306, "Elektro Funke KG", "540,92"),          # Adresse wird abgelehnt
    (9107, 307, "Pflegedienst Morgenrot", "873,26"),    # Verbindung reißt
    (9108, 399, "Neukunde ohne Eintrag", "77,50"),      # steht nicht in der Tabelle
]


class Attrappe(p.Attrappe):
    """Wie im Prüfstand. Die Mail an ABRISS kommt an, dann kappt der Server die Leitung."""
    ABRISS = "verwaltung@morgenrot.example"


class Handler(p._SmtpHandler):
    def handle(self):
        a, lies = self.server.attrappe, self.rfile.readline

        def mitlesen(*args):
            zeile = lies(*args)
            if zeile.upper().startswith(b"RCPT TO:") and a.ABRISS.encode() in zeile:
                a.abbruch_nach_data = 1
            return zeile
        self.rfile.readline = mitlesen
        super().handle()


def daten_anlegen(wurzel, smtp_port):
    ordner = os.path.join(wurzel, "Rechnungen 2026-09")
    os.makedirs(ordner)
    with open(os.path.join(wurzel, "einstellungen.ini"), "w", encoding="utf-8") as f:
        f.write("[absender]\nname = Musterstation GmbH\nadresse = station@musterstation.example\n"
                "[smtp]\nserver = 127.0.0.1\nport = %d\nsicherheit = keine\nbenutzer =\n"
                "[versand]\npause_sekunden = 1\nkopie_an_absender = ja\n" % smtp_port)
    p.schreibe_kunden(os.path.join(wurzel, "kunden.xlsx"), KUNDEN)

    def ablegen(name, inhalt):
        p.schreibe(os.path.join(ordner, name), inhalt)
    for nr, kunde, name, betrag in RECHNUNGEN:
        ablegen(p.datei(nr, kunde, "Sept"), p.rechnung(nr, kunde, name, betrag))
    ablegen(p.datei(9104, 304, "Sept Kopie"), p.rechnung(9104, 304, "Malerbetrieb Farbenfroh", "198,37", "Kopie"))
    ablegen(p.datei(9109, 301, "Sept"), p.rechnung(9109, 302, "Dachbau Sonnleitner GmbH", "91,20"))
    return ordner


def main():
    a = argparse.ArgumentParser(description="Demo mit erfundenen Daten")
    a.add_argument("--port", type=int, default=47830)
    a.add_argument("--kein-browser", action="store_true")
    a = a.parse_args()
    wurzel = tempfile.mkdtemp(prefix="rechnungsversand-demo-")
    smtp = p._SmtpServer(("127.0.0.1", 0), Handler)
    smtp.attrappe = Attrappe()
    smtp.attrappe.passwort = PASSWORT
    smtp.attrappe.ablehnen = {"alt@funke.example"}
    threading.Thread(target=smtp.serve_forever, daemon=True).start()
    ordner = daten_anlegen(wurzel, smtp.server_address[1])
    print("Demo: Mail-Passwort ist \"%s\". Es geht keine echte Mail raus." % PASSWORT, flush=True)
    return dienst.main(["dienst.py", "--port", str(a.port), "--daten", os.path.join(wurzel, "daten"),
                        "--einstellungen", os.path.join(wurzel, "einstellungen.ini"),
                        "--kunden", os.path.join(wurzel, "kunden.xlsx"), "--ordner", ordner]
                       + (["--kein-browser"] if a.kein_browser else []))


if __name__ == "__main__":
    sys.exit(main())
