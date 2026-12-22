"""Demo ohne echte Mails und ohne echte Daten.

Legt in einem Temp-Ordner erfundene Rechnungen im Layout der Kasse, eine Kundentabelle und einen
Attrappen-Mailserver auf 127.0.0.1 an und startet darauf das normale Programm. Einige Fälle sind
absichtlich faul: unbekannter Kunde, doppelte Rechnung, Papierkunde, falscher Dateiname,
abgelehnte Adresse, Verbindung reißt beim Senden.

Aufruf:  python3 demo.py [--port 47830] [--kein-browser]
Alles, was die Demo schreibt (auch Sicherungen und Sitzungsdatei), bleibt im Temp-Ordner.
"""
from __future__ import annotations

import argparse
import base64
import json
import os
import socketserver
import sys
import tempfile
import threading
import time
from typing import Any

HIER = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [HIER, os.path.join(HIER, "tests")]
from kassen_pdf import rechnung as kassen_rechnung  # noqa: E402

import dienst  # noqa: E402
import kunden  # noqa: E402
import sicherung  # noqa: E402
import versand  # noqa: E402

ABSENDER = ("Musterstation GmbH", "station@musterstation.example")
ABGELEHNT = "alt@funke.example"          # Mailserver lehnt diese Adresse ab
ABRISS = "verwaltung@morgenrot.example"  # Mail kommt an, dann kappt der Server die Leitung
KUNDEN = [                   # Kundennummer, Name, E-Mail, Anrede, Mail-Versand
    (301, "Gärtnerei Lindenhof", "buero@lindenhof.example", "Sehr geehrte Frau Linden", True),
    (302, "Dachbau Sonnleitner GmbH", "rechnung@sonnleitner.example", "Sehr geehrter Herr Sonnleitner", True),
    (303, "Kurierdienst Flink", "post@flink.example; buchhaltung@flink.example", "", True),
    (304, "Malerbetrieb Farbenfroh", "info@farbenfroh.example", "", True),
    (305, "Schreinerei Eichholz", "eichholz@holz.example", "Sehr geehrter Herr Eichholz", False),
    (306, "Elektro Funke KG", ABGELEHNT, "", True),
    (307, "Pflegedienst Morgenrot", ABRISS, "", True),
]
POSTEN = {                   # Beleg, Tag, Artikel, Bezeichnung, Preis, Menge, Steuer (A = 19 %, B = 7 %)
    301: [("000101", "04.11.", "1294", "Brezn", "1.250", 24, "B"), ("000102", "11.11.", "2210", "Kaffee groß", "2.900", 30, "A")],
    302: [("000201", "05.11.", "3307", "Scheibenreiniger 5l", "8.990", 6, "A"), ("000202", "19.11.", "2210", "Kaffee groß", "2.900", 14, "A")],
    303: [("000301", "06.11.", "3120", "Öl-Pflege Spray", "6.490", 4, "A"), ("000302", "20.11.", "1294", "Brezn", "1.250", 40, "B")],
    304: [("000401", "12.11.", "2210", "Kaffee groß", "2.900", 9, "A")],
    305: [("000501", "13.11.", "1301", "Sandw. Hähn.", "3.890", 12, "B")],
    306: [("000601", "14.11.", "3307", "Scheibenreiniger 5l", "8.990", 3, "A")],
    307: [("000701", "17.11.", "1294", "Brezn", "1.250", 16, "B"), ("000702", "18.11.", "2210", "Kaffee groß", "2.900", 8, "A")],
    399: [("000801", "21.11.", "1301", "Sandw. Hähn.", "3.890", 2, "B")],
}


class Attrappe(socketserver.ThreadingTCPServer):
    """Mailserver auf 127.0.0.1. Nimmt im Testmodus jedes Passwort an und leitet nichts weiter."""
    daemon_threads = True
    allow_reuse_address = True

    def __init__(self) -> None:
        super().__init__(("127.0.0.1", 0), Sitzung)


class Sitzung(socketserver.StreamRequestHandler):
    def handle(self) -> None:
        def w(t: str) -> None:
            self.wfile.write((t + "\r\n").encode("ascii"))
            self.wfile.flush()
        w("220 attrappe ESMTP")
        drin = False
        an: list[str] = []
        while True:
            z = self.rfile.readline()
            if not z:
                return
            t = z.decode("utf-8", "replace").strip()
            g = t.upper()
            if g.startswith("EHLO") or g.startswith("HELO"):
                for zeile in ("250-attrappe", "250-AUTH PLAIN", "250-8BITMIME", "250 SMTPUTF8"):
                    w(zeile)
            elif g.startswith("AUTH PLAIN"):
                teile = t.split(" ", 2)
                if len(teile) < 3:
                    w("334 ")
                    teile.append(self.rfile.readline().decode("ascii", "replace").strip())
                try:
                    drin = len(base64.b64decode(teile[2]).split(b"\0")) == 3
                except ValueError:
                    drin = False
                w("235 ok" if drin else "535 Authentication credentials invalid")
            elif g.startswith("MAIL FROM"):
                an = []
                w("250 ok" if drin else "530 Authentication required")
            elif g.startswith("RCPT TO"):
                adresse = t[8:].strip(" <>")
                if adresse == ABGELEHNT:
                    w("550 5.1.1 mailbox unavailable")
                else:
                    an.append(adresse)
                    w("250 ok")
            elif g == "DATA":
                if not an:
                    w("554 no valid recipients")
                    continue
                w("354 go")
                while self.rfile.readline() not in (b".\r\n", b".\n", b""):
                    pass                    # Inhalt wird gelesen und verworfen
                if ABRISS in an:            # angekommen, aber die Bestätigung geht verloren
                    self.connection.close()
                    return
                w("250 angenommen")
            elif g == "QUIT":
                w("221 tschuess")
                return
            else:
                w("250 ok")


def daten_anlegen(wurzel: str, smtp_port: int) -> tuple[str, str]:
    daten = os.path.join(wurzel, "daten")
    ordner = os.path.join(wurzel, "Rechnungen 2026-11")
    os.makedirs(daten)
    os.makedirs(ordner)
    with open(os.path.join(daten, "einstellungen.ini"), "w", encoding="utf-8") as f:
        f.write(dienst.einstellungen_text(ABSENDER[0], ABSENDER[1], "127.0.0.1", smtp_port, "keine", "", "1", "ja",
                                          ust_id="DE999999999"))
    zeilen = []
    for nr, name, mail, anrede, mail_versand in KUNDEN:
        werte, fehler = kunden.pruefe_eingabe(str(nr), name, mail, anrede, mail_versand)
        assert not fehler, (nr, fehler)
        zeilen.append(werte)
    kunden.schreibe_zeilen(os.path.join(daten, "kunden.xlsx"), zeilen)
    # In der Demo ist der Mailtext schon freigegeben, damit es gleich bei den Rechnungen losgeht.
    with open(os.path.join(daten, "mailtext.json"), "w", encoding="utf-8") as f:
        json.dump({"betreff": versand.VORSCHLAG_BETREFF, "text": versand.VORSCHLAG_TEXT, "freigegeben": True,
                   "gespeichert": "Demo"}, f, ensure_ascii=False)
    # Zweiter Sicherungsort, schon eingerichtet (sonst fragt das Programm beim ersten Start danach).
    kennung = "0123456789abcdef"
    zweiter = os.path.join(wurzel, "zweite-sicherung", sicherung.ORDNERNAME)
    os.makedirs(zweiter)
    with open(os.path.join(zweiter, sicherung.MARKE), "w", encoding="utf-8") as f:
        f.write(kennung + "\n")
    with open(os.path.join(daten, sicherung.KONFIG), "w", encoding="utf-8") as f:
        json.dump({"kennung": kennung, "ort1": "", "ort2": zweiter}, f)
    namen = {nr: name for nr, name, *_ in KUNDEN}
    namen[399] = "Autohaus Neubeginn"

    def ablegen(datei: str, nr: int, kd: int, posten: list[Any], name: str | None = None) -> None:
        adresse = [name or namen[kd], "Lindenweg %d" % (kd % 100), "12345 Musterstadt"]
        kassen_rechnung(os.path.join(ordner, datei), "%06d" % nr, "28.11.2026", "01.11.2026", "27.11.2026",
                        str(kd), adresse, posten)

    for i, kd in enumerate((301, 302, 303, 304, 305, 306, 307, 399)):
        ablegen("%06d_%06d_Nov.pdf" % (9101 + i, kd), 9101 + i, kd, POSTEN[kd])
    ablegen("%06d_%06d_Nov Kopie.pdf" % (9104, 304), 9104, 304, POSTEN[304])        # dieselbe Rechnung zweimal
    ablegen("%06d_%06d_Nov.pdf" % (9109, 301), 9109, 302, POSTEN[302][:1])           # Dateiname nennt Kunde 301
    return daten, ordner


def link_zeigen(daten: str) -> None:
    """Mit --kein-browser: den Einmal-Link ausgeben, sobald das Programm läuft."""
    pfad = dienst._sitzungs_pfad(daten)
    for _ in range(600):
        try:
            with open(pfad, encoding="utf-8") as f:
                s = json.load(f)
            print("Demo läuft: http://127.0.0.1:%d/?zugang=%s" % (s["port"], s["token"]), flush=True)
            return
        except (OSError, ValueError, KeyError):
            time.sleep(0.1)


def main() -> int:
    parser = argparse.ArgumentParser(description="Demo mit erfundenen Daten")
    parser.add_argument("--port", type=int, default=47830)
    parser.add_argument("--kein-browser", action="store_true")
    a = parser.parse_args()
    wurzel = tempfile.mkdtemp(prefix="rechnungsversand-demo-")
    # Sitzungsdatei und automatische Sicherung bleiben im Temp-Ordner statt im Benutzerordner.
    os.environ["LOCALAPPDATA"] = wurzel
    os.environ["RV_SICHERUNG"] = wurzel
    smtp = Attrappe()
    threading.Thread(target=smtp.serve_forever, daemon=True).start()
    daten, ordner = daten_anlegen(wurzel, smtp.server_address[1])
    print("Demo im Testmodus: Jedes Mail-Passwort geht, es verlässt keine Mail diesen Rechner.", flush=True)
    if a.kein_browser:
        threading.Thread(target=link_zeigen, args=(daten,), daemon=True).start()
    return dienst.main(["dienst.py", "--port", str(a.port), "--daten", daten, "--ordner", ordner]
                       + (["--kein-browser"] if a.kein_browser else []))


if __name__ == "__main__":
    sys.exit(main())
