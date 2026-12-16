# -*- coding: utf-8 -*-
"""Prüfstand für den Rechnungsversand.

Aufruf:  python3 tests/pruefstand.py [--quelle ORDNER_MIT_DIENST_PY]

Startet den echten Dienst als eigenen Prozess gegen einen Attrappen-Mailserver auf
127.0.0.1 (es geht nie eine echte Mail raus) und prüft Einlesen, Schutz der Schnittstelle
und den Versand samt Protokoll. Jede Prüfung druckt eine Zeile "OK ..." oder "FEHLER ...".
Stürzt ein Abschnitt ab, steht dort "ABSTURZ ..." (das ist kein FEHLER und kein OK).
Letzte Zeile: "ERGEBNIS: n OK, m FEHLER, k ABSTURZ". Exit 0 nur ohne FEHLER und ABSTURZ.
Die Testdaten bleiben im Temp-Ordner liegen (Pfad steht in der ersten Zeile).
"""
import base64
import email
import email.policy
import hashlib
import http.client
import json
import os
import re
import shutil
import socket
import socketserver
import subprocess
import sys
import tempfile
import threading
import time
import traceback

QUELLE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if "--quelle" in sys.argv:
    QUELLE = os.path.abspath(sys.argv[sys.argv.index("--quelle") + 1])

import secrets as _secrets
# Je Lauf neu erfunden, gilt nur für den Attrappen-Mailserver dieses Laufs.
PASSWORT = "Pruefstand-" + _secrets.token_hex(8)
ABSENDER = "station@absender.test"
ZAHL = {"ok": 0, "fehler": 0, "absturz": 0}


def pruefe(name, bedingung, detail=""):
    if bedingung:
        ZAHL["ok"] += 1
        print("OK      %s" % name)
    else:
        ZAHL["fehler"] += 1
        print("FEHLER  %s%s" % (name, ("  [%s]" % str(detail)[:300]) if detail != "" else ""))
    sys.stdout.flush()


def abschnitt(titel, funktion):
    print("--- %s" % titel)
    try:
        funktion()
    except Exception:
        ZAHL["absturz"] += 1
        print("ABSTURZ %s\n%s" % (titel, traceback.format_exc()[-1500:]))
    sys.stdout.flush()


# ---------- Attrappen-Mailserver ----------

class Attrappe:
    def __init__(self):
        self.passwort = PASSWORT
        self.mails = []            # angenommene Mails: {"von", "an", "roh"}
        self.ablehnen = set()      # Adressen, die bei RCPT abgelehnt werden
        self.abbruch_nach_data = 0  # so viele Mails: Daten annehmen, dann Leitung kappen
        self.verschluckt = 0
        self.langsam = 0.0
        self.anmeldungen = 0


class _SmtpHandler(socketserver.StreamRequestHandler):
    def handle(self):
        a = self.server.attrappe

        def w(text):
            self.wfile.write((text + "\r\n").encode("ascii"))
            self.wfile.flush()

        w("220 attrappe ESMTP")
        von, an, drin = None, [], False
        while True:
            z = self.rfile.readline()
            if not z:
                return
            t = z.decode("utf-8", "replace").rstrip("\r\n")
            u = t.upper()
            if u.startswith("EHLO"):
                w("250-attrappe"); w("250-AUTH PLAIN"); w("250 SIZE 30000000")
            elif u.startswith("AUTH PLAIN"):
                teile = t.split(" ", 2)
                if len(teile) < 3:
                    w("334 ")
                    daten = self.rfile.readline().decode("ascii", "replace").strip()
                else:
                    daten = teile[2]
                a.anmeldungen += 1
                try:
                    pw = base64.b64decode(daten).split(b"\0")[2].decode("utf-8")
                except Exception:
                    pw = None
                if pw == a.passwort:
                    drin = True
                    w("235 ok")
                else:
                    w("535 Authentication credentials invalid")
            elif u.startswith("MAIL FROM:"):
                if not drin:
                    w("530 Authentication required")
                    continue
                von, an = re.search(r"<([^>]*)>", t).group(1), []
                w("250 ok")
            elif u.startswith("RCPT TO:"):
                adr = re.search(r"<([^>]*)>", t).group(1)
                if adr in a.ablehnen:
                    w("550 mailbox unavailable")
                else:
                    an.append(adr)
                    w("250 ok")
            elif u == "DATA":
                if not an:
                    w("554 no valid recipients")
                    continue
                w("354 go")
                zeilen = []
                while True:
                    z = self.rfile.readline()
                    if not z:
                        return
                    if z in (b".\r\n", b".\n"):
                        break
                    zeilen.append(z[1:] if z.startswith(b"..") else z)
                if a.langsam:
                    time.sleep(a.langsam)
                if a.abbruch_nach_data > 0:
                    a.abbruch_nach_data -= 1
                    a.verschluckt += 1
                    try:
                        self.connection.shutdown(socket.SHUT_RDWR)
                    except OSError:
                        pass
                    return
                a.mails.append({"von": von, "an": list(an), "roh": b"".join(zeilen)})
                w("250 ok")
            elif u == "RSET":
                von, an = None, []
                w("250 ok")
            elif u == "NOOP":
                w("250 ok")
            elif u == "QUIT":
                w("221 bye")
                return
            else:
                w("502 unbekannt")


class _SmtpServer(socketserver.ThreadingTCPServer):
    daemon_threads = True
    allow_reuse_address = True


# ---------- Testdaten ----------

def pdf(stuecke):
    """Kleinste Text-PDF mit einer Seite: stuecke = [(x, y, text)]."""
    return pdf_seiten([stuecke])


def pdf_seiten(seiten):
    """Text-PDF mit mehreren Seiten: seiten = [[(x, y, text)], ...]. Leere Liste = Seite ohne Text."""
    def esc(t):
        return t.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    n = len(seiten)
    schrift = 3 + 2 * n
    objekte = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [" + b" ".join(b"%d 0 R" % (3 + 2 * i) for i in range(n))
        + b"] /Count " + str(n).encode() + b" >>",
    ]
    for i, stuecke in enumerate(seiten):
        # Aufbau wie im echten Rechnungs-PDF: je Textstück ein eigener Block, davor ein cm.
        inhalt = "".join("1 0 0 1 0 0 cm\nBT\n1 0 0 1 %d %d Tm\n/F1 10 Tf\n(%s)Tj\nET\n" % (x, y, esc(t))
                         for x, y, t in stuecke).encode("latin-1")
        objekte.append(b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents %d 0 R "
                       b"/Resources << /Font << /F1 %d 0 R >> >> >>" % (4 + 2 * i, schrift))
        objekte.append(b"<< /Length " + str(len(inhalt)).encode() + b" >>\nstream\n" + inhalt + b"endstream")
    objekte.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    aus, orte = b"%PDF-1.4\n", []
    for i, o in enumerate(objekte, 1):
        orte.append(len(aus))
        aus += str(i).encode() + b" 0 obj\n" + o + b"\nendobj\n"
    xref = len(aus)
    aus += (b"xref\n0 %d\n0000000000 65535 f \n" % (len(objekte) + 1)) + b"".join(b"%010d 00000 n \n" % o for o in orte)
    aus += (b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n" % (len(objekte) + 1)) + str(xref).encode() + b"\n%%EOF\n"
    return aus


def kopfseite(nr, kunde, name="Musterkunde GmbH", betrag="119,00", zusatz=""):
    return [
        (60, 700, name), (330, 700, "FIRMENNUMMER"), (450, 700, "%06d" % kunde),
        (60, 686, "Teststr. 1"),
        (60, 672, "12345 Musterstadt"), (330, 672, "RECHNUNGSNUMMER:"), (450, 672, "%06d" % nr),
        (330, 658, "DATUM:"), (450, 658, "01.10.2026"),
        (60, 600, "von 01.09.2026 bis 30.09.2026"),
        (60, 500, "Position " + zusatz),
        (330, 300, "ZU ZAHLENDER BETRAG"), (500, 300, betrag),
    ]


def rechnung(nr, kunde, name="Musterkunde GmbH", betrag="119,00", zusatz=""):
    return pdf(kopfseite(nr, kunde, name, betrag, zusatz))


def datei(nr, kunde, anhang="Test"):
    return "%06d_%06d_%s.pdf" % (nr, kunde, anhang)


KUNDEN = [
    (201, "Musterkunde GmbH", "a201@kunde.test", "Sehr geehrter Herr Muster", ""),
    (202, "Zweitkunde", "b202@kunde.test; buch202@kunde.test", "", "ja"),
    (203, "Papierkunde", "c203@kunde.test", "", "nein"),
    (204, "Doppelt A", "d204@kunde.test", "", ""),
    (204, "Doppelt B", "e204@kunde.test", "", ""),
    (205, "Kaputt", "keine-adresse", "", ""),
    (206, "Ablehner AG", "f206@kunde.test", "", ""),
    (207, "Abbrecher", "g207@kunde.test", "", ""),
    (208, "Danach", "h208@kunde.test", "", ""),
    (209, "Aenderer", "i209@kunde.test", "", ""),
    (210, "Langsam", "j210@kunde.test", "", ""),
    (211, "Nochmal", "k211@kunde.test", "", ""),
]


def schreibe_kunden(pfad, zeilen):
    from openpyxl import Workbook
    b = Workbook()
    b.active.append(["Kundennummer", "Name", "E-Mail", "Anrede", "Versand"])
    for z in zeilen:
        b.active.append(list(z))
    b.save(pfad)


def schreibe(pfad, roh):
    with open(pfad, "wb") as f:
        f.write(roh)


# ---------- Dienst steuern ----------

def freier_port():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    p = s.getsockname()[1]
    s.close()
    return p


class Dienst:
    def __init__(self, wurzel, ordner):
        self.wurzel = wurzel
        self.port = freier_port()
        self.log = os.path.join(wurzel, "dienst-ausgabe.txt")
        self.prozess = None
        self.token = ""
        self.start(ordner)

    def befehl(self, ordner):
        return [sys.executable, os.path.join(QUELLE, "dienst.py"), "--port", str(self.port),
                "--daten", os.path.join(self.wurzel, "daten"),
                "--einstellungen", os.path.join(self.wurzel, "einstellungen.ini"),
                "--kunden", os.path.join(self.wurzel, "kunden.xlsx"),
                "--ordner", ordner, "--kein-browser"]

    def start(self, ordner):
        aus = open(self.log, "ab")
        self.prozess = subprocess.Popen(self.befehl(ordner), stdout=aus, stderr=subprocess.STDOUT,
                                        env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        aus.close()
        ende = time.time() + 60
        while time.time() < ende:
            if self.prozess.poll() is not None:
                raise RuntimeError("Dienst beendet sich sofort (Exit %s)" % self.prozess.returncode)
            try:
                st, _, roh = self.anfrage("GET", "/", token=None)
                if st == 200:
                    self.token = re.search(rb'name="rv-token" content="([^"]+)"', roh).group(1).decode()
                    return
            except OSError:
                time.sleep(0.15)
        raise RuntimeError("Dienst antwortet nicht")

    def stopp(self):
        if self.prozess and self.prozess.poll() is None:
            self.prozess.terminate()
            self.prozess.wait(timeout=15)

    def anfrage(self, methode, pfad, daten=None, kopf=None, roh=None, token=""):
        c = http.client.HTTPConnection("127.0.0.1", self.port, timeout=60)
        k = {"Host": "127.0.0.1:%d" % self.port}
        t = self.token if token == "" else token
        if t:
            k["X-RV-Token"] = t
        koerper = None
        if daten is not None:
            koerper = json.dumps(daten).encode("utf-8")
            k["Content-Type"] = "application/json"
        if roh is not None:
            koerper = roh
        if koerper is not None:
            k["Content-Length"] = str(len(koerper))
        k.update(kopf or {})
        c.putrequest(methode, pfad, skip_host=True, skip_accept_encoding=True)
        for a, b in k.items():
            if b is not None:
                c.putheader(a, b)
        c.endheaders(koerper)
        r = c.getresponse()
        inhalt = r.read()
        c.close()
        try:
            j = json.loads(inhalt.decode("utf-8"))
        except ValueError:
            j = None
        return r.status, j, inhalt

    def stand(self):
        st, j, _ = self.anfrage("GET", "/api/stand")
        if st != 200:
            raise RuntimeError("stand: %s %s" % (st, j))
        return j

    def nach_name(self):
        return {r["datei"]: r for r in self.stand()["rechnungen"]}

    def warte(self, sekunden=40):
        ende = time.time() + sekunden
        while time.time() < ende:
            s = self.stand()
            if not s["lauf"]["aktiv"]:
                return s
            time.sleep(0.1)
        raise RuntimeError("Sendelauf endet nicht")

    def sende(self, ids, erneut=(), passwort=PASSWORT, test=False):
        st, j, _ = self.anfrage("POST", "/api/senden", {"ids": list(ids), "erneut": list(erneut),
                                                        "passwort": passwort, "test": test})
        if st != 200:
            return st, j, None
        return st, j, self.warte()["lauf"]


def protokoll_zeilen(wurzel):
    p = os.path.join(wurzel, "daten", "versandprotokoll.csv")
    if not os.path.exists(p):
        return []
    with open(p, "r", encoding="utf-8-sig", newline="") as f:
        return [z.rstrip("\r\n").split(";") for z in f.readlines()[1:] if z.strip()]


def ausgaenge(lauf):
    return {e["datei"]: e["status"] for e in lauf["ergebnisse"]} if lauf else {}


def main():
    wurzel = tempfile.mkdtemp(prefix="rv-pruefstand-")
    print("Testdaten: %s   Quelle: %s" % (wurzel, QUELLE))
    ordner = os.path.join(wurzel, "stick")
    aussen = os.path.join(wurzel, "aussen")
    os.makedirs(ordner)
    os.makedirs(aussen)
    os.makedirs(os.path.join(ordner, "unterordner"))

    att = Attrappe()
    smtp = _SmtpServer(("127.0.0.1", 0), _SmtpHandler)
    smtp.attrappe = att
    threading.Thread(target=smtp.serve_forever, daemon=True).start()
    with open(os.path.join(wurzel, "einstellungen.ini"), "w", encoding="utf-8") as f:
        f.write("[absender]\nname = Teststation GmbH\nadresse = %s\n[smtp]\nserver = 127.0.0.1\nport = %d\n"
                "sicherheit = keine\nbenutzer =\n[versand]\npause_sekunden = 0\nkopie_an_absender = ja\n"
                % (ABSENDER, smtp.server_address[1]))
    kunden_pfad = os.path.join(wurzel, "kunden.xlsx")
    schreibe_kunden(kunden_pfad, KUNDEN)

    gut = {9001: 201, 9002: 202, 9011: 206, 9012: 207, 9013: 208, 9014: 209, 9015: 210, 9016: 211,
           9017: 201, 9018: 201}
    for nr, k in gut.items():
        name = "Ganz Anderer" if nr == 9011 else "Musterkunde GmbH"
        schreibe(os.path.join(ordner, datei(nr, k)), rechnung(nr, k, name, zusatz=str(nr)))
    for nr, k in ((9003, 203), (9004, 204), (9005, 205), (9006, 999)):
        schreibe(os.path.join(ordner, datei(nr, k)), rechnung(nr, k, zusatz=str(nr)))
    schreibe(os.path.join(ordner, datei(9007, 201, "a")), rechnung(9007, 201, zusatz="a"))
    schreibe(os.path.join(ordner, datei(9007, 201, "b")), rechnung(9007, 201, zusatz="b"))
    schreibe(os.path.join(ordner, "kaputt.pdf"), b"%PDF-1.4\nkein echtes PDF\n" * 20)
    schreibe(os.path.join(ordner, datei(9008, 201)), rechnung(9009, 201, zusatz="9009"))
    schreibe(os.path.join(ordner, "notiz.txt"), b"keine Rechnung")
    schreibe(os.path.join(ordner, "unterordner", datei(9050, 201)), rechnung(9050, 201))
    schreibe(os.path.join(aussen, "ziel.pdf"), rechnung(9010, 201, zusatz="9010"))
    link = True
    try:
        os.symlink(os.path.join(aussen, "ziel.pdf"), os.path.join(ordner, datei(9010, 201, "link")))
    except (OSError, NotImplementedError):
        link = False
    bereit_soll = sorted(datei(nr, k) for nr, k in gut.items())

    d = Dienst(wurzel, ordner)
    merk = {}

    def t_schutz():
        hp = "127.0.0.1:%d" % d.port
        st, _, _ = d.anfrage("GET", "/api/stand")
        pruefe("Schnittstelle: mit Token und richtigem Host 200", st == 200, st)
        st, _, _ = d.anfrage("GET", "/api/stand", token=None)
        pruefe("Schnittstelle: ohne Token 403", st == 403, st)
        st, _, _ = d.anfrage("GET", "/api/stand", token=d.token[:-1] + ("A" if d.token[-1] != "A" else "B"))
        pruefe("Schnittstelle: falsches Token 403", st == 403, st)
        st, _, _ = d.anfrage("GET", "/api/stand", kopf={"Host": "boese.example:%d" % d.port})
        pruefe("Schnittstelle: fremder Host 403", st == 403, st)
        st, _, _ = d.anfrage("GET", "/", kopf={"Host": "boese.example:%d" % d.port})
        pruefe("Seite: fremder Host 403", st == 403, st)
        st, _, _ = d.anfrage("POST", "/api/einlesen", {}, kopf={"Origin": "http://" + hp})
        pruefe("Schnittstelle: eigene Herkunft 200", st == 200, st)
        st, _, _ = d.anfrage("POST", "/api/einlesen", {}, kopf={"Origin": "http://boese.example"})
        pruefe("Schnittstelle: fremde Herkunft (Origin) 403", st == 403, st)
        st, _, _ = d.anfrage("POST", "/api/einlesen", {}, kopf={"Sec-Fetch-Site": "same-origin"})
        pruefe("Schnittstelle: Sec-Fetch-Site same-origin 200", st == 200, st)
        st, _, _ = d.anfrage("POST", "/api/einlesen", {}, kopf={"Sec-Fetch-Site": "cross-site"})
        pruefe("Schnittstelle: Sec-Fetch-Site cross-site 403", st == 403, st)
        st, _, _ = d.anfrage("GET", "/", kopf={"Sec-Fetch-Site": "cross-site"}, token=None)
        pruefe("Seite: Sec-Fetch-Site cross-site 403", st == 403, st)
        st, _, _ = d.anfrage("POST", "/api/einlesen", roh=b"{}", kopf={"Content-Type": "text/plain"})
        pruefe("Schnittstelle: kein JSON-Typ 415", st == 415, st)
        gross = b'{"x":"' + b"a" * (65536 - 8) + b'"}'
        st, _, _ = d.anfrage("POST", "/api/einlesen", roh=gross, kopf={"Content-Type": "application/json"})
        pruefe("Schnittstelle: 65536 Bytes gehen durch", len(gross) == 65536 and st == 200, (len(gross), st))
        st, _, _ = d.anfrage("POST", "/api/einlesen", roh=gross[:-2] + b'a"}', kopf={"Content-Type": "application/json"})
        pruefe("Schnittstelle: 65537 Bytes 413", st == 413, st)
        st, _, _ = d.anfrage("GET", "/api/gibtsnicht")
        pruefe("Schnittstelle: unbekannter Weg 404", st == 404, st)
        st, _, roh = d.anfrage("GET", "/dienst.py")
        pruefe("Seite: liefert keine anderen Dateien aus", st == 404 and b"import" not in roh, st)

    def t_einlesen():
        r = d.nach_name()
        merk["r"] = r
        pruefe("Einlesen: 19 PDFs (mit Verknüpfung), Unterordner und txt bleiben draußen",
               len(r) == (19 if link else 18) and datei(9050, 201) not in r and "notiz.txt" not in r, sorted(r))
        bereit = sorted(n for n, x in r.items() if x["status"] == "bereit")
        pruefe("Einlesen: genau die 10 guten Rechnungen sind bereit", bereit == bereit_soll, bereit)
        a = r[datei(9001, 201)]
        pruefe("Einlesen: Felder der guten Rechnung stimmen",
               (a["rechnungsnummer"], a["kundennummer"], a["datum"], a["betrag"], a["zeitraum"], a["mails"])
               == ("009001", "201", "01.10.2026", "119,00", "01.09.2026 bis 30.09.2026", ["a201@kunde.test"]), a)
        pruefe("Einlesen: zwei Adressen eines Kunden", r[datei(9002, 202)]["mails"] == ["b202@kunde.test", "buch202@kunde.test"])

        def klaeren(name, wort):
            x = r.get(name)
            pruefe("Einlesen: %s steht unter Klären (%s)" % (name, wort),
                   bool(x) and x["status"] == "klaeren" and wort in " ".join(x["fehler"]), x and (x["status"], x["fehler"]))
        klaeren(datei(9003, 203), "Versand steht")
        klaeren(datei(9004, 204), "steht nicht")
        klaeren(datei(9005, 205), "steht nicht")
        klaeren(datei(9006, 999), "steht nicht")
        klaeren(datei(9007, 201, "a"), "dieselbe Rechnungsnummer")
        klaeren(datei(9007, 201, "b"), "dieselbe Rechnungsnummer")
        klaeren("kaputt.pdf", "")
        klaeren(datei(9008, 201), "Dateiname sagt")
        if link:
            klaeren(datei(9010, 201, "link"), "keine normale Datei")
        pruefe("Einlesen: Hinweis, wenn der Name der Tabelle nicht auf der Rechnung steht",
               any("steht nicht auf der Rechnung" in h for h in r[datei(9011, 206)]["hinweise"])
               and not r[datei(9001, 201)]["hinweise"], r[datei(9011, 206)]["hinweise"])
        s = d.stand()
        pruefe("Einlesen: Kundentabelle meldet doppelte Nummer und kaputte Adresse",
               any("204" in p for p in s["kunden"]["probleme"]) and any("205" in p for p in s["kunden"]["probleme"]),
               s["kunden"]["probleme"])

    ordner2 = os.path.join(wurzel, "stick2")

    def id_von(name):
        return d.nach_name()[name]["id"]

    def t_freigabe():
        a = id_von(datei(9001, 201))
        st, j, _ = d.sende([a])
        pruefe("Freigabe: ohne gespeicherten Mailtext wird nicht gesendet (400)", st == 400 and not att.mails, (st, j, len(att.mails)))
        st, j, lauf = d.sende([a], test=True)
        m = att.mails[-1] if att.mails else None
        pruefe("Testmail: geht ohne Freigabe raus, nur an die eigene Adresse",
               st == 200 and len(att.mails) == 1 and m["an"] == [ABSENDER], (st, j, m and m["an"]))
        if m:
            msg = email.message_from_bytes(m["roh"], policy=email.policy.default)
            pruefe("Testmail: Betreff beginnt mit [TEST]", str(msg["Subject"]).startswith("[TEST] "), msg["Subject"])
        pruefe("Testmail: steht nicht im Versandprotokoll", protokoll_zeilen(wurzel) == [], protokoll_zeilen(wurzel))
        pruefe("Testmail: Rechnung bleibt bereit", d.nach_name()[datei(9001, 201)]["status"] == "bereit")
        st, _, _ = d.anfrage("POST", "/api/mailtext", {"betreff": "Rechnung {gibtsnicht}", "text": "Hallo"})
        pruefe("Mailtext: unbekannter Platzhalter wird abgelehnt", st == 400, st)
        st, _, _ = d.anfrage("POST", "/api/mailtext", {"betreff": "Rechnung\nBcc: x@boese.test", "text": "Hallo"})
        pruefe("Mailtext: Zeilenumbruch im Betreff wird abgelehnt", st == 400, st)
        pruefe("Mailtext: nach den Ablehnungen weiter nicht freigegeben", d.stand()["mailtext"]["freigegeben"] is False)
        st, _, _ = d.anfrage("POST", "/api/mailtext", {
            "betreff": "Rechnung {rechnungsnummer} vom {rechnungsdatum}",
            "text": "{anrede},\n\nRechnung {rechnungsnummer}, Kunde {kundennummer}, {zeitraum}, {betrag} EUR.\n\n{absender}"})
        pruefe("Mailtext: gültiger Text wird gespeichert und ist freigegeben",
               st == 200 and d.stand()["mailtext"]["freigegeben"] is True, st)

    def t_senden():
        vorher = len(att.mails)
        a, b = id_von(datei(9001, 201)), id_von(datei(9002, 202))
        st, j, lauf = d.sende([a, b])
        aus = ausgaenge(lauf)
        pruefe("Senden: zwei Rechnungen, beide gesendet", st == 200 and sorted(aus.values()) == ["gesendet", "gesendet"]
               and len(att.mails) == vorher + 2, (st, j, aus, lauf and lauf["fehler"]))
        if len(att.mails) < vorher + 2:
            return
        m1, m2 = att.mails[vorher], att.mails[vorher + 1]
        pruefe("Senden: Empfänger kommen aus der Kundentabelle, Kopie an die eigene Adresse",
               m1["an"] == ["a201@kunde.test", ABSENDER]
               and m2["an"] == ["b202@kunde.test", "buch202@kunde.test", ABSENDER], (m1["an"], m2["an"]))
        msg = email.message_from_bytes(m1["roh"], policy=email.policy.default)
        pruefe("Senden: Kopie steht nicht im Mailkopf", msg["Bcc"] is None and ABSENDER not in str(msg["To"]), (msg["Bcc"], msg["To"]))
        pruefe("Senden: Betreff ist ausgefüllt", str(msg["Subject"]) == "Rechnung 009001 vom 01.10.2026", msg["Subject"])
        text = msg.get_body(("plain",)).get_content()
        pruefe("Senden: Text ist ausgefüllt (Anrede aus der Tabelle, keine Klammern übrig)",
               text.startswith("Sehr geehrter Herr Muster,") and "{" not in text
               and "Kunde 201, 01.09.2026 bis 30.09.2026, 119,00 EUR." in text and "Teststation GmbH" in text, text)
        anh = list(msg.iter_attachments())
        with open(os.path.join(ordner, datei(9001, 201)), "rb") as f:
            original = f.read()
        pruefe("Senden: genau ein Anhang, Byte für Byte die Datei vom Stick",
               len(anh) == 1 and anh[0].get_content() == original and anh[0].get_filename() == datei(9001, 201)
               and anh[0].get_content_type() == "application/pdf",
               (len(anh), anh and anh[0].get_filename(), anh and anh[0].get_content_type()))
        z = [x for x in protokoll_zeilen(wurzel) if x[2] == "9001"]
        pruefe("Protokoll: erst 'begonnen', dann 'gesendet'", [x[1] for x in z] == ["begonnen", "gesendet"], z)
        pruefe("Protokoll: Empfänger und Prüfsumme stehen drin",
               bool(z) and z[-1][6] == "a201@kunde.test" and z[-1][9] == hashlib.sha256(original).hexdigest(), z)
        archiv = os.path.join(wurzel, "daten", "archiv", time.strftime("%Y-%m"), datei(9001, 201))
        pruefe("Archiv: Kopie der gesendeten PDF liegt da", os.path.isfile(archiv) and open(archiv, "rb").read() == original)
        r = d.nach_name()
        pruefe("Senden: beide stehen danach unter Schon gesendet",
               r[datei(9001, 201)]["status"] == "gesendet" and r[datei(9002, 202)]["status"] == "gesendet")

    def t_doppelt():
        vorher = len(att.mails)
        a = id_von(datei(9001, 201))
        st, j, lauf = d.sende([a])
        pruefe("Doppelversand: schon gesendete Rechnung geht ohne Haken nicht noch einmal raus",
               len(att.mails) == vorher and ausgaenge(lauf).get(datei(9001, 201)) == "ausgelassen", (st, j, ausgaenge(lauf)))
        st, j, lauf = d.sende(["0" * 16])
        pruefe("Senden: unbekannte Kennung 409", st == 409 and len(att.mails) == vorher, (st, j))
        st, j, lauf = d.sende([id_von(datei(9006, 999))])
        pruefe("Senden: Rechnung unter Klären 400", st == 400 and len(att.mails) == vorher, (st, j))
        st, j, lauf = d.sende([a, a])
        pruefe("Senden: dieselbe Kennung zweimal 400", st == 400 and len(att.mails) == vorher, (st, j))
        st, j, lauf = d.sende([a], erneut=[a])
        pruefe("Doppelversand: mit Haken geht sie noch einmal raus",
               len(att.mails) == vorher + 1 and ausgaenge(lauf).get(datei(9001, 201)) == "gesendet", (st, j, ausgaenge(lauf)))

    def t_passwort():
        vorher, zeilen = len(att.mails), len(protokoll_zeilen(wurzel))
        st, j, lauf = d.sende([id_von(datei(9016, 211))], passwort="falsch-0815")
        pruefe("Passwort falsch: Lauf endet mit Anmeldefehler, nichts gesendet, nichts protokolliert",
               st == 200 and "Anmeldung abgelehnt" in (lauf or {}).get("fehler", "") and len(att.mails) == vorher
               and len(protokoll_zeilen(wurzel)) == zeilen, (st, j, lauf))
        pruefe("Passwort falsch: Rechnung bleibt bereit", d.nach_name()[datei(9016, 211)]["status"] == "bereit")
        st, j, lauf = d.sende([id_von(datei(9016, 211))], passwort="")
        pruefe("Passwort leer: 400", st == 400, (st, j))

    def t_ablehnung():
        name = datei(9011, 206)
        att.ablehnen = {"f206@kunde.test"}
        st, j, lauf = d.sende([id_von(name)])
        att.ablehnen = set()
        pruefe("Kundenadresse abgelehnt: Ausgang fehlgeschlagen (nicht gesendet, nicht unklar)",
               ausgaenge(lauf).get(name) == "fehlgeschlagen", (st, j, lauf))
        r = d.nach_name()[name]
        pruefe("Kundenadresse abgelehnt: Rechnung bleibt bereit, mit Hinweis auf den Fehlversuch",
               r["status"] == "bereit" and any("fehlgeschlagen" in h for h in r["hinweise"]), (r["status"], r["hinweise"]))
        vorher = len(att.mails)
        st, j, lauf = d.sende([id_von(name)])
        pruefe("Kundenadresse abgelehnt: zweiter Versuch geht ohne Haken durch",
               ausgaenge(lauf).get(name) == "gesendet" and len(att.mails) == vorher + 1
               and att.mails[-1]["an"] == ["f206@kunde.test", ABSENDER], (st, j, ausgaenge(lauf)))

    def t_teilablehnung():
        name = datei(9002, 202)
        a = id_von(name)
        att.ablehnen = {"buch202@kunde.test"}
        st, j, lauf = d.sende([a], erneut=[a])
        pruefe("Eine von zwei Kundenadressen abgelehnt: Ausgang unklar", ausgaenge(lauf).get(name) == "unklar", (st, j, lauf))
        att.ablehnen = {ABSENDER}
        vorher = len(att.mails)
        st, j, lauf = d.sende([a], erneut=[a])
        att.ablehnen = set()
        e = [x for x in (lauf or {}).get("ergebnisse", []) if x["datei"] == name]
        pruefe("Nur die Kopie abgelehnt: gilt als gesendet, mit Hinweis",
               bool(e) and e[0]["status"] == "gesendet" and "Kopie" in e[0]["meldung"] and len(att.mails) == vorher + 1
               and att.mails[-1]["an"] == ["b202@kunde.test", "buch202@kunde.test"], (st, j, lauf))

    def t_abbruch_leitung():
        a, b = datei(9012, 207), datei(9013, 208)
        att.abbruch_nach_data = 1
        st, j, lauf = d.sende([id_von(a), id_von(b)])
        aus = ausgaenge(lauf)
        pruefe("Leitung reißt nach dem Hochladen: Ausgang unklar", aus.get(a) == "unklar" and att.verschluckt == 1, (st, j, aus, lauf))
        pruefe("Leitung reißt: die nächste Rechnung geht nach neuer Anmeldung trotzdem raus", aus.get(b) == "gesendet", aus)
        r = d.nach_name()
        pruefe("Leitung reißt: Rechnung steht unter Unklar", r[a]["status"] == "unklar", r[a]["status"])
        vorher = len(att.mails)
        st, j, lauf = d.sende([r[a]["id"]])
        pruefe("Unklar: geht ohne Haken nicht noch einmal raus",
               len(att.mails) == vorher and ausgaenge(lauf).get(a) == "ausgelassen", (st, j, ausgaenge(lauf)))

    def t_geaendert():
        name = datei(9014, 209)
        alt = id_von(name)
        vorher = len(att.mails)
        schreibe(os.path.join(ordner, name), rechnung(9014, 209, betrag="999,00", zusatz="ausgetauscht"))
        st, j, lauf = d.sende([alt])
        pruefe("Datei nach dem Einlesen ausgetauscht: wird ausgelassen, nichts gesendet",
               len(att.mails) == vorher and ausgaenge(lauf).get(name) == "ausgelassen", (st, j, lauf))
        neu = id_von(name)
        pruefe("Datei ausgetauscht: nach dem Lauf neu eingelesen, neue Kennung, neuer Betrag",
               neu != alt and d.nach_name()[name]["betrag"] == "999,00", (alt, neu))
        schreibe_kunden(kunden_pfad, [k if k[0] != 209 else (209, "Aenderer", "ganz-neu@kunde.test", "", "") for k in KUNDEN])
        st, j, lauf = d.sende([neu])
        pruefe("Kundentabelle nach dem Einlesen geändert: wird ausgelassen, nichts gesendet",
               len(att.mails) == vorher and ausgaenge(lauf).get(name) == "ausgelassen", (st, j, lauf))
        st, j, lauf = d.sende([id_von(name)])
        pruefe("Kundentabelle geändert: nach neuem Einlesen geht es an die neue Adresse",
               len(att.mails) == vorher + 1 and att.mails[-1]["an"] == ["ganz-neu@kunde.test", ABSENDER], (st, j, lauf))

    def t_parallel():
        att.langsam = 1.5
        a, b = id_von(datei(9015, 210)), id_von(datei(9016, 211))
        st, j, _ = d.anfrage("POST", "/api/senden", {"ids": [a], "erneut": [], "passwort": PASSWORT, "test": False})
        st2, j2, _ = d.anfrage("POST", "/api/senden", {"ids": [b], "erneut": [], "passwort": PASSWORT, "test": False})
        st3, _, _ = d.anfrage("POST", "/api/einlesen", {})
        st4, _, _ = d.anfrage("POST", "/api/mailtext", {"betreff": "x", "text": "y"})
        lauf = d.warte()["lauf"]
        att.langsam = 0.0
        pruefe("Zweiter Tab: während ein Versand läuft, startet kein zweiter (409)", st == 200 and st2 == 409, (st, st2, j2))
        pruefe("Zweiter Tab: Einlesen und Mailtext sind solange gesperrt (409)", st3 == 409 and st4 == 409, (st3, st4))
        pruefe("Zweiter Tab: der erste Lauf endet sauber", ausgaenge(lauf).get(datei(9015, 210)) == "gesendet", lauf)
        pruefe("Zweiter Tab: die Rechnung des abgewiesenen Laufs ist nicht rausgegangen",
               d.nach_name()[datei(9016, 211)]["status"] == "bereit")

    def t_gesendet_bleibt():
        name = datei(9016, 211)
        st, j, lauf = d.sende([id_von(name)])
        pruefe("Vorlauf: 9016 gesendet", ausgaenge(lauf).get(name) == "gesendet", (st, j, lauf))
        att.ablehnen = {"k211@kunde.test"}
        a = id_von(name)
        st, j, lauf = d.sende([a], erneut=[a])
        att.ablehnen = set()
        pruefe("Vorlauf: der zweite Versuch mit Haken scheitert", ausgaenge(lauf).get(name) == "fehlgeschlagen", (st, j, lauf))
        pruefe("Gesendet bleibt gesendet, auch wenn ein späterer Versuch scheitert",
               d.nach_name()[name]["status"] == "gesendet", d.nach_name()[name]["status"])

    def t_abbrechen():
        a, b = datei(9017, 201), datei(9018, 201)
        att.langsam = 1.0
        vorher = len(att.mails)
        st, j, _ = d.anfrage("POST", "/api/senden", {"ids": [id_von(a), id_von(b)], "erneut": [],
                                                    "passwort": PASSWORT, "test": False})
        time.sleep(0.3)
        st2, _, _ = d.anfrage("POST", "/api/abbrechen", {})
        lauf = d.warte()["lauf"]
        att.langsam = 0.0
        pruefe("Abbrechen: die laufende Mail wird fertig, die nächste geht nicht mehr raus",
               st == 200 and st2 == 200 and len(att.mails) == vorher + 1 and "Abgebrochen" in lauf["fehler"]
               and ausgaenge(lauf) == {a: "gesendet"}, (st, st2, lauf))
        pruefe("Abbrechen: die zweite Rechnung bleibt bereit", d.nach_name()[b]["status"] == "bereit")

    def t_geheim():
        funde = []
        for basis, _o, dateien in os.walk(wurzel):
            for n in dateien:
                with open(os.path.join(basis, n), "rb") as f:
                    if PASSWORT.encode() in f.read():
                        funde.append(n)
        pruefe("Passwort: steht in keiner Datei (Protokoll, Zustand, Ausgabe des Diensts)", funde == [], funde)
        _, _, roh = d.anfrage("GET", "/api/stand")
        pruefe("Passwort: steht nicht im Stand, den der Browser bekommt", PASSWORT.encode() not in roh)
        pruefe("Attrappe: es gab echte Anmeldungen (sonst prüft der Geheim-Test nichts)", att.anmeldungen >= 8, att.anmeldungen)

    def t_neustart():
        st2 = subprocess.run(d.befehl(ordner), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
        pruefe("Zweiter Start: wird abgewiesen (Exit 2), der erste läuft weiter",
               st2.returncode == 2 and d.stand()["ordner"] == ordner, st2.returncode)
        d.stopp()
        os.makedirs(ordner2)
        shutil.copyfile(os.path.join(ordner, datei(9001, 201)), os.path.join(ordner2, "umbenannt.pdf"))
        for nr in (9020, 9021, 9022, 9023, 9024, 9025, 9026):
            schreibe(os.path.join(ordner2, datei(nr, 201)), rechnung(nr, 201, zusatz=str(nr)))
        d.start(ordner2)
        r = d.nach_name()
        pruefe("Neustart: Mailtext bleibt freigegeben", d.stand()["mailtext"]["freigegeben"] is True)
        # Die zwei Varianten nacheinander, nie zusammen im Ordner: sonst sperrt schon die
        # Doppel-Prüfung beide und das Protokoll würde gar nicht gefragt.
        vorher = len(att.mails)
        pruefe("Neustart, anderer Ordner: dieselbe Datei unter anderem Namen gilt als gesendet",
               r["umbenannt.pdf"]["status"] == "gesendet" and not r["umbenannt.pdf"]["fehler"], r["umbenannt.pdf"])
        st, j, lauf = d.sende([r["umbenannt.pdf"]["id"]])
        pruefe("Neustart: umbenannte Datei geht ohne Haken nicht noch einmal raus",
               len(att.mails) == vorher and ausgaenge(lauf).get("umbenannt.pdf") == "ausgelassen", (st, j, lauf))
        os.replace(os.path.join(ordner2, "umbenannt.pdf"), os.path.join(wurzel, "umbenannt.weg"))
        neu = datei(9001, 201, "neu")
        schreibe(os.path.join(ordner2, neu), rechnung(9001, 201, zusatz="anderer Inhalt"))
        d.anfrage("POST", "/api/einlesen", {})
        r = d.nach_name()
        pruefe("Neustart: dieselbe Rechnungsnummer mit anderem Inhalt gilt als gesendet",
               r[neu]["status"] == "gesendet" and not r[neu]["fehler"], r[neu])
        st, j, lauf = d.sende([r[neu]["id"]])
        pruefe("Neustart: dieselbe Rechnungsnummer mit anderem Inhalt geht ohne Haken nicht raus",
               len(att.mails) == vorher and ausgaenge(lauf).get(neu) == "ausgelassen", (st, j, lauf))
        pruefe("Neustart: neue Rechnung ist bereit", r[datei(9020, 201)]["status"] == "bereit", r[datei(9020, 201)])

    def t_protokoll_kaputt():
        p = os.path.join(wurzel, "daten", "versandprotokoll.csv")
        with open(p, "rb") as f:
            heil = f.read()
        zeile_begonnen = "2026-10-01 08:00:00;begonnen;9021;01.10.2026;201;Musterkunde GmbH;a201@kunde.test;119,00;x.pdf;;\r\n"
        with open(p, "ab") as f:
            f.write(zeile_begonnen.encode())
        d.anfrage("POST", "/api/einlesen", {})
        pruefe("Absturz mitten im Senden (nur 'begonnen' im Protokoll): Rechnung steht unter Unklar",
               d.nach_name()[datei(9021, 201)]["status"] == "unklar", d.nach_name()[datei(9021, 201)]["status"])
        for was, muell in (("beschädigte Zeile", b"nur;drei;felder\r\n"),
                           ("unbekannter Status", zeile_begonnen.replace("begonnen", "erledigt").encode())):
            schreibe(p, heil + muell)
            d.anfrage("POST", "/api/einlesen", {})
            r = d.nach_name()[datei(9020, 201)]
            pruefe("Protokoll (%s): nichts ist mehr bereit" % was, r["status"] == "klaeren", (r["status"], r["fehler"]))
            vorher = len(att.mails)
            st, j, lauf = d.sende([r["id"]])
            pruefe("Protokoll (%s): Senden geht nicht" % was, len(att.mails) == vorher and st == 400, (st, j))
        schreibe(p, heil)
        d.anfrage("POST", "/api/einlesen", {})
        pruefe("Protokoll wieder heil: Rechnung ist wieder bereit", d.nach_name()[datei(9020, 201)]["status"] == "bereit")

    def t_protokoll_luecken():
        p = os.path.join(wurzel, "daten", "versandprotokoll.csv")
        with open(p, "rb") as f:
            heil = f.read()
        name = datei(9021, 201)

        def zeile(status):
            return ("2026-10-01 08:00:00;%s;9021;01.10.2026;201;Musterkunde GmbH;a201@kunde.test;119,00;x.pdf;;\r\n"
                    % status).encode()
        schreibe(p, heil + zeile("begonnen") + zeile("fehlgeschlagen"))
        d.anfrage("POST", "/api/einlesen", {})
        pruefe("Gegenprobe: begonnen, dann fehlgeschlagen ist wieder bereit",
               d.nach_name()[name]["status"] == "bereit", d.nach_name()[name]["status"])
        schreibe(p, heil + zeile("begonnen") + zeile("begonnen") + zeile("fehlgeschlagen"))
        d.anfrage("POST", "/api/einlesen", {})
        r = d.nach_name()[name]
        pruefe("Abgerissener Versuch bleibt unklar, auch wenn ein späterer Versuch scheitert",
               r["status"] == "unklar", r["status"])
        vorher = len(att.mails)
        st, j, lauf = d.sende([r["id"]])
        pruefe("Abgerissener Versuch: ohne Haken geht nichts raus",
               len(att.mails) == vorher and ausgaenge(lauf).get(name) == "ausgelassen", (st, j, lauf))

        schreibe(p, b"")
        d.anfrage("POST", "/api/einlesen", {})
        r = d.nach_name()[datei(9020, 201)]
        pruefe("Leeres Protokoll (0 Bytes): nichts ist mehr bereit", r["status"] == "klaeren", (r["status"], r["fehler"]))
        schreibe(p, heil)
        d.anfrage("POST", "/api/einlesen", {})
        r = d.nach_name()[datei(9020, 201)]
        schreibe(p, b"")
        vorher = len(att.mails)
        st, j, lauf = d.sende([r["id"]])
        pruefe("Protokoll erst nach dem Einlesen geleert: Senden geht nicht, es bleibt leer",
               r["status"] == "bereit" and st == 409 and len(att.mails) == vorher and os.path.getsize(p) == 0, (st, j))
        schreibe(p, heil)
        d.anfrage("POST", "/api/einlesen", {})
        pruefe("Protokoll wieder heil: Rechnung ist wieder bereit", d.nach_name()[datei(9020, 201)]["status"] == "bereit")

    def t_alter_tab():
        name = datei(9022, 201)
        alt = id_von(name)
        vorher = len(att.mails)
        schreibe_kunden(kunden_pfad, [k if k[0] != 201 else (201, "Musterkunde GmbH", "anders201@kunde.test", "", "") for k in KUNDEN])
        d.anfrage("POST", "/api/einlesen", {})          # das macht der zweite Tab
        st, j, lauf = d.sende([alt])                    # der alte Tab kennt nur die alte Kennung
        pruefe("Alter Tab: nach geänderter Adresse und neuem Einlesen gilt die alte Kennung nicht mehr (409)",
               st == 409 and len(att.mails) == vorher, (st, j, lauf))
        neu = id_von(name)
        st, j, lauf = d.sende([neu])
        pruefe("Gegenprobe: mit der neuen Kennung geht es an die neue Adresse",
               neu != alt and len(att.mails) == vorher + 1 and att.mails[-1]["an"] == ["anders201@kunde.test", ABSENDER], (st, j, lauf))
        schreibe_kunden(kunden_pfad, KUNDEN)
        d.anfrage("POST", "/api/einlesen", {})

    def t_tabelle():
        from openpyxl import Workbook
        name = datei(9023, 201)

        def tabelle(kopf, zeilen):
            b = Workbook()
            b.active.append(kopf)
            for z in zeilen:
                b.active.append(list(z))
            b.save(kunden_pfad)
            d.anfrage("POST", "/api/einlesen", {})
            return d.nach_name()[name], d.stand()["kunden"]

        r, k = tabelle(["Kundennummer", "Name", "E-Mail", "E-Mail"], [(201, "Musterkunde GmbH", "alt@kunde.test", "richtig@kunde.test")])
        pruefe("Tabelle mit zwei E-Mail-Spalten: wird ganz abgelehnt, nichts ist bereit",
               r["status"] == "klaeren" and r["mails"] == [] and any("doppelt" in p for p in k["probleme"]), (r["status"], k))
        r, k = tabelle(["Kundennummer", "Firmennummer", "E-Mail"], [(201, 999, "a201@kunde.test")])
        pruefe("Tabelle mit Kundennummer und Firmennummer: wird ganz abgelehnt",
               r["status"] == "klaeren" and any("doppelt" in p for p in k["probleme"]), (r["status"], k))
        fuell = [(100000 + i, "Fuell", "f%d@kunde.test" % i, "", "") for i in range(4999)]
        kopf = ["Kundennummer", "Name", "E-Mail", "Anrede", "Versand"]
        r, k = tabelle(kopf, [(201, "Musterkunde GmbH", "a201@kunde.test", "", "")] + fuell)
        pruefe("Gegenprobe: Tabelle mit genau 5000 Zeilen wird gelesen", r["status"] == "bereit" and k["anzahl"] == 5000, (r["status"], k["anzahl"]))
        r, k = tabelle(kopf, [(201, "Musterkunde GmbH", "falsch@kunde.test", "", "")] + fuell
                       + [(201, "Musterkunde GmbH", "a201@kunde.test", "", "")])
        pruefe("Tabelle mit 5001 Zeilen (doppelte Nummer erst hinter der Grenze): wird ganz abgelehnt",
               r["status"] == "klaeren" and r["mails"] == [] and k["anzahl"] == 0
               and any("mehr als 5000" in p for p in k["probleme"]), (r["status"], k["anzahl"], k["probleme"][:2]))
        schreibe_kunden(kunden_pfad, KUNDEN)
        d.anfrage("POST", "/api/einlesen", {})

    def t_seiten():
        folge = [(60, 780, "R.-Nr: 009031 vom 01.10.2026 Firma: 000201"), (60, 500, "weitere Positionen")]
        schreibe(os.path.join(ordner2, datei(9030, 201)), pdf_seiten([kopfseite(9030, 201), [(60, 500, "Lieferschein fuer jemand anderen")]]))
        schreibe(os.path.join(ordner2, datei(9031, 201)), pdf_seiten([kopfseite(9031, 201), folge]))
        schreibe(os.path.join(ordner2, datei(9032, 201)), pdf_seiten([kopfseite(9032, 201), []]))
        d.anfrage("POST", "/api/einlesen", {})
        r = d.nach_name()
        a, b, c = r[datei(9030, 201)], r[datei(9031, 201)], r[datei(9032, 201)]
        pruefe("Zweite Seite ohne Kopf und ohne Folgeseiten-Zeile: Datei steht unter Klären",
               a["status"] == "klaeren" and any("Seite 2" in f for f in a["fehler"]), (a["status"], a["fehler"]))
        pruefe("Gegenprobe: zweite Seite mit Folgeseiten-Zeile ist bereit (2 Seiten)",
               b["status"] == "bereit" and b["seiten"] == 2, (b["status"], b["fehler"], b["seiten"]))
        pruefe("Zweite Seite ganz ohne Text (Scan): Datei steht unter Klären",
               c["status"] == "klaeren" and any("Seite 2" in f for f in c["fehler"]), (c["status"], c["fehler"]))
        vorher = len(att.mails)
        st, j, lauf = d.sende([a["id"]])
        pruefe("Datei mit fremder Seite: Senden geht nicht", st == 400 and len(att.mails) == vorher, (st, j))

    def t_pause():
        d.stopp()
        ini = os.path.join(wurzel, "einstellungen.ini")
        with open(ini, "r", encoding="utf-8") as f:
            alt_ini = f.read()
        with open(ini, "w", encoding="utf-8") as f:
            f.write(alt_ini.replace("pause_sekunden = 0", "pause_sekunden = 4"))
        d.start(ordner2)
        a, b = datei(9024, 201), datei(9025, 201)
        vorher = len(att.mails)
        st, j, _ = d.anfrage("POST", "/api/senden", {"ids": [id_von(a), id_von(b)], "erneut": [],
                                                    "passwort": PASSWORT, "test": False})
        ende = time.time() + 20
        while len(att.mails) == vorher and time.time() < ende:
            time.sleep(0.05)
        time.sleep(0.5)                                 # jetzt läuft die Pause von 4 Sekunden
        in_pause = d.stand()["lauf"]["aktiv"] and len(att.mails) == vorher + 1
        beginn = time.time()
        d.anfrage("POST", "/api/abbrechen", {})
        lauf = d.warte()["lauf"]
        dauer = time.time() - beginn
        pruefe("Probe: der Abbruch fiel wirklich in die Pause", in_pause and st == 200, (st, j, in_pause))
        pruefe("Abbrechen in der Pause: die nächste Rechnung geht nicht mehr raus",
               len(att.mails) == vorher + 1 and "Abgebrochen" in lauf["fehler"] and ausgaenge(lauf) == {a: "gesendet"}, lauf)
        pruefe("Abbrechen in der Pause: der Lauf endet sofort (unter 2 Sekunden)", dauer < 2.0, dauer)
        pruefe("Abbrechen in der Pause: die zweite Rechnung bleibt bereit", d.nach_name()[b]["status"] == "bereit")
        d.stopp()
        with open(ini, "w", encoding="utf-8") as f:
            f.write(alt_ini)
        d.start(ordner2)

    def t_grenze():
        d.stopp()
        ordner3 = os.path.join(wurzel, "stick3")
        os.makedirs(ordner3)
        for i in range(501):
            schreibe(os.path.join(ordner3, "x%03d.pdf" % i), b"kein pdf")
        d.start(ordner3)
        s = d.stand()
        pruefe("Grenze: 501 PDFs werden abgewiesen", "mehr als 500" in s["lese_fehler"] and s["rechnungen"] == [], s["lese_fehler"])
        os.replace(os.path.join(ordner3, "x500.pdf"), os.path.join(wurzel, "x500.weg"))
        st, _, _ = d.anfrage("POST", "/api/einlesen", {})
        pruefe("Grenze: 500 PDFs werden gelesen", st == 200 and len(d.stand()["rechnungen"]) == 500, st)

    def modul():
        # Der Dienst aus QUELLE (bei der Sabotage die kaputte Kopie), im Prüfstand-Prozess geladen.
        if QUELLE not in sys.path:
            sys.path.insert(0, QUELLE)
        import dienst
        return dienst

    def t_beenden():
        d.stopp()
        d.start(ordner)
        a = datei(9017, 201)
        pruefe("Version steht im Stand", re.fullmatch(r"\d+\.\d+\.\d+", str(d.stand().get("version"))) is not None,
               d.stand().get("version"))
        st, _, _ = d.anfrage("POST", "/api/beenden", {}, token=None)
        pruefe("Beenden: ohne Token abgewiesen, Programm läuft weiter", st == 403 and d.prozess.poll() is None, st)
        att.langsam = 2.0
        st, _, _ = d.anfrage("POST", "/api/senden", {"ids": [id_von(a)], "erneut": [id_von(a)],
                                                    "passwort": PASSWORT, "test": False})
        time.sleep(0.3)
        st2, _, _ = d.anfrage("POST", "/api/beenden", {})
        time.sleep(0.5)
        lebt = d.prozess.poll() is None
        # Ist der Dienst hier schon weg (Beenden trotz Versand), soll das ein FEHLER sein, kein Absturz.
        try:
            lauf = d.warte()["lauf"]
        except (OSError, RuntimeError, http.client.HTTPException) as e:
            lauf = {"ergebnisse": [], "nicht_erreichbar": type(e).__name__}
        att.langsam = 0.0
        pruefe("Beenden: während eines Versands abgewiesen, der Versand läuft fertig",
               st == 200 and st2 == 409 and lebt and ausgaenge(lauf) == {a: "gesendet"}, (st, st2, lebt, lauf))
        try:
            st3, _, _ = d.anfrage("POST", "/api/beenden", {})
        except (OSError, http.client.HTTPException) as e:
            st3 = type(e).__name__
        try:
            code = d.prozess.wait(timeout=15)
        except subprocess.TimeoutExpired:
            code = None
        pruefe("Beenden: Programm beendet sich sauber (Exit 0)", st3 == 200 and code == 0, (st3, code))

    def t_beendet_sperrt():
        D = modul()
        k = D.Kern(os.path.join(wurzel, "daten-kern"), os.path.join(wurzel, "einstellungen.ini"), kunden_pfad, ordner)
        ids = [r["id"] for r in k.stand()["rechnungen"] if r["status"] == "bereit"]
        try:
            k.senden_starten(ids[:1], [], PASSWORT, True)
            k.abbruch.set()
            vorher = None
        except D.Fehler as e:
            vorher = e.status
        k2 = D.Kern(os.path.join(wurzel, "daten-kern2"), os.path.join(wurzel, "einstellungen.ini"), kunden_pfad, ordner)
        k2.beenden()
        try:
            k2.senden_starten(ids[:1], [], PASSWORT, True)
            nachher = None
        except D.Fehler as e:
            nachher = (e.status, e.text)
        pruefe("Nach Beenden startet kein Versand mehr (vorher ging er)",
               ids and vorher is None and nachher is not None and nachher[0] == 409 and "beendet" in nachher[1],
               (len(ids), vorher, nachher))

    def t_datenwurzel():
        D = modul()
        prog = os.path.join(wurzel, "inst", "app")
        os.makedirs(prog, exist_ok=True)
        lokal = os.path.join(wurzel, "AppData", "Local")

        def wo(appdata, windows):
            try:
                return D.datenwurzel(prog, appdata, windows)
            except D.StartFehler:
                return "STARTFEHLER"
        pruefe("Datenordner: ohne Setup bleibt alles im Programmordner", wo(lokal, True) == prog, wo(lokal, True))
        with open(os.path.join(prog, D.INSTALL_MARKE), "w") as f:
            f.write("x")
        pruefe("Datenordner: nach Setup unter LOCALAPPDATA\\Rechnungsversand",
               wo(lokal, True) == os.path.join(lokal, "Rechnungsversand"), wo(lokal, True))
        pruefe("Datenordner: nicht unter Windows bleibt es beim Programmordner", wo(lokal, False) == prog)
        pruefe("Datenordner: installiert, LOCALAPPDATA leer: Start bricht ab, kein Ausweichen in den Programmordner",
               wo("", True) == "STARTFEHLER", wo("", True))
        pruefe("Datenordner: installiert, LOCALAPPDATA relativ: Start bricht ab",
               wo("relativ", True) == "STARTFEHLER", wo("relativ", True))
        os.remove(os.path.join(prog, D.INSTALL_MARKE))
        os.makedirs(os.path.join(wurzel, "inst", "python"))
        with open(os.path.join(wurzel, "inst", "python", "pythonw.exe"), "w") as f:
            f.write("x")
        pruefe("Datenordner: Marke fehlt, aber mitgeliefertes Python liegt daneben: gilt weiter als installiert",
               wo(lokal, True) == os.path.join(lokal, "Rechnungsversand"), wo(lokal, True))

    def t_dialog():
        D = modul()
        befehl, flags = D.dialog_befehl(windows=True)
        skript = ""
        if "-EncodedCommand" in befehl:
            skript = base64.b64decode(befehl[befehl.index("-EncodedCommand") + 1]).decode("utf-16-le")
        pruefe("Ordner-Dialog Windows: PowerShell mit festem Pfad, STA, ohne Profil",
               befehl[0].endswith("powershell.exe") and "WindowsPowerShell" in befehl[0]
               and "-STA" in befehl and "-NoProfile" in befehl, befehl[:4])
        pruefe("Ordner-Dialog Windows: ohne Konsolenfenster", flags == 0x08000000, flags)
        pruefe("Ordner-Dialog Windows: fester Text mit FolderBrowserDialog, Ausgabe als UTF-8",
               skript == D.ORDNER_DIALOG_PS and "FolderBrowserDialog" in skript and "UTF8" in skript)
        pruefe("Ordner-Dialog Windows: eigene Fehler des Skripts enden mit Exit 3, nicht mit 0",
               "catch { exit 3 }" in skript and "$ErrorActionPreference = 'Stop'" in skript)
        b2, f2 = D.dialog_befehl(windows=False)
        pruefe("Ordner-Dialog sonst: tkinter wie bisher", b2[:2] == [sys.executable, "-c"] and f2 == 0, b2[:2])
        k = D.Kern(os.path.join(wurzel, "daten-kern3"), os.path.join(wurzel, "einstellungen.ini"), kunden_pfad, "")
        gesehen = {}
        alt_run, alt_bef = D.subprocess.run, D.dialog_befehl

        def waehle(code, ausgabe, vorher=None):
            class Erg:
                stdout = ausgabe
                returncode = code

            def falsch_run(cmd, **kw):
                gesehen.update(kw, cmd=cmd)
                if vorher:
                    vorher()
                return Erg()
            D.subprocess.run = falsch_run
            D.dialog_befehl = lambda: (["PRUEF-BEFEHL"], 0x08000000)
            try:
                return k.ordner_waehlen()
            except D.Fehler as e:
                return (e.status, e.text)
            finally:
                D.subprocess.run, D.dialog_befehl = alt_run, alt_bef
        erg = waehle(0, b"")
        pruefe("Ordner-Dialog: Befehl und Startflags kommen beim Aufruf an",
               gesehen.get("cmd") == ["PRUEF-BEFEHL"] and gesehen.get("creationflags") == 0x08000000, gesehen)
        pruefe("Ordner-Dialog: abgebrochen (Exit 0, keine Ausgabe) ist kein Fehler", erg is False, erg)
        erg = waehle(3, b"")
        pruefe("Ordner-Dialog: Fehler des Fensters (Exit 3) wird gemeldet, nicht als Abbruch geschluckt",
               isinstance(erg, tuple) and erg[0] == 500, erg)
        erg = waehle(0, ordner.encode("utf-8"))
        pruefe("Ordner-Dialog: gültige Wahl wird übernommen", erg is True and k.ordner == ordner, (erg, k.ordner))

        def versand_beginnt():
            k.lauf["aktiv"] = True
        erg = waehle(0, aussen.encode("utf-8"), vorher=versand_beginnt)
        k.lauf["aktiv"] = False
        pruefe("Ordner-Dialog: beginnt währenddessen ein Versand, bleibt der Ordner, wie er war",
               isinstance(erg, tuple) and erg[0] == 409 and k.ordner == ordner, (erg, k.ordner))
        k.dialog_schloss.acquire()
        try:
            k.beenden()
            offen = "beendet"
        except D.Fehler as e:
            offen = e.status
        finally:
            k.dialog_schloss.release()
        pruefe("Beenden bei offenem Auswahlfenster wird abgewiesen", offen == 409 and not k.beendet, (offen, k.beendet))
        k.beenden()
        pruefe("Beenden ohne offenes Fenster geht (Positivprobe)", k.beendet is True)
        gesehen.clear()
        erg = waehle(0, aussen.encode("utf-8"))
        pruefe("Nach dem Beenden öffnet sich kein Auswahlfenster mehr",
               isinstance(erg, tuple) and erg[0] == 409 and "cmd" not in gesehen, (erg, gesehen))

    def t_faden():
        D = modul()
        k = D.Kern(os.path.join(wurzel, "daten-kern4"), os.path.join(wurzel, "einstellungen.ini"), kunden_pfad, ordner)
        ids = [r["id"] for r in k.stand()["rechnungen"] if r["status"] == "bereit"]

        def kaputt(ziel, argumente):
            raise RuntimeError("can't start new thread")
        k._starte_faden = kaputt
        try:
            k.senden_starten(ids[:1], [], PASSWORT, True)
            erg = "kein Fehler"
        except D.Fehler as e:
            erg = e.status
        except Exception as e:
            erg = type(e).__name__
        pruefe("Startet der Versand-Faden nicht: Fehlermeldung, und das Programm bleibt nicht auf 'Versand läuft' stehen",
               bool(ids) and erg == 500 and k.lauf["aktiv"] is False, (len(ids), erg, k.lauf["aktiv"]))

    def t_beenden_abriss():
        D = modul()
        k = D.Kern(os.path.join(wurzel, "daten-kern5"), os.path.join(wurzel, "einstellungen.ini"), kunden_pfad, "")
        p = freier_port()
        H = D.baue_handler(k, "pruef-token", p)

        def abriss(self, status, obj):
            raise BrokenPipeError()
        srv = D.Server(("127.0.0.1", p), type("Abriss", (H,), {"_json": abriss}))
        srv.handle_error = lambda *a: None
        faden = threading.Thread(target=srv.serve_forever, daemon=True)
        faden.start()
        try:
            c = http.client.HTTPConnection("127.0.0.1", p, timeout=10)
            c.request("POST", "/api/beenden", body=b"{}", headers={"X-RV-Token": "pruef-token",
                                                                  "Content-Type": "application/json"})
            c.getresponse().read()
        except (OSError, http.client.HTTPException):
            pass
        faden.join(8)
        faehrt_runter = not faden.is_alive()
        if not faehrt_runter:
            srv.shutdown()
        srv.server_close()
        pruefe("Beenden: reißt die Verbindung bei der Antwort ab, fährt das Programm trotzdem herunter",
               k.beendet and faehrt_runter, (k.beendet, faehrt_runter))

    def zweiter_start(port, w, sekunden=60):
        b = [sys.executable, os.path.join(QUELLE, "dienst.py"), "--port", str(port),
             "--daten", os.path.join(w, "daten"), "--einstellungen", os.path.join(w, "einstellungen.ini"),
             "--kunden", os.path.join(w, "kunden.xlsx"), "--kein-browser"]
        try:
            erg = subprocess.run(b, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=sekunden,
                                 env=dict(os.environ, PYTHONIOENCODING="utf-8"))
            return erg.returncode, erg.stdout.decode("utf-8", "replace")
        except subprocess.TimeoutExpired:
            return "läuft weiter (Timeout)", ""

    def t_fremder_port():
        class Fremd(socketserver.StreamRequestHandler):
            def handle(self):
                self.rfile.readline()
                # Meldet sich wie die alte Fassung ohne Setup: gleicher Name, Token-Stelle in der Seite.
                seite = b'<meta name="rv-token" content="abc">'
                self.wfile.write(b"HTTP/1.0 200 OK\r\nServer: Rechnungsversand\r\nContent-Length: %d\r\n\r\n%s"
                                 % (len(seite), seite))
        fs = socketserver.ThreadingTCPServer(("127.0.0.1", 0), Fremd)
        fs.daemon_threads = True
        threading.Thread(target=fs.serve_forever, daemon=True).start()
        w4 = os.path.join(wurzel, "fremd")
        os.makedirs(w4)
        shutil.copy(os.path.join(wurzel, "einstellungen.ini"), w4)
        shutil.copy(kunden_pfad, w4)
        code, aus = zweiter_start(fs.server_address[1], w4)
        fs.shutdown()
        fs.server_close()
        pruefe("Port von alter Fassung oder fremdem Programm belegt: Fehlermeldung (Exit 3), nicht 'läuft schon'",
               code == 3 and "anderen Programm" in aus and "läuft schon" not in aus, (code, aus[-200:]))
        d4 = Dienst(w4, ordner)
        try:
            code, aus = zweiter_start(d4.port, w4)
        finally:
            d4.stopp()
        pruefe("Zweiter Start bei laufendem Rechnungsversand: erkennt sich selbst (Exit 2)",
               code == 2 and "läuft schon" in aus, (code, aus[-200:]))

    def t_import_fehler():
        w5 = os.path.join(wurzel, "unvollstaendig")
        os.makedirs(w5)
        for n in os.listdir(QUELLE):
            if n.endswith((".py", ".html")) and n != "versand.py":
                shutil.copy(os.path.join(QUELLE, n), w5)
        erg = subprocess.run([sys.executable, os.path.join(w5, "dienst.py"), "--port", str(freier_port()),
                              "--daten", os.path.join(w5, "daten"), "--kein-browser"],
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60,
                             env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        aus = erg.stdout.decode("utf-8", "replace")
        pruefe("Fehlt eine Programmdatei: verständliche Meldung und Exit 4, keine nackte Fehlerspur",
               erg.returncode == 4 and "unvollständig" in aus and "Traceback" not in aus, (erg.returncode, aus[-300:]))

    def t_uebernahme_offen():
        D = modul()
        w6 = os.path.join(wurzel, "offen")
        os.makedirs(w6)
        shutil.copy(os.path.join(wurzel, "einstellungen.ini"), w6)
        shutil.copy(kunden_pfad, w6)
        with open(os.path.join(w6, D.UEBERNAHME_OFFEN), "w") as f:
            f.write("x")
        code, aus = zweiter_start(freier_port(), w6, sekunden=20)
        pruefe("Übernahme nicht abgeschlossen: das Programm startet nicht (Exit 7) und sagt warum",
               code == 7 and "Übernahme" in aus, (code, aus[-200:]))
        pruefe("Übernahme nicht abgeschlossen: im Datenordner wird nichts angelegt (kein daten, kein Log)",
               sorted(os.listdir(w6)) == sorted(["einstellungen.ini", "kunden.xlsx", D.UEBERNAHME_OFFEN]), os.listdir(w6))

    def t_ohne_konsole():
        w2 = os.path.join(wurzel, "ohne-konsole")
        os.makedirs(w2)
        shutil.copy(os.path.join(wurzel, "einstellungen.ini"), w2)
        shutil.copy(kunden_pfad, w2)

        class OhneKonsole(Dienst):
            def befehl(self, o):
                b = Dienst.befehl(self, o)
                code = ("import sys, runpy; sys.stdout = None; sys.stderr = None; sys.argv = %r; "
                        "runpy.run_path(%r, run_name='__main__')" % (b[1:], b[1]))
                return [sys.executable, "-c", code]
        try:
            d2 = OhneKonsole(w2, ordner)
            gestartet = True
        except RuntimeError as e:
            d2, gestartet = None, str(e)
        log = os.path.join(w2, "daten", "dienst.log")
        pruefe("Ohne Konsole (pythonw): Programm startet und antwortet", gestartet is True, gestartet)
        if d2 is None:
            return
        s = d2.stand()
        pruefe("Ohne Konsole: Stand kommt, Datenordner stimmt", s.get("datenordner") == w2, s.get("datenordner"))
        st, _, _ = d2.anfrage("POST", "/api/beenden", {})
        try:
            code = d2.prozess.wait(timeout=15)
        except subprocess.TimeoutExpired:
            code = None
            d2.stopp()
        inhalt = open(log, encoding="utf-8").read() if os.path.isfile(log) else ""
        pruefe("Ohne Konsole: Ausgaben landen in daten/dienst.log", "Läuft. Adresse" in inhalt and "Beendet." in inhalt,
               inhalt[-300:])
        pruefe("Ohne Konsole: kein Hinweis aufs schwarze Fenster", "Fenster offen lassen" not in inhalt)
        pruefe("Ohne Konsole: Beenden mit Exit 0", st == 200 and code == 0, (st, code))

    def t_isoliert():
        # Das mitgelieferte Windows-Python nimmt den Ordner des Skripts nicht in den Suchpfad.
        # "-I" stellt das nach: ohne eigenen Pfad-Eintrag findet der Dienst kunden.py nicht.
        w3 = os.path.join(wurzel, "isoliert")
        os.makedirs(w3)
        shutil.copy(os.path.join(wurzel, "einstellungen.ini"), w3)
        shutil.copy(kunden_pfad, w3)

        class Isoliert(Dienst):
            def befehl(self, o):
                b = Dienst.befehl(self, o)
                return [b[0], "-I"] + b[1:]
        try:
            d3 = Isoliert(w3, ordner)
            ok, n = True, len(d3.stand()["rechnungen"])
            d3.stopp()
        except RuntimeError as e:
            ok, n = str(e), 0
        pruefe("Isolierter Suchpfad (wie mitgeliefertes Python): Dienst startet und liest Rechnungen",
               ok is True and n > 0, (ok, n))

    try:
        for titel, f in (("Schutz der Schnittstelle", t_schutz), ("Einlesen", t_einlesen),
                         ("Freigabe, Testmail, Mailtext", t_freigabe), ("Senden", t_senden),
                         ("Doppelversand", t_doppelt), ("Passwort", t_passwort),
                         ("Kundenadresse abgelehnt", t_ablehnung), ("Teilablehnung", t_teilablehnung),
                         ("Leitung reißt", t_abbruch_leitung),
                         ("Datei oder Tabelle geändert", t_geaendert), ("Zweiter Tab", t_parallel),
                         ("Gesendet bleibt gesendet", t_gesendet_bleibt), ("Abbrechen", t_abbrechen),
                         ("Geheimnis", t_geheim), ("Neustart", t_neustart),
                         ("Protokoll beschädigt", t_protokoll_kaputt),
                         ("Protokoll: abgerissener Versuch, leere Datei", t_protokoll_luecken),
                         ("Alter Tab", t_alter_tab), ("Kundentabelle: Spalten und Zeilengrenze", t_tabelle),
                         ("Nicht zuordenbare Seiten", t_seiten), ("Abbrechen in der Pause", t_pause),
                         ("Grenze 500", t_grenze), ("Beenden", t_beenden),
                         ("Nach Beenden kein Versand", t_beendet_sperrt), ("Datenordner", t_datenwurzel),
                         ("Ordner-Dialog", t_dialog), ("Versand-Faden startet nicht", t_faden),
                         ("Beenden bei Verbindungsabriss", t_beenden_abriss), ("Belegter Port", t_fremder_port),
                         ("Programmdatei fehlt", t_import_fehler), ("Übernahme offen", t_uebernahme_offen),
                         ("Ohne Konsole", t_ohne_konsole),
                         ("Isolierter Suchpfad", t_isoliert)):
            abschnitt(titel, f)
    finally:
        d.stopp()
        smtp.shutdown()
    print("ERGEBNIS: %d OK, %d FEHLER, %d ABSTURZ" % (ZAHL["ok"], ZAHL["fehler"], ZAHL["absturz"]))
    return 0 if not ZAHL["fehler"] and not ZAHL["absturz"] else 1


if __name__ == "__main__":
    sys.exit(main())
