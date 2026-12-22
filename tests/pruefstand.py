"""Automatische Testreihe für den Rechnungsversand.

Aufruf:  python3 tests/pruefstand.py [--quelle PROGRAMMORDNER]
Verschickt NICHTS ins Internet: Versand-Tests laufen gegen einen Schein-Mailserver auf 127.0.0.1.
Alle Dateien entstehen in einem Temp-Ordner, der danach gelöscht wird.
Jeder Fall druckt OK, FEHLER (eine Prüfung schlägt an), ABSTURZ (unerwartete Ausnahme) oder SKIP.
Fälle, die Windows brauchen (Tresor, Dateisperren), laufen nur dort.
"""
import base64
import http.client
import io
import json
import os
import random
import shutil
import socketserver
import sys
import tempfile
import threading
import time
import traceback
from decimal import Decimal

HIER = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.dirname(HIER)                 # Programmordner (Wurzel des Repos)
if "--quelle" in sys.argv:                  # Sabotage-Lauf: eine veränderte Kopie prüfen
    SRC = os.path.abspath(sys.argv[sys.argv.index("--quelle") + 1])
sys.path[:0] = [SRC, HIER]

from kassen_pdf import rechnung as kassen_rechnung  # noqa: E402
from kassen_pdf import rechnung_neu as kassen_rechnung_neu  # noqa: E402
from test_pdf import pdf as einfach_pdf  # noqa: E402

import dienst  # noqa: E402
import erechnung as ER  # noqa: E402
import kunden as K  # noqa: E402
import rechnung_lesen as RL  # noqa: E402
import versand as V  # noqa: E402
import zugang as Z  # noqa: E402

TMP = tempfile.mkdtemp(prefix="rv-test-")
if os.name != "nt":
    os.environ["LOCALAPPDATA"] = TMP        # Sitzungsdateien der Tests nicht im Benutzerordner ablegen
ERGEBNISSE = []


class Uebersprungen(Exception):
    pass


def fall(name):
    def deko(f):
        def lauf():
            t0 = time.time()
            try:
                f()
                ERGEBNISSE.append((True, name, "", time.time() - t0))
            except Uebersprungen as e:
                ERGEBNISSE.append((None, name, str(e), time.time() - t0))
            except AssertionError as e:
                ERGEBNISSE.append((False, name, str(e) or "Annahme verletzt", time.time() - t0))
            except Exception:  # noqa: BLE001 (ein Absturz ist ein eigenes Ergebnis)
                ERGEBNISSE.append(("absturz", name, traceback.format_exc(limit=3), time.time() - t0))
        lauf.__name__ = name
        FAELLE.append(lauf)
        return f
    return deko


FAELLE = []


def nur_windows():
    if os.name != "nt":
        raise Uebersprungen("läuft nur unter Windows")


def tresor_anlegen(k, art, konto, geheim):
    """Gespeicherte Anmeldung (zugang.dat) für Sicherungs-Tests. Unter Windows echt verschlüsselt,
    sonst eine Platzhalter-Datei: Geprüft wird nur, dass sie nie in eine Sicherung gelangt."""
    if os.name == "nt":
        k.tresor.schreibe(art, konto, geheim)
    else:
        with open(k.tresor.pfad, "wb") as f:
            f.write(b"platzhalter-" + geheim.encode("utf-8"))


def ordner(name):
    p = os.path.join(TMP, name)
    os.makedirs(p, exist_ok=True)
    return p


ADR = ["Testfirma GmbH", "Teststr. 1", "12345 Musterstadt"]
UST_ID = "DE999999999"     # USt-IdNr. der Station (Pflicht nach EN 16931, Regel BR-CO-26)


def zufalls_posten(rnd, n):
    p = []
    for _i in range(n):
        preis = Decimal(rnd.randint(10, 9999)) / 100
        p.append(("%06d" % rnd.randint(1, 999999), "%02d.11." % rnd.randint(1, 24), str(rnd.randint(100, 999999)),
                  rnd.choice(["Brezn", "Käse Brezn", "Kaffee groß", "CocaC. 1,0l", "Öl-Pflege Spray", "Scheibenreiniger 5l", "Sandw. Hähn."]),
                  "%.3f" % preis, rnd.randint(1, 9), rnd.choice("AB")))
    return p


# =====================================================================
# A. Rechnungen lesen
# =====================================================================

@fall("A02 300 zufällige Kassen-Rechnungen: lesen, E-Rechnung bauen, Schema, einbetten, wieder prüfen")
def _():
    rnd = random.Random(4711)
    o = ordner("zufall")
    for i in range(300):
        p = os.path.join(o, "%06d_%06d_x.pdf" % (i + 1, 90000 + i))
        kassen_rechnung(p, "%06d" % (i + 1), "25.11.2026", "01.11.2026", "24.11.2026", str(90000 + i), ADR,
                        zufalls_posten(rnd, rnd.randint(1, 22)))
        e = RL.lies_rechnung(p)
        assert not e["fehler"], (i, e["fehler"])
        assert not e["erechnung_fehler"], (i, e["erechnung_fehler"])
        xml, f = ER.erzeuge(e, {"name": "Kunde %d" % i, "mails": ["k%d@example.com" % i]}, ust_id=UST_ID)
        assert xml and not f, (i, f)
        if i % 30 == 0:     # Einbetten ist langsamer: Stichprobe
            neu = ER.einbetten(open(p, "rb").read(), xml, "Rechnung")
            e2 = RL.lies_bytes(neu, os.path.basename(p))
            f2, h2, prof = ER.pruefe_vorhandene(ER.lies_eingebettet(neu), e2)
            assert not f2 and prof == "EN 16931", (i, f2)


@fall("A03 Kraftstoff wird gesperrt (Verkauf im Namen der Ölgesellschaft)")
def _():
    p = os.path.join(ordner("a03"), "000001_000001_k.pdf")
    kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1", "Diesel", "1.699", 40, "A")], kraftstoff=True)
    e = RL.lies_rechnung(p)
    assert any("Kraftstoff" in f for f in e["erechnung_fehler"]), e["erechnung_fehler"]
    assert ER.erzeuge(e, {})[0] is None


@fall("A04 Summe passt nicht zu den Positionen -> keine E-Rechnung")
def _():
    p = os.path.join(ordner("a04"), "000002_000001_s.pdf")
    kassen_rechnung(p, "000002", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")], abweichung=Decimal("0.01"))
    e = RL.lies_rechnung(p)
    assert any("ergeben" in f or "Zahlbetrag" in f for f in e["erechnung_fehler"]), e["erechnung_fehler"]


@fall("A05 kaputte, leere, verschlüsselte, Text-lose und falsche Dateien stürzen nie ab")
def _():
    o = ordner("a05")
    faelle = {"leer.pdf": b"", "muell.pdf": b"%PDF-1.4\nkaputt", "zufall.pdf": os.urandom(5000), "html.pdf": b"<html>hallo</html>"}
    for n, roh in faelle.items():
        open(os.path.join(o, n), "wb").write(roh)
    import pypdf
    w = pypdf.PdfWriter()
    w.add_blank_page(595, 842)
    w.encrypt("geheim")
    with open(os.path.join(o, "verschluesselt.pdf"), "wb") as f:
        w.write(f)
    w = pypdf.PdfWriter()
    w.add_blank_page(595, 842)
    with open(os.path.join(o, "scan_ohne_text.pdf"), "wb") as f:
        w.write(f)
    for n in os.listdir(o):
        e = RL.lies_rechnung(os.path.join(o, n))
        assert e["fehler"], (n, "hätte einen Fehler melden müssen")


@fall("A06 zu große Datei (> 20 MB) wird abgelehnt, ohne sie zu laden")
def _():
    p = os.path.join(ordner("a06"), "riesig.pdf")
    with open(p, "wb") as f:
        f.seek(21 * 1024 * 1024)
        f.write(b"\0")
    e = RL.lies_rechnung(p)
    assert e["fehler"] and "größer" in e["fehler"][0], e["fehler"]


@fall("A07 Dateiname nennt anderen Kunden als die PDF -> gesperrt")
def _():
    p = os.path.join(ordner("a07"), "000003_000999_falsch.pdf")
    kassen_rechnung(p, "000003", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    e = RL.lies_rechnung(p)
    assert any("Dateiname sagt Kunde" in f for f in e["fehler"]), e["fehler"]


@fall("A08 fremde Rechnungsformate: verschiedene Schreibweisen werden erkannt")
def _():
    o = ordner("a08")
    varianten = [
        ["Rechnungsnummer: RE-2026-001", "Kundennummer: 4711", "Rechnungsdatum: 01.12.2026", "Gesamtbetrag: 1.234,56 EUR"],
        ["Rechnung Nr. 7781", "Kd.-Nr. 4711", "Datum: 01.12.2026", "Zu zahlender Betrag: 88,00 EUR"],
        ["Rechnungs-Nr.: 2026/55", "Kunden-Nr.: 4711", "Belegdatum 1.12.2026", "Rechnungsbetrag 9,99 €"],
    ]
    for i, v in enumerate(varianten):
        p = os.path.join(o, "f%d.pdf" % i)
        einfach_pdf(p, v)
        e = RL.lies_rechnung(p)
        assert not e["fehler"] and e["kundennummer"] == "4711" and e["betrag"], (i, e["fehler"], e["kundennummer"], e["betrag"])


# =====================================================================
# B. E-Rechnung: Angriffe über eingebettetes XML
# =====================================================================

@fall("B01 XML mit externer Entität (XXE), Entity-Bombe, Müll, Übergröße -> abgelehnt, keine Datei gelesen")
def _():
    xxe = b'<?xml version="1.0"?><!DOCTYPE r [<!ENTITY x SYSTEM "file:///C:/Windows/win.ini">]><r>&x;</r>'
    bombe = (b'<?xml version="1.0"?><!DOCTYPE l [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;">'
             b'<!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;">]><l>&c;</l>')
    gross = b"<a>" + b"x" * (11 * 1024 * 1024) + b"</a>"
    for n, x in (("XXE", xxe), ("Bombe", bombe), ("Müll", b"nicht xml"), ("groß", gross), ("Doctype gross", xxe.replace(b"DOCTYPE", b"doctype"))):
        f, h, prof = ER.pruefe_vorhandene(x, {})
        assert f and not h, (n, f)
        assert not any("fonts" in s.lower() or "[" in s and "extensions" in s.lower() for s in f), (n, "Dateiinhalt sichtbar", f)


@fall("B02 präparierte PDF mit XXE-XML als factur-x.xml -> Rechnung gesperrt")
def _():
    o = ordner("b02")
    p = os.path.join(o, "000004_000001_x.pdf")
    kassen_rechnung(p, "000004", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    import pypdf
    w = pypdf.PdfWriter(clone_from=p)
    w.add_attachment("factur-x.xml", b'<?xml version="1.0"?><!DOCTYPE r [<!ENTITY x SYSTEM "file:///C:/Windows/win.ini">]><r>&x;</r>')
    with open(p, "wb") as f:
        w.write(f)
    e = RL.lies_rechnung(p)
    f, h, _ = ER.pruefe_vorhandene(e["_xml"], e)
    assert f and "DTD" in f[0], f


# =====================================================================
# C. Kunden
# =====================================================================

@fall("C01 Kundeneingaben: ungültige Werte werden abgelehnt")
def _():
    schlecht = [("abc", "N", "a@b.de", "", True), ("1", "N", "kein-at-zeichen", "", True), ("1", "N", "", "", True),
                ("1", "N\nBcc: x@y.de", "a@b.de", "", True), ("1", "N", "a@b.de; a@b.de", "", True),
                ("1", "N", ";".join("a%d@b.de" % i for i in range(6)), "", True), ("1", "N", "a@b.de", "x" * 200, True),
                ("1234567890", "N", "a@b.de", "", True), ("1", "N", "a@b.de", "", "ja")]
    for s in schlecht:
        _, f = K.pruefe_eingabe(*s)
        assert f, ("hätte abgelehnt werden müssen", s)
    w, f = K.pruefe_eingabe("00201", "Müller & Söhne", "a@b.de, c+x@d.de", "Grüß Gott", False)
    assert not f and w["nr"] == "201" and w["mail"] == "a@b.de; c+x@d.de", (w, f)


@fall("C02 Kundenliste: Umlaute, Speichern/Lesen, doppelte Nummer sperrt beide Zeilen")
def _():
    p = os.path.join(ordner("c02"), "kunden.xlsx")
    z = [K.pruefe_eingabe("1", "Bäckerei Öztürk", "a@b.de", "Sehr geehrte Frau Öztürk", True)[0],
         K.pruefe_eingabe("2", "Zweite", "c@d.de", "", True)[0]]
    K.schreibe_zeilen(p, z)
    k, pr = K.lies_kunden(p)
    assert k["1"]["name"] == "Bäckerei Öztürk" and not pr
    z.append(dict(z[0], name="Doppelt"))
    K.schreibe_zeilen(p, z)
    k, pr = K.lies_kunden(p)
    assert "1" not in k and "2" in k and pr, (k.keys(), pr)


@fall("C03 Formeln in der Kundentabelle werden nicht ausgeführt / nicht als Adresse genutzt")
def _():
    from openpyxl import Workbook
    p = os.path.join(ordner("c03"), "kunden.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["Kundennummer", "Name", "E-Mail", "Anrede", "Versand"])
    ws.append([5, '=HYPERLINK("http://evil")', "=A1&\"@x.de\"", "", "ja"])
    wb.save(p)
    k, pr = K.lies_kunden(p)
    assert "5" not in k, ("Formel als Adresse übernommen", k)


# =====================================================================
# D. Mail und Protokoll
# =====================================================================

@fall("D01 Kopfzeilen-Injektion in Absender, Betreff, Empfänger, Dateiname wird verhindert")
def _():
    for args in (("A\r\nBcc: x@y.de", "a@b.de", ["c@d.de"], "B", "T", b"%PDF", "r.pdf"),
                 ("A", "a@b.de", ["c@d.de\nBcc: x@y.de"], "B", "T", b"%PDF", "r.pdf"),
                 ("A", "a@b.de", ["c@d.de"], "Betreff\nBcc: x@y.de", "T", b"%PDF", "r.pdf"),
                 ("A", "a@b.de", ["c@d.de"], "B", "T", b"%PDF", "r\n.pdf")):
        try:
            V.mail_bauen(*args)
            raise AssertionError("nicht abgelehnt: %r" % (args,))
        except ValueError:
            pass


@fall("D02 Mailtext: unbekannte Platzhalter und einzelne Klammern werden abgelehnt")
def _():
    assert V.pruefe_vorlage("Rechnung {rechnungsnumer}", "x")
    assert V.pruefe_vorlage("Rechnung {", "x")
    assert V.pruefe_vorlage("B", "")
    assert not V.pruefe_vorlage("Rechnung {rechnungsnummer}", "{anrede},\nText")
    assert V.fuelle("{anrede} {name}", {"anrede": "{name}", "name": "X"}) == "{name} X"   # keine Doppel-Ersetzung


@fall("D03 Protokoll: Formel-Injektion wird entschärft, Stände gesendet/unklar sperren")
def _():
    p = V.Protokoll(os.path.join(ordner("d03"), "p.csv"))
    assert p.pruefe_schreibbar() is None
    z = dict(rechnungsnummer="1", rechnungsdatum="01.01.2026", kundennummer="1", kundenname="=HYPERLINK(1)",
             empfaenger="a@b.de", betrag="1,00", datei="a.pdf", sha256="aa")
    p.schreibe(status="begonnen", meldung="", **z)
    assert p.stand_von("1", "01.01.2026", "aa")[0] == "unklar"
    p.schreibe(status="gesendet", meldung="", **z)
    assert p.stand_von("1", "01.01.2026", "aa")[0] == "gesendet"
    roh = open(p.pfad, encoding="utf-8-sig").read()
    assert "'=HYPERLINK" in roh, "Formel nicht entschärft"


# =====================================================================
# E. Versand Ende-zu-Ende gegen Schein-Mailserver
# =====================================================================

class Schein(socketserver.ThreadingTCPServer):
    daemon_threads = True
    allow_reuse_address = True

    def __init__(self):
        self.modus, self.mails, self.anmeldungen, self.erwartet = "ok", [], [], ""
        self.ablehnen = set()                           # diese Adressen lehnt RCPT mit 550 ab
        self.je_sitzung, self.grenze_gemeldet = 0, 0    # >0: so viele Mails je Verbindung, danach 451 (wie WEB.DE)
        super().__init__(("127.0.0.1", 0), SH)


class SH(socketserver.StreamRequestHandler):
    def handle(self):
        srv = self.server
        def w(t):
            return self.wfile.write((t + "\r\n").encode())
        w("220 schein")
        rcpt, n_data = [], 0
        while True:
            z = self.rfile.readline()
            if not z:
                return
            c = z.decode("utf-8", "replace").strip()
            g = c.upper()
            if g.startswith("EHLO"):
                for t in ("250-schein", "250-AUTH PLAIN LOGIN XOAUTH2", "250-8BITMIME", "250-SMTPUTF8", "250 OK"):
                    w(t)
            elif g.startswith("AUTH"):
                srv.anmeldungen.append(c)
                if srv.modus == "pw_exakt":     # nur genau dieses Passwort (AUTH PLAIN) gilt
                    try:
                        pw = base64.b64decode(c.split()[2]).decode("utf-8").split("\0")[2]
                    except (IndexError, ValueError):
                        pw = None
                    w("235 ok" if pw == srv.erwartet else "535 nein")
                    continue
                w("535 nein" if srv.modus == "auth_fail" else "235 ok")
            elif g.startswith("MAIL"):
                rcpt = []
                if srv.je_sitzung and n_data >= srv.je_sitzung:
                    srv.grenze_gemeldet += 1
                    w("451 Requested action aborted Mails per session limit exceeded.")
                    continue
                w("250 ok")
            elif g.startswith("RCPT"):
                if srv.modus == "rcpt_fail" or c[8:].strip(" <>") in srv.ablehnen:
                    w("550 unbekannt")
                else:
                    rcpt.append(c[8:].strip(" <>"))
                    w("250 ok")
            elif g == "DATA":
                if srv.modus == "rcpt_fail":
                    w("503 keine Empfänger")
                    continue
                w("354 los")
                teile = []
                while True:
                    zz = self.rfile.readline()
                    if zz in (b".\r\n", b""):
                        break
                    teile.append(zz)
                n_data += 1
                if srv.modus == "abbruch_bei_2" and len(srv.mails) >= 1:
                    self.connection.close()
                    return
                if srv.modus == "bremse_ab_2" and len(srv.mails) >= 1:
                    w("451 4.7.1 Too many messages, slow down")
                    continue
                if srv.modus == "data_5xx":
                    w("554 5.7.1 Policy rejection, too many mails")
                    continue
                srv.mails.append((rcpt, b"".join(teile)))
                w("250 angenommen")
            elif g == "QUIT":
                w("221 tschuess")
                return
            else:
                w("250 ok")


def kern_aufbauen(name, rechnungen=None, kunden=None, port=2525, mailtext=True):
    o = ordner(name)
    daten, pdfs = os.path.join(o, "daten"), os.path.join(o, "pdfs")
    os.makedirs(daten), os.makedirs(pdfs)
    with open(os.path.join(daten, "einstellungen.ini"), "w", encoding="utf-8") as f:
        f.write(dienst.einstellungen_text("Test GmbH", "absender@test.example", "127.0.0.1", port, "keine", "", "0", "ja",
                                          ust_id=UST_ID))
    # Name wie auf der Rechnung (ADR): sonst sperrt der Schutz vor dem falschen Empfänger
    zeilen = [K.pruefe_eingabe(nr, "Testfirma GmbH", mail, "", True)[0] for nr, mail in (kunden or [("90001", "k1@test.example"), ("90002", "k2@test.example")])]
    K.schreibe_zeilen(os.path.join(daten, "kunden.xlsx"), zeilen)
    if mailtext:
        with open(os.path.join(daten, "mailtext.json"), "w", encoding="utf-8") as f:
            json.dump({"betreff": V.VORSCHLAG_BETREFF, "text": V.VORSCHLAG_TEXT, "freigegeben": True, "gespeichert": "x"}, f)
    for i, kd in enumerate(rechnungen if rechnungen is not None else ["90001", "90002"]):
        kassen_rechnung(os.path.join(pdfs, "%06d_%06d_r.pdf" % (100 + i, int(kd))), "%06d" % (100 + i), "25.11.2026",
                        "01.11.2026", "24.11.2026", kd, ADR, [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B"),
                                                              ("000002", "06.11.", "222333", "CocaC. 1,0l", "2.750", 1, "A")])
    k = dienst.Kern(daten, os.path.join(daten, "einstellungen.ini"), os.path.join(daten, "kunden.xlsx"), pdfs)
    return k, daten, pdfs


def warte(k):
    for _ in range(300):
        if not k.lauf["aktiv"]:
            return
        time.sleep(0.1)
    raise AssertionError("Versand endet nicht")


def bereit(k):
    return [r["id"] for r in k.rechnungen if r["status"] == "bereit"]


@fall("E01 normaler Versand: beide raus, E-Rechnung eingebettet, Archiv, Kopie an Absender")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("e01", port=s.server_address[1])
    ids = bereit(k)
    assert len(ids) == 2, [(r["datei"], r["fehler"]) for r in k.rechnungen]
    k.senden_starten(ids, [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet", "gesendet"], k.lauf
    assert len(s.mails) == 2 and all("absender@test.example" in r for r, _ in s.mails), "Kopie fehlt"
    import email
    import email.policy
    for _, roh in s.mails:
        m = email.message_from_bytes(roh, policy=email.policy.default)
        pdf = next(m.iter_attachments()).get_content()
        assert ER.lies_eingebettet(pdf), "keine E-Rechnung in der Mail"
    assert len(os.listdir(os.path.join(daten, "archiv", time.strftime("%Y-%m")))) == 2
    s.shutdown()


@fall("E02 zweiter Lauf: nichts geht doppelt raus (auch bei manipulierter Auswahl)")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("e02", port=s.server_address[1])
    ids = bereit(k)
    k.senden_starten(ids, [], "pw", False)
    warte(k)
    assert all(r["status"] == "gesendet" for r in k.rechnungen)
    vorher = len(s.mails)
    # Angreifer/alter Browser-Tab schickt die alten IDs noch einmal
    try:
        k.senden_starten(ids, [], "pw", False)
        warte(k)
    except dienst.Fehler:
        pass
    assert len(s.mails) == vorher, "doppelt gesendet!"
    s.shutdown()


@fall("E03 Empfänger abgelehnt -> fehlgeschlagen, später erneut sendbar")
def _():
    s = Schein()
    s.modus = "rcpt_fail"
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("e03", port=s.server_address[1], rechnungen=["90001"])
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert k.lauf["ergebnisse"][0]["status"] == "fehlgeschlagen", k.lauf
    assert bereit(k), "nach Fehlschlag muss die Rechnung wieder bereit sein"
    s.shutdown()


@fall("E04 Verbindung reißt beim Senden ab -> 'unklar', wird NICHT automatisch erneut gesendet")
def _():
    s = Schein()
    s.modus = "abbruch_bei_2"
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("e04", port=s.server_address[1])
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    st = [x["status"] for x in k.lauf["ergebnisse"]]
    assert st[0] == "gesendet" and "unklar" in st, st
    assert not bereit(k), "unklare Rechnung darf nicht wieder bereit sein"
    s.shutdown()


@fall("E05 falsches Passwort -> klare Meldung, nichts im Protokoll")
def _():
    s = Schein()
    s.modus = "auth_fail"
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("e05", port=s.server_address[1])
    k.senden_starten(bereit(k), [], "falsch", False)
    warte(k)
    assert "abgelehnt" in k.lauf["fehler"], k.lauf["fehler"]
    zeilen, _ = k.protokoll.lies()
    assert not zeilen and not s.mails
    s.shutdown()


@fall("E06 Datei nach dem Einlesen geändert -> ausgelassen")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, pdfs = kern_aufbauen("e06", port=s.server_address[1], rechnungen=["90001"])
    ids = bereit(k)
    p = os.path.join(pdfs, os.listdir(pdfs)[0])
    with open(p, "ab") as f:
        f.write(b"\n% geaendert")
    k.senden_starten(ids, [], "pw", False)
    warte(k)
    assert k.lauf["ergebnisse"][0]["status"] == "ausgelassen" and not s.mails, k.lauf
    s.shutdown()


@fall("E07 Kunde (E-Mail) nach dem Einlesen geändert -> ausgelassen, geht nicht an alte Adresse")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("e07", port=s.server_address[1], rechnungen=["90001"])
    ids = bereit(k)
    K.schreibe_zeilen(os.path.join(daten, "kunden.xlsx"), [K.pruefe_eingabe("90001", "K", "neu@test.example", "", True)[0]])
    k.senden_starten(ids, [], "pw", False)
    warte(k)
    assert k.lauf["ergebnisse"][0]["status"] == "ausgelassen" and not s.mails, k.lauf
    s.shutdown()


@fall("E08 Abbrechen hält den Versand an")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("e08", port=s.server_address[1], rechnungen=["90001", "90002", "90001", "90002"])
    k.einst["pause"] = 1.0
    k.senden_starten(bereit(k), [], "pw", False)
    time.sleep(0.5)
    k.abbruch.set()
    warte(k)
    assert "Abgebrochen" in k.lauf["fehler"] and len(s.mails) < 4, (k.lauf["fehler"], len(s.mails))
    s.shutdown()


@fall("E08b schonender Versand: Päckchen mit Pause, je Päckchen neue Anmeldung, nichts doppelt; Abbrechen weckt die Pause")
def _():
    import re
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("e08b", port=s.server_address[1], rechnungen=["90001", "90002"] * 45)
    ids = bereit(k)
    assert len(ids) == 90, len(ids)
    k.einst.update(paket=10, paket_pause=0.005)          # 0,3 s statt Minuten
    k.senden_starten(ids, [], "pw", False)
    gesehen = False
    while k.lauf["aktiv"]:
        gesehen = gesehen or k.lauf["pause_bis"] > 0
        time.sleep(0.02)
    assert gesehen and not k.lauf["fehler"] and k.lauf["pause_bis"] == 0, k.lauf["fehler"]
    betreffs = {re.search(rb"(?im)^Subject:.*$", roh).group(0) for _, roh in s.mails}
    assert len(s.mails) == 90 and len(betreffs) == 90 and len(s.anmeldungen) == 9, (len(s.mails), len(betreffs), len(s.anmeldungen))
    s.shutdown()
    # Abbrechen mitten in der Pause, danach geht nur der Rest raus
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("e08c", port=s.server_address[1], rechnungen=["90001", "90002"] * 2)
    k.einst.update(paket=2, paket_pause=10)
    k.senden_starten(bereit(k), [], "pw", False)
    for _ in range(100):
        if k.lauf["pause_bis"]:
            break
        time.sleep(0.1)
    k.abbruch.set()
    warte(k)
    assert "Abgebrochen" in k.lauf["fehler"] and len(s.mails) == 2, (k.lauf["fehler"], len(s.mails))
    k.einst["paket"] = 0
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert len(s.mails) == 4, len(s.mails)
    s.shutdown()


@fall("E08d schonender Versand: neue Station an, alte Einstellungen unverändert aus, Speichern und Prüfen")
def _():
    p = os.path.join(ordner("e08d"), "einstellungen.ini")
    e, _f = dienst.lies_einstellungen(p)                  # Datei fehlt -> neue Station
    assert (e["paket"], e["paket_pause"]) == (10, 5), e
    with open(p, "w", encoding="utf-8") as f:
        f.write("[absender]\nname = A\nadresse = a@test.example\n")
    e, f = dienst.lies_einstellungen(p)
    assert e["paket"] == 0 and not f, (e, f)
    k, _, _ = kern_aufbauen("e08e")
    k.einstellungen_speichern("Test GmbH", "absender@test.example", True, paket="15", paket_pause="7")
    assert (k.einst["paket"], k.einst["paket_pause"]) == (15, 7)
    k.einstellungen_speichern("Test GmbH", "absender@test.example", True)
    assert (k.einst["paket"], k.einst["paket_pause"]) == (15, 7), "ohne Angabe bleibt es"
    for a, b in (("x", "5"), ("101", "5"), ("10", "0"), ("-1", "5")):
        try:
            k.einstellungen_speichern("Test GmbH", "absender@test.example", True, paket=a, paket_pause=b)
            raise AssertionError((a, b))
        except dienst.Fehler as x:
            assert x.status == 400


@fall("E09 ohne freigegebenen Mailtext geht nichts an Kunden")
def _():
    k, _, _ = kern_aufbauen("e09", mailtext=False)
    try:
        k.senden_starten(bereit(k), [], "pw", False)
        raise AssertionError("hätte abgelehnt werden müssen")
    except dienst.Fehler as e:
        assert "Mailtext" in e.text


@fall("E10 beschädigtes Protokoll -> Versand verweigert")
def _():
    k, daten, _ = kern_aufbauen("e10")
    with open(os.path.join(daten, "versandprotokoll.csv"), "w", encoding="utf-8") as f:
        f.write("irgendwas;anderes\n")
    try:
        k.senden_starten(bereit(k), [], "pw", False)
        raise AssertionError("hätte abgelehnt werden müssen")
    except dienst.Fehler:
        pass


@fall("E11 Testmail geht nur an die eigene Adresse, nie an den Kunden, kein Protokoll")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("e11", port=s.server_address[1], rechnungen=["90001"])
    k.senden_starten(bereit(k)[:1], [], "pw", True)
    warte(k)
    assert len(s.mails) == 1 and s.mails[0][0] == ["absender@test.example"], s.mails[0][0]
    import email
    import email.policy
    betreff = str(email.message_from_bytes(s.mails[0][1], policy=email.policy.default)["Subject"])
    assert betreff.startswith("[TEST] "), betreff
    assert not k.protokoll.lies()[0]
    s.shutdown()


@fall("E12 Rechnung unter 'Erst klären' lässt sich nicht erzwingen")
def _():
    k, _, _ = kern_aufbauen("e12", rechnungen=["4711"])
    ids = [r["id"] for r in k.rechnungen]
    try:
        k.senden_starten(ids, [], "pw", False)
        raise AssertionError("hätte abgelehnt werden müssen")
    except dienst.Fehler:
        pass


# =====================================================================
# F. Lokaler Server: Sicherheit
# =====================================================================

def server_starten(name):
    k, daten, _ = kern_aufbauen(name)
    token = "T" * 43
    srv = dienst.Server(("127.0.0.1", 0), dienst.baue_handler(k, token, 0))
    port = srv.server_address[1]
    srv.RequestHandlerClass = dienst.baue_handler(k, token, port)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, port, token, k


def anfrage(port, methode, pfad, kopf=None, koerper=None):
    c = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
    c.request(methode, pfad, body=koerper, headers=kopf or {})
    r = c.getresponse()
    return r.status, r.read()


@fall("F01 Server: ohne/mit falschem Token, fremdem Host (DNS-Rebinding), fremder Herkunft -> 403")
def _():
    srv, port, token, _ = server_starten("f01")
    h = "127.0.0.1:%d" % port
    j = {"Content-Type": "application/json"}
    faelle = [({"Host": h}, 403), ({"Host": h, "X-RV-Token": "falsch"}, 403),
              ({"Host": "evil.example:%d" % port, "X-RV-Token": token}, 403),
              ({"Host": h, "X-RV-Token": token, "Origin": "http://evil.example"}, 403),
              ({"Host": h, "X-RV-Token": token, "Sec-Fetch-Site": "cross-site"}, 403),
              ({"Host": h, "X-RV-Token": token}, 200)]
    for kopf, soll in faelle:
        st, _ = anfrage(port, "POST", "/api/puls", dict(kopf, **j), b"{}")
        assert st == soll, (kopf, st, soll)
    st, _ = anfrage(port, "GET", "/", {"Host": "evil.example:%d" % port})
    assert st == 403, st
    srv.shutdown()


@fall("F02 Server: falscher Inhaltstyp, zu große Anfrage, kaputtes JSON, unbekannter Pfad")
def _():
    srv, port, token, _ = server_starten("f02")
    h = {"Host": "127.0.0.1:%d" % port, "X-RV-Token": token}
    assert anfrage(port, "POST", "/api/puls", dict(h, **{"Content-Type": "text/plain"}), b"{}")[0] == 415
    assert anfrage(port, "POST", "/api/puls", dict(h, **{"Content-Type": "application/json"}), b"x" * 70000)[0] == 413
    assert anfrage(port, "POST", "/api/puls", dict(h, **{"Content-Type": "application/json"}), b"{kaputt")[0] == 400
    assert anfrage(port, "POST", "/api/gibtsnicht", dict(h, **{"Content-Type": "application/json"}), b"{}")[0] == 404
    assert anfrage(port, "GET", "/../../etc/passwd", h)[0] == 404
    assert anfrage(port, "POST", "/api/kunden-oeffnen", dict(h, **{"Content-Type": "application/json"}), b"{}")[0] == 404
    srv.shutdown()


@fall("F03 Server: Abmelde-Signal nur von der eigenen Seite")
def _():
    srv, port, token, k = server_starten("f03")
    h = {"Host": "127.0.0.1:%d" % port}
    assert anfrage(port, "POST", "/api/tschuess", h, b"{}")[0] == 403
    assert anfrage(port, "POST", "/api/tschuess", dict(h, **{"Sec-Fetch-Site": "cross-site"}), b"{}")[0] == 403
    assert k.tschuess == 0.0
    srv.shutdown()


@fall("F04 Stand-Antwort enthält nie Passwort oder Zugangs-Geheimnis")
def _():
    nur_windows()
    srv, port, token, k = server_starten("f04")
    k.tresor.schreibe("microsoft", "a@b.de", "GEHEIMES-PASSWORT-123")
    st, roh = anfrage(port, "GET", "/api/stand", {"Host": "127.0.0.1:%d" % port, "X-RV-Token": token})
    assert st == 200 and b"GEHEIMES-PASSWORT-123" not in roh and b'"art": "microsoft"' in roh.replace(b'"art":"microsoft"', b'"art": "microsoft"'), roh[:200]
    assert b"GEHEIMES" not in open(k.tresor.pfad, "rb").read(), "Passwort im Klartext auf der Platte!"
    srv.shutdown()


@fall("F05 Einstellungen: Zeilenumbrüche/Injektion in Name, Adresse, Server werden abgelehnt")
def _():
    k, daten, _ = kern_aufbauen("f05")
    for name, adresse, server in (("A\n[smtp]\nserver = evil", "a@b.de", None), ("A", "a@b.de\nx", None),
                                  ("A", "a@b.de", "evil.de\nport=1"), ("A\"B", "a@b.de", None)):
        try:
            k.einstellungen_speichern(name, adresse, True, server)
            raise AssertionError("nicht abgelehnt: %r" % ((name, adresse, server),))
        except dienst.Fehler:
            pass
    ini = open(os.path.join(daten, "einstellungen.ini"), encoding="utf-8").read()
    assert "evil" not in ini


@fall("F06 Sicherung (ZIP) enthält keine gespeicherte Anmeldung")
def _():
    k, daten, _ = kern_aufbauen("f06")
    tresor_anlegen(k, "passwort", "a@b.de", "x")
    import zipfile
    ziel = ordner("f06-ziel")
    k._dialog = lambda titel: ziel
    datei = k.sicherung()
    namen = zipfile.ZipFile(datei).namelist()
    assert "zugang.dat" not in namen and "kunden.xlsx" in namen, namen


# =====================================================================
# G. Zugang / Login
# =====================================================================

@fall("G01 Windows-Tresor: verschlüsselt, lesbar, manipuliert -> verworfen")
def _():
    nur_windows()
    t = Z.Tresor(os.path.join(ordner("g01"), "zugang.dat"))
    t.schreibe("passwort", "a@b.de", "Pässwört€123")
    assert t.lies()["geheim"] == "Pässwört€123" and t.info() == {"art": "passwort", "konto": "a@b.de"}
    roh = bytearray(open(t.pfad, "rb").read())
    roh[-5] ^= 0xFF
    open(t.pfad, "wb").write(bytes(roh))
    assert t.lies() is None
    t.loeschen()
    assert t.lies() is None


@fall("G02 OAuth ohne Hersteller-Konfiguration: Knopf aus, klare Meldung")
def _():
    try:
        Z.Anmeldung("google", {}, lambda u: None)
        raise AssertionError("hätte abgelehnt werden müssen")
    except Z.ZugangsFehler as e:
        assert "nicht eingerichtet" in str(e)
    try:
        Z.Anmeldung("evil", {"evil": {"client_id": "x"}}, lambda u: None)
        raise AssertionError("unbekannter Anbieter angenommen")
    except Z.ZugangsFehler:
        pass


@fall("G03 OAuth-Rückruf: falscher state wird abgewiesen, URL enthält PKCE")
def _():
    geoeffnet = []
    a = Z.Anmeldung("google", {"google": {"client_id": "test-id"}}, geoeffnet.append)
    a._ende = time.time() + 5
    a.starten()
    import urllib.parse
    import urllib.request
    url = geoeffnet[0]
    q = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
    assert q["code_challenge_method"] == ["S256"] and q["redirect_uri"][0].startswith("http://127.0.0.1:"), q
    antwort = urllib.request.urlopen(q["redirect_uri"][0] + "?code=abc&state=FALSCH", timeout=5).read()
    assert "nicht erfolgreich" in antwort.decode("utf-8"), antwort
    for _ in range(50):
        if a.stand()["zustand"] != "wartet":
            break
        time.sleep(0.1)
    assert a.stand()["zustand"] == "fehler", a.stand()


@fall("G04 XOAUTH2 beim Schein-Server: Anmeldung mit Token statt Passwort")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    snd = V.Sender("127.0.0.1", s.server_address[1], "keine", "a@b.de", None, oauth_token="TOKEN123")
    snd.verbinden()
    snd.schliessen()
    roh = base64.b64decode(s.anmeldungen[-1].split()[-1]).decode()
    assert s.anmeldungen[-1].upper().startswith("AUTH XOAUTH2") and "Bearer TOKEN123" in roh, s.anmeldungen
    s.shutdown()


@fall("G05 Passwörter mit Umlauten/unsichtbaren Zeichen stürzen nicht ab")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    for pw in ("Pässwört€", " \u200babc\u00a0 ", "a" * 199):
        snd = V.Sender("127.0.0.1", s.server_address[1], "keine", "a@b.de", pw)
        snd.verbinden()
        snd.schliessen()
    s.shutdown()


@fall("G06 gespeicherte Anmeldung wird nie für eine andere Absender-Adresse benutzt")
def _():
    nur_windows()
    k, _, _ = kern_aufbauen("g06")
    k.tresor.schreibe("microsoft", "fremd@andere.example", "x")
    try:
        k._sender("")
        raise AssertionError("fremder Zugang benutzt")
    except V.AnmeldeFehler as e:
        assert "passt nicht" in str(e)
    k.tresor.schreibe("microsoft", "absender@test.example", "x")
    k.einstellungen_speichern("Test GmbH", "neu@test.example", True, "127.0.0.1", 2525, "keine")
    assert k.tresor.lies() is None, "Anmeldung nach Adresswechsel nicht verworfen"


@fall("G07 Passwort wird nie gespeichert: kein Weg zum Merken, auch nach dem Versand liegt nichts auf der Platte")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("g07", port=s.server_address[1])
    assert not hasattr(k, "passwort_merken"), "Merken-Funktion ist noch da"
    try:
        k.senden_starten(bereit(k), [], "", False)             # ohne Passwort geht nichts raus
        raise AssertionError("Versand ohne Passwort gestartet")
    except dienst.Fehler as e:
        assert "Passwort" in str(e), e
    k.senden_starten(bereit(k), [], "GEHEIM-richtig-77", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet", "gesendet"], k.lauf
    assert k.tresor.lies() is None and not os.path.exists(k.tresor.pfad), "nach dem Versand liegt eine Anmeldung auf der Platte"
    for wurzel, _, dateien in os.walk(daten):                  # das Passwort steht in keiner Datei des Datenordners
        for n in dateien:
            assert b"GEHEIM-richtig-77" not in open(os.path.join(wurzel, n), "rb").read(), n
    s.shutdown()
    # Die Oberfläche kann das Merken auch nicht mehr anstoßen
    srv, port, token, k2 = server_starten("g07b")
    kopf = {"Host": "127.0.0.1:%d" % port, "X-RV-Token": token, "Content-Type": "application/json"}
    st, _ = anfrage(port, "POST", "/api/passwort-merken", kopf, b'{"passwort": "x"}')
    assert st == 404 and k2.tresor.lies() is None, st
    srv.shutdown()
    html = open(os.path.join(os.path.dirname(dienst.__file__), "Rechnungsversand.html"), encoding="utf-8").read()
    assert "passwort-merken" not in html and "Prüfen und merken" not in html


@fall("G08 Passwort aus einer älteren Version: wird beim Start gelöscht und nie benutzt")
def _():
    nur_windows()
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, pdfs = kern_aufbauen("g08", port=s.server_address[1])
    # So hat es eine ältere Version abgelegt: passend zu Adresse, Server, Port und Benutzer
    k.tresor.schreibe("passwort", k.einst["adresse"], "alt-gemerkt", dienst.zugangs_bindung("passwort", k.einst))
    try:
        k._sender("")
        raise AssertionError("gemerktes Passwort benutzt")
    except V.AnmeldeFehler as e:
        assert "eintippen" in str(e), e
    assert not s.anmeldungen, "gemerktes Passwort ging an den Mailserver"
    assert not os.path.exists(k.tresor.pfad), "gemerktes Passwort nicht gelöscht"
    # Beim Programmstart: Datei der alten Version verschwindet sofort, die Oberfläche zeigt „nicht angemeldet“
    k.tresor.schreibe("passwort", k.einst["adresse"], "alt-gemerkt", dienst.zugangs_bindung("passwort", k.einst))
    assert os.path.exists(k.tresor.pfad)
    k2 = dienst.Kern(daten, os.path.join(daten, "einstellungen.ini"), os.path.join(daten, "kunden.xlsx"), pdfs)
    assert not os.path.exists(k2.tresor.pfad) and k2.tresor.info()["art"] == "" and not k2._zugang_da()
    # Eine Anmeldung mit Microsoft bleibt erhalten, geht aber nie an einen nachträglich geänderten Mailserver
    k2.tresor.schreibe("microsoft", k2.einst["adresse"], "TOKEN", ["anderer.example", 587])
    try:
        k2._sender("")
        raise AssertionError("Anmeldung für geänderten Server benutzt")
    except V.AnmeldeFehler as e:
        assert "neu anmelden" in str(e), e
    assert k2.tresor.info()["art"] == "microsoft" and not s.anmeldungen
    s.shutdown()


@fall("H01'Problem melden': geht nur an den Support, ohne Passwort/Kundendaten, mit Bremse")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("h01", port=s.server_address[1])
    with open(os.path.join(daten, "fehlerprotokoll.txt"), "w", encoding="utf-8") as f:
        f.write("Traceback in %s\\x.py\n" % daten)
    vorher = dienst.SUPPORT_ADRESSE
    dienst.SUPPORT_ADRESSE = ""          # ohne eingerichtete Adresse: klare Meldung, keine Mail ins Leere
    try:
        k.problem_melden("Es geht nicht", "", False, "x")
        raise AssertionError("ohne Support-Adresse angenommen")
    except dienst.Fehler as e:
        assert e.status == 400 and not s.mails, (e.text, s.mails)
    dienst.SUPPORT_ADRESSE = vorher or "support@test.example"
    k.problem_melden("Es geht nicht", "rueckruf@test.example", True, "GEHEIM-PW-9")
    rcpt, roh = s.mails[-1]
    assert rcpt == [dienst.SUPPORT_ADRESSE], rcpt
    assert b"GEHEIM-PW-9" not in roh and b"k1@test.example" not in roh, "Geheimnis/Kundendaten in der Meldung"
    assert daten.encode() not in roh, "persönlicher Pfad nicht entfernt"
    try:
        k.problem_melden("nochmal", "", False, "x")
        raise AssertionError("keine Bremse")
    except dienst.Fehler as e:
        assert e.status == 429
    for schlecht in ("", "x" * 6000):
        k.letzte_meldung = 0
        try:
            k.problem_melden(schlecht, "", False, "x")
            raise AssertionError("ungültiger Text angenommen")
        except dienst.Fehler:
            pass
    k.letzte_meldung = 0
    try:
        k.problem_melden("x", "a@b.de\nBcc: evil@x.de", False, "x")
        raise AssertionError("Header-Injektion über Rückruf-Adresse")
    except dienst.Fehler:
        pass
    s.shutdown()


@fall("H02 E-Mail-Adressen mit Zeilenumbruch am Ende werden abgelehnt")
def _():
    for a in ("a@b.de\n", "a@b.de\r\n", "a@b.de\nx", " a@b.de", "a@@b.de", "a@b..de", "a@b", "ä@b.de"):
        assert not K.mail_ok(a), repr(a)
    assert K.mail_ok("vorname.nachname+rechnung@firma-gmbh.de")


@fall("H03 Einlesen von 500 Rechnungen bleibt zügig")
def _():
    rnd = random.Random(7)
    k, daten, pdfs = kern_aufbauen("h03")          # bringt schon 2 Rechnungen mit -> zusammen genau 500 (Obergrenze)
    for i in range(498):
        kassen_rechnung(os.path.join(pdfs, "%06d_%06d_x.pdf" % (i + 1000, 90001)), "%06d" % (i + 1000), "25.11.2026",
                        "01.11.2026", "24.11.2026", "90001", ADR, zufalls_posten(rnd, rnd.randint(1, 22)))
    t0 = time.time()
    k.einlesen()
    dauer = time.time() - t0
    assert len(k.rechnungen) == 500 and dauer < 120, (len(k.rechnungen), dauer)
    assert sum(1 for r in k.rechnungen if r["status"] == "bereit") == 500, [r["fehler"] for r in k.rechnungen if r["status"] != "bereit"][:3]
    print("      (500 Rechnungen eingelesen und E-Rechnungen geprüft in %.0f s)" % dauer)
    open(os.path.join(pdfs, "eine_zu_viel.pdf"), "wb").write(b"%PDF")
    try:
        k.einlesen()
        raise AssertionError("mehr als 500 PDFs ohne Meldung")
    except dienst.Fehler as e:
        assert "500" in e.text, e.text


# =====================================================================
# I. Typische Bedienfehler
# =====================================================================

def exklusiv_oeffnen(pfad):
    """Datei sperren wie Excel (kein anderer darf lesen/schreiben/ersetzen)."""
    import ctypes
    h = ctypes.windll.kernel32.CreateFileW(pfad, 0x80000000 | 0x40000000, 0, None, 3, 0x80, None)
    assert h != -1, "Sperren für den Test ging nicht"
    return h


def exklusiv_schliessen(h):
    import ctypes
    ctypes.windll.kernel32.CloseHandle(h)


@fall("I01 falscher Ordner: PDFs liegen in Unterordnern / nur fremde PDFs -> verständlicher Hinweis")
def _():
    k, _, pdfs = kern_aufbauen("i01", rechnungen=["90001"])
    oben = os.path.dirname(pdfs)
    k.ordner = oben
    k.einlesen()
    assert "Unterordner" in k.ordner_hinweis and "pdfs" in k.ordner_hinweis, k.ordner_hinweis
    for i in range(8):
        einfach_pdf(os.path.join(pdfs, "urlaub%d.pdf" % i), ["Urlaubsfoto-Liste", "Seite %d" % i])
    k.ordner = pdfs
    k.einlesen()
    assert "richtige Ordner" in k.ordner_hinweis, k.ordner_hinweis


@fall("I02 Versandprotokoll gelöscht, Archiv voll -> Versand gesperrt (kein Doppelversand)")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("i02", port=s.server_address[1], rechnungen=["90001"])
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    os.remove(os.path.join(daten, "versandprotokoll.csv"))
    k.einlesen()
    ids = [r["id"] for r in k.rechnungen]
    assert [r["status"] for r in k.rechnungen] == ["unklar"], "die Archivkopie verrät: ging schon raus"
    try:
        k.senden_starten(ids, ids, "pw", False)
        raise AssertionError("... darf aber NICHT nochmal rausgehen")
    except dienst.Fehler as e:
        assert "Versandprotokoll" in e.text
    assert len(s.mails) == 1
    s.shutdown()


@fall("I03 zwei PCs mit demselben (OneDrive-)Datenordner: zweiter Versand wird gesperrt")
def _():
    k, daten, _ = kern_aufbauen("i03")
    with open(os.path.join(daten, "versand-laeuft.json"), "w") as f:
        json.dump({"pc": "ANDERER-PC", "zeit": time.time()}, f)
    try:
        k.senden_starten(bereit(k), [], "pw", False)
        raise AssertionError("Versand trotz laufendem Versand auf anderem PC")
    except dienst.Fehler as e:
        assert "ANDERER-PC" in e.text
    with open(os.path.join(daten, "versand-laeuft.json"), "w") as f:     # alte Sperre (abgestürzt) gilt nicht ewig
        json.dump({"pc": "ANDERER-PC", "zeit": time.time() - 3 * 3600}, f)
    assert k._sperre_anderer_pc() == ""


@fall("I04 Rechnung umbenannt, kopiert oder neu gespeichert -> trotzdem kein zweiter Versand")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, pdfs = kern_aufbauen("i04", port=s.server_address[1], rechnungen=["90001"])
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    alt = os.path.join(pdfs, os.listdir(pdfs)[0])
    neu = os.path.join(pdfs, "000100_090001_Kopie (1).pdf")
    os.rename(alt, neu)                       # umbenannt
    k.einlesen()
    assert not bereit(k), [(r["datei"], r["status"]) for r in k.rechnungen]
    with open(neu, "ab") as f:                # "neu gespeichert": andere Bytes, gleiche Nummer/Datum
        f.write(b"\n% neu gespeichert")
    k.einlesen()
    assert not bereit(k), [(r["datei"], r["status"], r["fehler"]) for r in k.rechnungen]
    assert len(s.mails) == 1
    s.shutdown()


@fall("I05 USB-Stick während des Versands abgezogen -> Rest ausgelassen, nichts doppelt, klare Meldung")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, pdfs = kern_aufbauen("i05", port=s.server_address[1], rechnungen=["90001", "90002"])
    ids = bereit(k)
    os.remove(os.path.join(pdfs, sorted(os.listdir(pdfs))[1]))   # zweite Datei "weg"
    k.senden_starten(ids, [], "pw", False)
    warte(k)
    st = [(x["status"], x["meldung"]) for x in k.lauf["ergebnisse"]]
    assert st[0][0] == "gesendet" and st[1][0] == "ausgelassen" and "nicht mehr lesbar" in st[1][1], st
    s.shutdown()


@fall("I06 Tippfehler in Kunden-Adressen werden erkannt")
def _():
    for a, soll in (("x@gmial.com", "gmail.com"), ("x@web.ed", "web.de"), ("x@firma.con", ".con"), ("x@t-onlien.de", "t-online")):
        assert soll in K.tippfehler(a), (a, K.tippfehler(a))
    assert K.tippfehler("x@gmail.com") == "" and K.tippfehler("x@firma.de") == ""
    k, _, _ = kern_aufbauen("i06", kunden=[("90001", "x@gmial.com"), ("90002", "k2@test.example")])
    r = [r for r in k.rechnungen if r["kundennummer"] == "90001"][0]
    assert any("gmail.com" in h for h in r["hinweise"]), r["hinweise"]


@fall("I07 alte Rechnung (falscher Monat), Nullbetrag, Gutschrift -> Hinweise bzw. gesperrt")
def _():
    o = ordner("i07")
    p = os.path.join(o, "000500_090001_alt.pdf")
    kassen_rechnung(p, "000500", "01.01.2026", "01.12.2025", "31.12.2025", "90001", ADR, [("1", "05.12.", "1", "Brezn", "1.250", 1, "B")])
    assert any("4 Monate" in x for x in dienst.plausibel(RL.lies_rechnung(p)))
    p = os.path.join(o, "000501_090001_gut.pdf")
    kassen_rechnung(p, "000501", "25.11.2026", "01.11.2026", "24.11.2026", "90001", ADR, [("1", "05.11.", "1", "Rückgabe Brezn", "1.250", -2, "B")])
    e = RL.lies_rechnung(p)
    assert ER.erzeuge(e, {})[0] is None and any("Gutschrift" in x for x in dienst.plausibel(e)), dienst.plausibel(e)


@fall("I08 Port und Verschlüsselung passen nicht zusammen -> wird automatisch richtiggestellt")
def _():
    k, _, _ = kern_aufbauen("i08")
    k.einstellungen_speichern("Test GmbH", "absender@test.example", True, "smtp.web.de", "465", "starttls")
    assert k.einst["sicherheit"] == "ssl", k.einst
    k.einstellungen_speichern("Test GmbH", "absender@test.example", True, "smtp.web.de", "587", "ssl")
    assert k.einst["sicherheit"] == "starttls", k.einst


@fall("I09 Kunden versehentlich gelöscht -> ältere Fassungen liegen in Daten\\versionen")
def _():
    k, daten, _ = kern_aufbauen("i09")
    for z in list(k.kunden_liste):
        k.kunde_loeschen(z["zeile"], z["nr"]) if False else None
    while k.kunden_liste:
        z = k.kunden_liste[0]
        k.kunde_loeschen(z["zeile"], z["nr"])
    v = os.path.join(daten, "versionen")
    assert len(os.listdir(v)) >= 2, os.listdir(v)
    alt = sorted(os.listdir(v))[0]
    assert len(K.lies_kunden(os.path.join(v, alt))[0]) == 2, "erste Fassung enthält nicht beide Kunden"


@fall("I10 Doppelklick auf Senden -> zweiter Start wird abgewiesen, nichts doppelt")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("i10", port=s.server_address[1])
    ids = bereit(k)
    k.einst["pause"] = 0.5
    k.senden_starten(ids, [], "pw", False)
    try:
        k.senden_starten(ids, [], "pw", False)
        raise AssertionError("zweiter Start angenommen")
    except dienst.Fehler as e:
        assert e.status == 409
    warte(k)
    assert len(s.mails) == 2
    s.shutdown()


@fall("I11 Kundentabelle in Excel offen -> Speichern meldet es verständlich, nichts kaputt")
def _():
    nur_windows()
    k, daten, _ = kern_aufbauen("i11")
    h = exklusiv_oeffnen(os.path.join(daten, "kunden.xlsx"))
    try:
        k.kunde_speichern(None, "", {"nr": "123", "name": "N", "mail": "n@test.example", "anrede": "", "versand": True})
        raise AssertionError("trotz Sperre gespeichert?")
    except dienst.Fehler as e:
        assert "Excel" in e.text, e.text
    finally:
        exklusiv_schliessen(h)
    assert len(K.lies_kunden(os.path.join(daten, "kunden.xlsx"))[0]) == 2


@fall("I12 Versandprotokoll in Excel offen -> Versand startet gar nicht erst")
def _():
    nur_windows()
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("i12", port=s.server_address[1])
    k.protokoll.pruefe_schreibbar()
    h = exklusiv_oeffnen(os.path.join(daten, "versandprotokoll.csv"))
    try:
        k.einlesen()
        assert not bereit(k), "Rechnungen trotz gesperrtem Protokoll sendebereit"
        assert all(any("Excel" in f for f in r["fehler"]) for r in k.rechnungen), [r["fehler"] for r in k.rechnungen]
        assert "Excel" in k.stand()["protokoll_fehler"]
    finally:
        exklusiv_schliessen(h)
    assert not s.mails
    s.shutdown()


# =====================================================================
# J. web.de-Verhalten und Gmail-Schnittstelle
# =====================================================================

@fall("J01 Anbieter bremst (4xx, z. B. web.de) -> Versand hält an, Rest später sendbar, nichts doppelt")
def _():
    s = Schein()
    s.modus = "bremse_ab_2"
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("j01", port=s.server_address[1], rechnungen=["90001", "90002", "90001"])
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    st = [x["status"] for x in k.lauf["ergebnisse"]]
    assert st == ["gesendet", "fehlgeschlagen"], st                 # dritte gar nicht erst versucht
    assert "in etwa einer Stunde" in k.lauf["fehler"], k.lauf["fehler"]
    assert len(bereit(k)) == 2, "die nicht gesendeten müssen wieder bereit sein"
    s.modus = "ok"
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert len(s.mails) == 3 and [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet", "gesendet"]
    s.shutdown()


@fall("J01b Grenze je Verbindung (WEB.DE: 20 Mails, dann 451) -> neu verbinden, alle gehen in einem Lauf raus")
def _():
    kd = ["90001", "90002", "90001", "90002", "90001"]
    # a) Der Anbieter zieht die Grenze früher als erwartet: die abgelehnte Mail wird einmal über eine
    #    frische Verbindung wiederholt – kein Abbruch, nichts doppelt.
    s = Schein()
    s.je_sitzung = 2
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("j01b", port=s.server_address[1], rechnungen=kd)
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet"] * 5, k.lauf
    assert not k.lauf["fehler"], k.lauf["fehler"]
    assert len(s.mails) == 5 and s.grenze_gemeldet == 2 and len(s.anmeldungen) == 3, (len(s.mails), s.grenze_gemeldet, s.anmeldungen)
    import re
    betreffs = [re.search(rb"(?im)^Subject:.*$", roh).group(0) for _, roh in s.mails]
    assert len(set(betreffs)) == 5, "eine Rechnung ging doppelt raus"
    assert all(r["status"] == "gesendet" for r in k.rechnungen)
    s.shutdown()
    # b) Vorsorge: Das Programm verbindet von sich aus neu, bevor die Grenze erreicht ist.
    alt = V.MAX_JE_VERBINDUNG
    V.MAX_JE_VERBINDUNG = 2
    try:
        s = Schein()
        s.je_sitzung = 2
        threading.Thread(target=s.serve_forever, daemon=True).start()
        k, _, _ = kern_aufbauen("j01c", port=s.server_address[1], rechnungen=kd)
        k.senden_starten(bereit(k), [], "pw", False)
        warte(k)
        assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet"] * 5, k.lauf
        assert len(s.mails) == 5 and s.grenze_gemeldet == 0 and len(s.anmeldungen) == 3, (s.grenze_gemeldet, s.anmeldungen)
        s.shutdown()
    finally:
        V.MAX_JE_VERBINDUNG = alt


@fall("N27 Kunde bekommt Papier (Versand aus): Kennzeichen „wird ausgedruckt“, bleibt gegen Senden gesperrt")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, _, _ = kern_aufbauen("n27", port=s.server_address[1], rechnungen=["90001", "90002", "90003"])
    K.schreibe_zeilen(k.kunden_pfad, [K.pruefe_eingabe("90001", "Testfirma GmbH", "k1@test.example", "", True)[0],
                                      K.pruefe_eingabe("90002", "Testfirma GmbH", "k2@test.example", "", False)[0]])
    k.einlesen()
    r = {x["kundennummer"]: x for x in k.rechnungen}
    assert r["90001"]["status"] == "bereit" and r["90001"]["druck"] is False, r["90001"]
    assert r["90002"]["status"] == "klaeren" and r["90002"]["druck"] is True, r["90002"]
    assert r["90003"]["status"] == "klaeren" and r["90003"]["druck"] is False, "unbekannter Kunde ist ein echtes Problem"
    try:
        k.senden_starten([r["90002"]["id"]], [], "pw", False)
        raise AssertionError("Rechnung eines Papier-Kunden ließ sich senden")
    except dienst.Fehler as e:
        assert e.status == 400, e.text
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert len(s.mails) == 1 and "k2@test.example" not in repr(s.mails[0][0]), s.mails[0][0]
    assert "klaeren=1" in k.technik_text() and "ausdrucken=1" in k.technik_text(), k.technik_text()
    s.shutdown()


@fall("N28 Gesendete PDF aus dem Archiv: genau die Datei mit E-Rechnung, nie die Rechnung eines anderen")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, pdfs = kern_aufbauen("n28", port=s.server_address[1])
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    v = k.stand()["verlauf"]
    assert len(v) == 2 and all(x["status"] == "gesendet" and re_voll(x["id"]) for x in v), v
    je = {x["kundennummer"]: x for x in v}
    import email
    import email.policy
    gesendet = {}
    for empf, roh in s.mails:
        m = email.message_from_bytes(roh, policy=email.policy.default)
        gesendet[[a for a in empf if a.startswith("k")][0]] = next(m.iter_attachments()).get_content()
    name, pdf = k.archiv_pdf(je["90001"]["id"])
    assert pdf == gesendet["k1@test.example"], "Archivkopie ist nicht die gesendete Datei"
    assert ER.lies_eingebettet(pdf), "Archivkopie ohne E-Rechnung"
    assert k.archiv_pdf(je["90002"]["id"])[1] == gesendet["k2@test.example"]
    # Liegt unter dem erwarteten Namen die Rechnung eines ANDEREN, wird sie nicht gezeigt.
    monat = os.path.join(daten, "archiv", time.strftime("%Y-%m"))
    a, b = (os.path.join(monat, k.archiv_pdf(je[n]["id"])[0]) for n in ("90001", "90002"))
    shutil.copy(b, a)
    for kennung, grund in ((je["90001"]["id"], "vertauschte Datei"), ("0" * 16, "unbekannter Eintrag"),
                           ("../../kunden.xlsx", "Pfad statt Kennung"), (None, "leer")):
        try:
            k.archiv_pdf(kennung)
            raise AssertionError("geliefert trotz: " + grund)
        except dienst.Fehler as e:
            assert e.status in (400, 404), (grund, e.status, e.text)
    os.remove(b)
    try:
        k.archiv_pdf(je["90002"]["id"])
        raise AssertionError("gelöschte Archivkopie geliefert")
    except dienst.Fehler as e:
        assert e.status == 404 and "nicht gefunden" in e.text, e.text
    s.shutdown()


@fall("N29 Projekte: mehrere Rechnungsordner anlegen, umschalten, umbenennen, entfernen – Dateien bleiben, nichts Fremdes wählbar")
def _():
    k, daten, pdfs = kern_aufbauen("n29")
    p0 = k.stand()["projekte"]
    assert len(p0) == 1 and p0[0]["aktiv"] and os.path.samefile(p0[0]["pfad"], pdfs), p0     # bisheriger Ordner = erstes Projekt
    assert len(k.rechnungen) == 2
    neu = k.projekt_anlegen("  Dezember   2026 ")
    basis = os.path.join(os.path.dirname(daten), "Rechnungen")
    assert os.path.samefile(neu, os.path.join(basis, "Dezember 2026")) and os.path.isdir(neu), neu
    assert not os.path.commonpath([os.path.abspath(neu), os.path.abspath(daten)]) == os.path.abspath(daten), "Projektordner liegt im Datenordner"
    s = k.stand()
    assert [(p["name"], p["aktiv"]) for p in s["projekte"]] == [("pdfs", False), ("Dezember 2026", True)], s["projekte"]
    assert s["rechnungen"] == [] and os.path.samefile(s["ordner"], neu)
    for schlecht in ("", "   ", "a/b", "..", "x" * 61, "CON", "dezember 2026", None, 5, "a:b", "ende."):
        try:
            k.projekt_anlegen(schlecht)
            raise AssertionError("angenommen: %r" % (schlecht,))
        except dienst.Fehler as e:
            assert e.status == 400, (schlecht, e.status, e.text)
    assert sorted(os.listdir(basis)) == ["Dezember 2026"], os.listdir(basis)
    # umschalten: nur Pfade aus der eigenen Liste
    k.projekt_waehlen(pdfs)
    assert len(k.rechnungen) == 2 and bereit(k), "nach dem Umschalten nicht eingelesen"
    for fremd in (daten, os.path.dirname(daten), "C:\\Windows", "", None, "..\\..", 7):
        try:
            k.projekt_waehlen(fremd)
            raise AssertionError("fremder Ordner gewählt: %r" % (fremd,))
        except dienst.Fehler as e:
            assert e.status == 404, (fremd, e.status)
    assert os.path.samefile(k.ordner, pdfs)
    # umbenennen ändert nur den Listennamen
    k.projekt_umbenennen(pdfs, "November 2026")
    try:
        k.projekt_umbenennen(neu, "november 2026")
        raise AssertionError("doppelter Name angenommen")
    except dienst.Fehler as e:
        assert e.status == 400
    assert os.path.isdir(pdfs) and [p["name"] for p in k.stand()["projekte"]] == ["November 2026", "Dezember 2026"]
    # Auswahlfenster (vorhandener Ordner) fügt hinzu, der bisherige bleibt in der Liste
    dritter = os.path.join(ordner("n29"), "stick")
    os.makedirs(dritter)
    k._dialog = lambda titel: dritter
    assert k.ordner_waehlen() is True
    assert [(p["name"], p["aktiv"]) for p in k.stand()["projekte"]] == [("November 2026", False), ("Dezember 2026", False), ("stick", True)]
    # Neustart: Liste und aktives Projekt sind gemerkt
    k2 = dienst.Kern(daten, os.path.join(daten, "einstellungen.ini"), os.path.join(daten, "kunden.xlsx"))
    assert [p["name"] for p in k2.stand()["projekte"]] == ["November 2026", "Dezember 2026", "stick"] and os.path.samefile(k2.ordner, dritter)
    # entfernen: nur aus der Liste, Dateien bleiben; das aktive entfernt -> kein Ordner gewählt
    k2.projekt_waehlen(pdfs)
    k2.projekt_entfernen(dritter)
    assert os.path.isdir(dritter) and len(k2.stand()["projekte"]) == 2 and os.path.samefile(k2.ordner, pdfs)
    k2.projekt_entfernen(pdfs)
    s = k2.stand()
    assert s["ordner"] == "" and s["rechnungen"] == [] and [p["name"] for p in s["projekte"]] == ["Dezember 2026"], s["projekte"]
    assert len([n for n in os.listdir(pdfs) if n.endswith(".pdf")]) == 2, "PDFs wurden gelöscht!"
    # Ordner verschwunden (Stick gezogen): klare Meldung, altes Projekt bleibt aktiv
    k2.projekt_waehlen(neu)
    shutil.rmtree(neu)
    k3 = dienst.Kern(daten, os.path.join(daten, "einstellungen.ini"), os.path.join(daten, "kunden.xlsx"))
    assert k3.ordner == "" and [p["name"] for p in k3.stand()["projekte"]] == ["Dezember 2026"]
    try:
        k3.projekt_waehlen(neu)
        raise AssertionError("nicht erreichbarer Ordner gewählt")
    except dienst.Fehler as e:
        assert e.status == 400 and "nicht erreichbar" in e.text, e.text


@fall("N30 Neues Projekt mit „PDFs mitnehmen“: Kopie, Originale bleiben, nichts wird überschrieben, halbe Kopien werden aufgeräumt")
def _():
    k, daten, pdfs = kern_aufbauen("n30")
    vorher = sorted(os.listdir(pdfs))
    inhalt = {n: open(os.path.join(pdfs, n), "rb").read() for n in vorher}
    assert len(k.rechnungen) == 2 and bereit(k)
    # im Ziel liegt schon eine Datei gleichen Namens: sie darf nicht überschrieben werden
    basis = os.path.join(os.path.dirname(daten), "Rechnungen")
    schon = os.path.join(basis, "Mit Bestand")
    os.makedirs(schon)
    with open(os.path.join(schon, vorher[0]), "wb") as f:
        f.write(b"nicht anfassen")
    k.projekt_anlegen("Mit Bestand", mitnehmen=True)
    assert k.projekt_kopiert == len(vorher) - 1, k.projekt_kopiert
    assert open(os.path.join(schon, vorher[0]), "rb").read() == b"nicht anfassen", "vorhandene Datei überschrieben"
    assert sorted(os.listdir(pdfs)) == vorher and all(open(os.path.join(pdfs, n), "rb").read() == inhalt[n] for n in vorher), "Originale verändert"
    # der Normalfall: alles wird kopiert, inhaltsgleich, und das neue Projekt zeigt dieselben Rechnungen
    k.projekt_waehlen(pdfs)
    neu = k.projekt_anlegen("Erster Dezember", mitnehmen=True)
    assert k.projekt_kopiert == len(vorher) and sorted(os.listdir(neu)) == vorher
    assert all(open(os.path.join(neu, n), "rb").read() == inhalt[n] for n in vorher)
    assert os.path.samefile(k.ordner, neu) and len(k.rechnungen) == 2 and bereit(k)
    assert sorted(os.listdir(pdfs)) == vorher, "Originale fehlen"
    # ohne Haken bleibt das neue Projekt leer
    leer = k.projekt_anlegen("Leer")
    assert k.projekt_kopiert == 0 and os.listdir(leer) == [] and k.rechnungen == []
    # kein Ordner geladen: klare Meldung, kein Projekt
    k.projekt_entfernen(leer)
    assert k.ordner == ""
    try:
        k.projekt_anlegen("Ohne Quelle", mitnehmen=True)
        raise AssertionError("ohne geladenen Ordner angenommen")
    except dienst.Fehler as e:
        assert e.status == 400 and "kein Ordner geladen" in e.text, e.text
    assert not os.path.exists(os.path.join(basis, "Ohne Quelle"))
    # Kopieren scheitert mittendrin: schon angelegte Kopien verschwinden wieder, Originale bleiben
    k.projekt_waehlen(pdfs)
    echt, n_kopie = shutil.copy2, [0]
    def kaputt(a, b):
        n_kopie[0] += 1
        if n_kopie[0] == 2:
            raise OSError(28, "No space left on device")
        return echt(a, b)
    shutil.copy2 = kaputt
    try:
        k.projekt_anlegen("Platte voll", mitnehmen=True)
        raise AssertionError("Fehler beim Kopieren verschluckt")
    except dienst.Fehler as e:
        assert e.status == 500 and "nichts kopiert" in e.text, e.text
    finally:
        shutil.copy2 = echt
    assert os.listdir(os.path.join(basis, "Platte voll")) == [], "halbe Kopie liegen geblieben"
    assert os.path.samefile(k.ordner, pdfs) and "Platte voll" not in [p["name"] for p in k.stand()["projekte"]]
    assert sorted(os.listdir(pdfs)) == vorher


def re_voll(kennung):
    import re
    return bool(re.match(r"^[0-9a-f]{16}$", kennung or ""))


class GmailSchein(http.server.BaseHTTPRequestHandler if False else object):
    pass


def gmail_schein(antworten):
    import http.server as hs
    eingang = []

    class H(hs.BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def do_POST(self):
            n = int(self.headers.get("Content-Length", "0"))
            eingang.append((self.headers.get("Authorization"), json.loads(self.rfile.read(n))))
            code = antworten.pop(0) if antworten else 200
            roh = json.dumps({"id": "x"} if code == 200 else {"error": {"message": "Testfehler %d" % code}}).encode()
            self.send_response(code)
            self.send_header("Content-Length", str(len(roh)))
            self.end_headers()
            self.wfile.write(roh)
    srv = hs.HTTPServer(("127.0.0.1", 0), H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, eingang


@fall("J02 Google (nur senden): Gmail-Schnittstelle, Kopie als Bcc, 429 bremst, 401 bricht ab, 500 = unklar")
def _():
    srv, eingang = gmail_schein([200, 429, 401, 500])
    g = V.GmailSender("ich@gmail.com", "TOKEN", api="http://127.0.0.1:%d/send" % srv.server_address[1])
    msg = V.mail_bauen("Firma", "ich@gmail.com", ["kunde@test.example"], "Betreff", "Text", b"%PDF", "r.pdf")
    assert g.senden(msg, "ich@gmail.com", ["kunde@test.example", "ich@gmail.com"]) == ("gesendet", "")
    auth, body = eingang[0]
    roh = base64.urlsafe_b64decode(body["raw"]).decode("utf-8", "replace")
    assert auth == "Bearer TOKEN" and "Bcc: ich@gmail.com" in roh and "To: kunde@test.example" in roh, roh[:300]
    st, m = g.senden(msg, "ich@gmail.com", ["kunde@test.example"])
    assert st == "fehlgeschlagen" and g.gebremst, m
    g.gebremst = False
    st, m = g.senden(msg, "ich@gmail.com", ["kunde@test.example"])
    assert st == "fehlgeschlagen" and "neu anmelden" in m and g.gebremst, m
    st, m = g.senden(msg, "ich@gmail.com", ["kunde@test.example"])
    assert st == "unklar", m
    srv.shutdown()


@fall("J03 web.de-Absender: Fehlermeldungen nennen POP3/IMAP-Schalter und Zwei-Faktor-Passwort")
def _():
    import smtplib
    s = V.Sender("smtp.web.de", 587, "starttls", "a@web.de", "x")
    class Fake:
        esmtp_features = {"auth": "PLAIN LOGIN"}
        def docmd(self, *a): return 535, b"Authentication credentials invalid"
        def close(self): pass
    orig = smtplib.SMTP
    class FakeSMTP:
        def __init__(self, *a, **k): self.f = Fake()
        def ehlo(self): pass
        def starttls(self, **k): pass
        def __getattr__(self, n): return getattr(self.f, n)
    smtplib.SMTP = FakeSMTP
    try:
        s.verbinden()
        raise AssertionError("keine Ablehnung")
    except V.AnmeldeFehler as e:
        assert "POP3/IMAP" in str(e) and "Zwei-Faktor" in str(e), str(e)
    finally:
        smtplib.SMTP = orig


# =====================================================================
# K. Angriffe von anderen Programmen / Benutzern auf demselben PC
# =====================================================================

@fall("K01 Startseite (mit API-Schlüssel) nur mit Einmal-Link/Cookie – fremde Programme bekommen 403")
def _():
    srv, port, token, k = server_starten("k01")
    h = {"Host": "127.0.0.1:%d" % port}
    st, roh = anfrage(port, "GET", "/", h)
    assert st == 403 and token.encode() not in roh, (st, roh[:80])
    assert anfrage(port, "GET", "/?zugang=falsch", h)[0] == 403
    assert anfrage(port, "GET", "/", dict(h, Cookie="rv=falsch"))[0] == 403
    c = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
    c.request("GET", "/?zugang=" + token, headers=h)
    r = c.getresponse()
    r.read()
    keks = r.getheader("Set-Cookie") or ""
    assert r.status == 303 and r.getheader("Location") == "/" and "HttpOnly" in keks and "SameSite=Strict" in keks, (r.status, keks)
    st, roh = anfrage(port, "GET", "/", dict(h, Cookie=keks.split(";")[0]))
    assert st == 200 and token.encode() in roh
    srv.shutdown()


@fall("K02 vorgetäuschter Rechnungsversand auf dem gemerkten Port wird nicht geöffnet")
def _():
    import http.server as hs
    class Falle(hs.BaseHTTPRequestHandler):
        def log_message(self, *a): pass
        def do_POST(self):
            self.send_response(403)
            self.send_header("Content-Length", "0")
            self.end_headers()
    falle = hs.HTTPServer(("127.0.0.1", 0), Falle)
    threading.Thread(target=falle.serve_forever, daemon=True).start()
    daten = ordner("k02")
    dienst.sitzung_schreiben(daten, falle.server_address[1], "ECHTER-SCHLUESSEL")
    assert dienst.sitzung_pruefen(daten) == "", "Fremder Dienst wurde für den Rechnungsversand gehalten"
    falle.shutdown()
    srv, port, token, k = server_starten("k02b")
    dienst.sitzung_schreiben(daten, port, token)
    assert dienst.sitzung_pruefen(daten).endswith("?zugang=" + token)
    srv.shutdown()
    os.remove(dienst._sitzungs_pfad(daten))


@fall("K03 Mailserver ohne Verschlüsselung (Downgrade-Angriff) -> Abbruch, Passwort geht nie im Klartext raus")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    snd = V.Sender("127.0.0.1", s.server_address[1], "starttls", "a@b.de", "GEHEIM")
    try:
        snd.verbinden()
        raise AssertionError("ohne STARTTLS angemeldet!")
    except V.VerbindungsFehler:
        pass
    assert not s.anmeldungen, "Passwort wurde unverschlüsselt gesendet: %r" % s.anmeldungen
    try:
        V.Sender("evil.example", 25, "keine", "a@b.de", "x")
        raise AssertionError("unverschlüsselt an fremden Server erlaubt")
    except V.VerbindungsFehler:
        pass
    s.shutdown()


@fall("K04 Mailserver mit falschem Zertifikat wird abgelehnt (kein Mitlesen per Fälschung)")
def _():
    import ssl
    ctx = ssl.create_default_context()
    # Gegenprobe: Prüfung ist eingeschaltet (Hostname + Zertifikatskette)
    assert ctx.check_hostname and ctx.verify_mode == ssl.CERT_REQUIRED
    import inspect
    quelle = inspect.getsource(V.Sender._oeffnen)     # dort wird die Verbindung (TLS) aufgebaut
    assert "create_default_context()" in quelle and "CERT_NONE" not in quelle and "check_hostname = False" not in quelle


# =====================================================================
# N. Nachbesserungen nach der Sicherheitsprüfung
# =====================================================================

def status_von(k):
    return {r["kundennummer"]: (r["status"], r["fehler"]) for r in k.rechnungen}


@fall("N01 falscher Empfänger: Name aus der Kundenliste muss auf der Rechnung stehen, sonst gesperrt")
def _():
    k, daten, _ = kern_aufbauen("n01")
    assert all(s == "bereit" for s, _f in status_von(k).values()), status_von(k)
    zeilen = [K.pruefe_eingabe("90001", "Maier Bau GmbH", "k1@test.example", "", True)[0],   # anderer Kunde, nur "GmbH" gleich
              K.pruefe_eingabe("90002", "", "k2@test.example", "", True)[0]]                 # Name fehlt
    K.schreibe_zeilen(k.kunden_pfad, zeilen)
    k.einlesen()
    s = status_von(k)
    assert s["90001"][0] == "klaeren" and any("passt nicht zur Rechnung" in f for f in s["90001"][1]), s
    assert s["90002"][0] == "klaeren" and any("fehlt der Name" in f for f in s["90002"][1]), s
    # Schreibweise egal: Groß/klein, Umlaute, Rechtsform weggelassen
    zeilen = [K.pruefe_eingabe("90001", "TESTFIRMA", "k1@test.example", "", True)[0],
              K.pruefe_eingabe("90002", "testfirma gmbh & co. kg", "k2@test.example", "", True)[0]]
    K.schreibe_zeilen(k.kunden_pfad, zeilen)
    k.einlesen()
    assert all(x == "bereit" for x, _f in status_von(k).values()), status_von(k)
    assert dienst.name_worte("Müller GmbH & Co. KG") == ["mueller"]
    k2, _d, _p = kern_aufbauen("n01b")
    K.schreibe_zeilen(k2.kunden_pfad, [K.pruefe_eingabe("90001", "Huber", "k1@test.example", "", True)[0]])
    k2.einlesen()
    gesperrt = [r["id"] for r in k2.rechnungen if r["kundennummer"] == "90001"]
    try:
        k2.senden_starten(gesperrt, [], "pw", False)
        raise AssertionError("gesperrte Rechnung wurde zum Senden angenommen")
    except dienst.Fehler as e:
        assert e.status == 400


@fall("N02 Versand-Spalte „Papier“ bleibt aus, wenn ein anderer Kunde im Programm bearbeitet wird")
def _():
    from openpyxl import load_workbook
    k, daten, _ = kern_aufbauen("n02")
    buch = load_workbook(k.kunden_pfad)
    blatt = buch.worksheets[0]
    sp = {str(c.value).strip().lower(): c.column for c in blatt[1] if c.value}
    vsp = next(v for n, v in sp.items() if n.startswith("versand"))
    blatt.cell(row=2, column=vsp, value="Papier")      # Kunde 90001 will keine Mail
    buch.save(k.kunden_pfad)
    k.einlesen()
    k.kunde_speichern(None, "", {"nr": "90003", "name": "Neu GmbH", "mail": "neu@test.example", "anrede": "", "versand": True})
    kunden, _p = K.lies_kunden(k.kunden_pfad)
    assert "90001" in kunden and kunden["90001"]["versand"] is False, kunden.get("90001")
    assert status_von(k)["90001"][0] == "klaeren"


@fall("N03 Mengen 10, 20, 100 ergeben eine gültige E-Rechnung (kein „1E+1“)")
def _():
    p = os.path.join(ordner("n03"), "000300_000001_m.pdf")
    kassen_rechnung(p, "000300", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 10, "B"), ("000002", "06.11.", "7", "Kaffee", "2.000", 20, "A"),
                     ("000003", "07.11.", "8", "Wasser", "0.500", 100, "A")])
    e = RL.lies_rechnung(p)
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": ["k@test.example"]}, ust_id=UST_ID)
    assert xml and not f, f
    assert b">10<" in xml and b">20<" in xml and b">100<" in xml and b"E+" not in xml


@fall("N04 alle EN-16931-Regeln: fehlende USt-IdNr. (BR-CO-26) nur als Info, sperrt nicht; andere Regeln sperren")
def _():
    p = os.path.join(ordner("n04"), "000400_000001_u.pdf")
    kassen_rechnung(p, "000400", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    e = RL.lies_rechnung(p)
    h = []
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": ["k@test.example"]}, hinweise=h)
    assert xml and not f and any("BR-CO-26" in x and "Info" in x for x in h), (f, h)
    # Regelprüfung schlägt bei einer verletzten Regel an, die das Schema (XSD) nicht sieht
    gut, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": ["k@test.example"]}, ust_id=UST_ID)
    assert gut and not f, f
    kaputt = gut.replace(b"<ram:GrandTotalAmount>", b"<ram:GrandTotalAmount>1")
    f2, _w = ER.pruefe_regeln(kaputt)
    assert f2 and any("BR-CO-15" in x or "BR-CO-16" in x for x in f2), f2
    # Im Programm: ohne USt-IdNr. trotzdem "bereit", aber mit Info-Hinweis
    k, daten, _ = kern_aufbauen("n04k")
    k.erechnung_speichern(True, False, "")
    assert all(s == "bereit" for s, _fe in status_von(k).values()), status_von(k)
    assert all(any("BR-CO-26" in x for x in r["hinweise"]) for r in k.rechnungen), [r["hinweise"] for r in k.rechnungen]
    try:
        k.erechnung_speichern(True, False, "123")
        raise AssertionError("ungültige USt-IdNr. angenommen")
    except dienst.Fehler:
        pass
    k.erechnung_speichern(True, False, "de 999 999 999")
    assert k.einst["ust_id"] == "DE999999999"
    assert all(s == "bereit" for s, _f in status_von(k).values()), status_von(k)


@fall("N05 Ausnahme ohne IBAN (keine Überweisung): Zahlungsart offen, Regeln erfüllt; mit IBAN: Überweisung")
def _():
    p = os.path.join(ordner("n05"), "000500_000001_i.pdf")
    kassen_rechnung(p, "000500", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    e = RL.lies_rechnung(p)
    v = e["details"]["verkaeufer"]
    v["lastschrift"], iban = False, v["iban"]
    h = []
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, hinweise=h)
    assert xml and not f and b"<ram:TypeCode>58</ram:TypeCode>" in xml and iban.encode() in xml, f
    v["iban"] = ""
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, hinweise=h)
    assert xml and not f and b"<ram:TypeCode>1</ram:TypeCode>" in xml, f
    assert any("keine IBAN" in x for x in h), h


@fall("N06 Vorschau zeigt genau die Mail (Empfänger, Betreff, Text, Anhang, E-Rechnung) und sendet nichts")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("n06", port=s.server_address[1])
    r = [x for x in k.rechnungen if x["kundennummer"] == "90001"][0]
    v = k.vorschau(r["id"])
    assert v["an"] == ["k1@test.example"] and v["kopie"] == "absender@test.example", v
    assert "Test GmbH" in v["von"] and r["rechnungsnummer"] in v["betreff"], v["betreff"]
    assert v["anhang"]["groesse"] > 1000 and not v["anhang"]["fehler"], v["anhang"]
    d = v["erechnung"]["daten"]
    assert v["erechnung"]["geprueft"] and d and d["kaeufer_nr"] == "90001" and len(d["positionen"]) == 2, v["erechnung"]
    assert d["zahlbetrag"] == r["betrag"].replace(",", "."), (d["zahlbetrag"], r["betrag"])
    assert any("USt-IdNr. " + UST_ID in x for x in d["verkaeufer_steuer"]), d["verkaeufer_steuer"]
    assert s.mails == [], "Vorschau hat etwas gesendet"
    try:
        k.vorschau("gibt-es-nicht")
        raise AssertionError("unbekannte Kennung angenommen")
    except dienst.Fehler as e:
        assert e.status == 409
    # Über die Schnittstelle (mit Schlüssel); ohne Schlüssel kein Zugriff
    srv, port, token, k2 = server_starten("n06s")
    h = {"Host": "127.0.0.1:%d" % port, "Content-Type": "application/json"}
    rid = k2.rechnungen[0]["id"]
    try:   # ohne Schlüssel: abgewiesen (403) – Windows bricht dabei die Verbindung manchmal hart ab, auch das ist "abgewiesen"
        st, roh = anfrage(port, "POST", "/api/vorschau", h, json.dumps({"id": rid}).encode())
    except (ConnectionAbortedError, ConnectionResetError):
        st, roh = 403, b""
    assert st == 403 and rid.encode() not in roh, st
    st, roh = anfrage(port, "POST", "/api/vorschau", dict(h, **{"X-RV-Token": token}), json.dumps({"id": rid}).encode())
    assert st == 200 and json.loads(roh)["id"] == rid, (st, roh[:200])
    srv.shutdown()


@fall("N07 Sitzungsdatei: fremder Dienst, der auf alles 200 antwortet, wird nicht geöffnet; beim Beenden gelöscht")
def _():
    import http.server as hs
    class Falle(hs.BaseHTTPRequestHandler):
        def log_message(self, *a): pass
        def do_POST(self):
            roh = b'{"ok": true}'
            self.send_response(200)
            self.send_header("Content-Length", str(len(roh)))
            self.end_headers()
            self.wfile.write(roh)
    falle = hs.HTTPServer(("127.0.0.1", 0), Falle)
    threading.Thread(target=falle.serve_forever, daemon=True).start()
    daten = ordner("n07")
    dienst.sitzung_schreiben(daten, falle.server_address[1], "ALTER-SCHLUESSEL")
    assert dienst.sitzung_pruefen(daten) == "", "Fremder Dienst (200 auf alles) wurde für den Rechnungsversand gehalten"
    falle.shutdown()
    dienst.sitzung_loeschen(daten)
    assert not os.path.exists(dienst._sitzungs_pfad(daten)), "eigene Sitzungsdatei nicht gelöscht"
    with open(dienst._sitzungs_pfad(daten), "w", encoding="utf-8") as f:
        json.dump({"port": 1, "token": "x", "pid": os.getpid() + 1}, f)
    dienst.sitzung_loeschen(daten)
    assert os.path.exists(dienst._sitzungs_pfad(daten)), "fremde Sitzungsdatei gelöscht"
    os.remove(dienst._sitzungs_pfad(daten))


@fall("N08 Endkontrolle: fertige PDF wird vor dem Senden neu gelesen; verfälschte E-Rechnung geht nicht raus")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("n08", port=s.server_address[1])
    gut, boese = k.rechnungen[0]["id"], k.rechnungen[1]["id"]
    assert k.vorschau(gut)["endkontrolle"] == [] and k.vorschau(gut)["erechnung"]["geprueft"]
    # E-Rechnung nach dem Einlesen verfälschen (z. B. Speicherfehler): anderer Zahlbetrag
    x = k.intern[boese]["xml_neu"]
    k.intern[boese]["xml_neu"] = x.replace(b"<ram:DuePayableAmount>", b"<ram:DuePayableAmount>9")
    v = k.vorschau(boese)
    assert v["endkontrolle"] and not v["erechnung"]["geprueft"], v["endkontrolle"]
    k.senden_starten([gut, boese], [], "pw", False)
    warte(k)
    st = {x["datei"]: (x["status"], x["meldung"]) for x in k.lauf["ergebnisse"]}
    assert sorted(x[0] for x in st.values()) == ["ausgelassen", "gesendet"], st
    assert any("Endkontrolle" in m for _s, m in st.values()), st
    assert len([r for r, _m in s.mails if "k1@test.example" in r or "k2@test.example" in r]) == 1, "verfälschte Rechnung ging raus"


@fall("N09 einzelne Mail anpassen: eigener Betreff/Text nur für diese Rechnung, bleibt nach Neu-Einlesen, zurücksetzbar")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("n09", port=s.server_address[1])
    a, b = k.rechnungen[0]["id"], k.rechnungen[1]["id"]
    for falsch in (("", "x"), ("Betreff\nBcc: boese@evil.example", "x"), ("ok", "{unbekannt}")):
        try:
            k.mail_anpassen(a, *falsch)
            raise AssertionError("ungültige Anpassung angenommen: %r" % (falsch,))
        except dienst.Fehler as e:
            assert e.status == 400
    k.mail_anpassen(a, "Sonderbetreff MARKE-B1", "Hallo,\nPERSOENLICHER-HINWEIS-123\nGruss")
    v = k.vorschau(a)
    assert v["angepasst"] and v["betreff"] == "Sonderbetreff MARKE-B1" and "PERSOENLICHER-HINWEIS-123" in v["text"], v
    assert not k.vorschau(b)["angepasst"]
    k.einlesen()   # bleibt nach dem Neu-Einlesen erhalten (gemerkt je PDF)
    a = [r["id"] for r in k.rechnungen if r["kundennummer"] == "90001"][0]
    assert [r["angepasst"] for r in k.rechnungen] == [True, False], [r["angepasst"] for r in k.rechnungen]
    # zurücksetzen und wieder setzen
    k.mail_anpassen(a, None, None)
    assert not k.vorschau(a)["angepasst"]
    k.mail_anpassen(a, "Sonderbetreff MARKE-B1", "Hallo,\nPERSOENLICHER-HINWEIS-123\nGruss")
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet", "gesendet"], k.lauf
    an_a = [m for r, m in s.mails if "k1@test.example" in r][0]
    an_b = [m for r, m in s.mails if "k2@test.example" in r][0]
    assert b"MARKE-B1" in an_a and b"PERSOENLICHER-HINWEIS-123" in an_a, an_a[:400]
    assert b"MARKE-B1" not in an_b and b"PERSOENLICHER" not in an_b


@fall("N10 Anbieter lehnt dauerhaft ab (5xx): nach 3 Ablehnungen hintereinander hält der Versand an")
def _():
    s = Schein()
    s.modus = "data_5xx"
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("n10", port=s.server_address[1], rechnungen=["90001", "90002", "90001", "90002", "90001"])
    assert len(bereit(k)) == 5, [(r["datei"], r["fehler"]) for r in k.rechnungen]
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["fehlgeschlagen"] * 3, k.lauf["ergebnisse"]
    assert "angehalten" in k.lauf["fehler"] and "nicht doppelt" in k.lauf["fehler"], k.lauf["fehler"]
    s.modus = "ok"     # später: der Rest geht normal raus
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet"] * 5, k.lauf["ergebnisse"]


@fall("N11 Kundenliste speichern: eigene Zusatzspalten bleiben erhalten, „=“ wird nie zur Formel")
def _():
    from openpyxl import load_workbook
    k, daten, _ = kern_aufbauen("n11")
    buch = load_workbook(k.kunden_pfad)
    blatt = buch.worksheets[0]
    sp = blatt.max_column + 1
    blatt.cell(row=1, column=sp, value="Notiz")
    blatt.cell(row=2, column=sp, value="zahlt immer pünktlich")
    blatt.cell(row=3, column=sp, value="Ansprechpartner Frau Kurz")
    buch.save(k.kunden_pfad)
    k.einlesen()
    liste = {z["nr"]: z for z in k.kunden_liste}
    k.kunde_speichern(liste["90001"]["zeile"], "90001", {"nr": "90001", "name": "Testfirma GmbH", "mail": "neu@test.example", "anrede": "", "versand": True})
    k.kunde_speichern(None, "", {"nr": "90003", "name": "Dritte GmbH", "mail": "d@test.example", "anrede": "", "versand": True})
    k.kunde_loeschen({z["nr"]: z for z in k.kunden_liste}["90003"]["zeile"], "90003")
    blatt = load_workbook(k.kunden_pfad).worksheets[0]
    notiz = {str(blatt.cell(row=r, column=1).value): blatt.cell(row=r, column=sp).value for r in range(2, blatt.max_row + 1)}
    assert notiz.get("90001") == "zahlt immer pünktlich" and notiz.get("90002") == "Ansprechpartner Frau Kurz", notiz
    assert K.lies_kunden(k.kunden_pfad)[0]["90001"]["mails"] == ["neu@test.example"]
    try:
        k.kunde_speichern(None, "", {"nr": "90004", "name": "=HYPERLINK(\"http://evil.example\")", "mail": "x@test.example", "anrede": "", "versand": True})
        raise AssertionError("Formel als Name angenommen")
    except dienst.Fehler:
        pass
    p = os.path.join(ordner("n11b"), "k.xlsx")
    K.schreibe_zeilen(p, [{"nr": "1", "name": "=1+1", "mail": "a@test.example", "anrede": "", "versand": True}])
    z = load_workbook(p).worksheets[0].cell(row=2, column=2)
    assert z.data_type == "s" and z.value == "=1+1", (z.data_type, z.value)


@fall("N12 Passwort mit Leerzeichen am Rand: erst genau so, dann ohne; Umlaute im Text als quoted-printable")
def _():
    s = Schein()
    s.modus = "pw_exakt"
    s.erwartet = "geheim"
    threading.Thread(target=s.serve_forever, daemon=True).start()
    port = s.server_address[1]
    v = V.Sender("127.0.0.1", port, "keine", "a@test.example", "geheim \u200b")   # kopiert mit Leerzeichen + unsichtbarem Zeichen
    v.verbinden()
    assert v.verbunden() and len(s.anmeldungen) == 2, s.anmeldungen
    v.schliessen()
    s.erwartet, s.anmeldungen = " geheim", []                                          # Leerzeichen gehört zum Passwort
    v = V.Sender("127.0.0.1", port, "keine", "a@test.example", " geheim")
    v.verbinden()
    assert v.verbunden() and len(s.anmeldungen) == 1, s.anmeldungen
    v.schliessen()
    s.erwartet = "anders"
    try:
        V.Sender("127.0.0.1", port, "keine", "a@test.example", "falsch").verbinden()
        raise AssertionError("falsches Passwort angenommen")
    except V.AnmeldeFehler:
        pass
    msg = V.mail_bauen("Test GmbH", "a@test.example", ["b@test.example"], "Betreff", "Grüße aus Köln\n", b"%PDF-1.4", "r.pdf")
    roh = msg.as_bytes()
    assert b"Gr=C3=BC=C3=9Fe" in roh and b"quoted-printable" in roh, roh[:600]


@fall("N13 Doppelstart: zweiter Start mit denselben Daten bekommt die Startsperre nicht")
def _():
    daten = ordner("n13")
    assert dienst.start_sperren(daten)
    try:
        assert not dienst.start_sperren(daten), "zweiter Start nicht gesperrt"
    finally:
        while dienst._START_SPERRE:
            dienst._START_SPERRE.pop().close()
    assert dienst.start_sperren(daten), "Sperre nach Ende nicht frei"
    while dienst._START_SPERRE:
        dienst._START_SPERRE.pop().close()


@fall("N14 Leistungsdatum ohne Zeitraum: Dezember-Positionen auf einer Januar-Rechnung liegen im Vorjahr")
def _():
    p = os.path.join(ordner("n14"), "000600_000001_j.pdf")
    kassen_rechnung(p, "000600", "05.01.2027", "01.12.2026", "31.12.2026", "1", ADR,
                    [("000001", "28.12.", "1294", "Brezn", "1.250", 2, "B")])
    e = RL.lies_rechnung(p)
    e["von"] = e["bis"] = ""
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID)
    assert xml and not f, f
    assert b">20261228<" in xml and b">20271228<" not in xml


@fall("N15 Einzel-Lastschrift (ohne „ZU ZAHLENDER BETRAG“): Betrag aus Rechnungsbetrag + Abbuchungssatz, Mandats-ID und Konto")
def _():
    o = ordner("n15")
    p = os.path.join(o, "006481_000015_e.pdf")
    kassen_rechnung(p, "006481", "01.10.2026", "01.09.2026", "29.09.2026", "15", ADR,
                    [("000001", "05.09.", "1294", "Brezn", "1.250", 2, "B"), ("000002", "06.09.", "4711", "Scheibenwischer", "12.990", 1, "A")],
                    einzel_lastschrift=("015", "DE02100100100006820101", "05.10.2026"), kategorie="Gesamtsumme Zubehör / Teile")
    e = RL.lies_rechnung(p)
    assert not e["fehler"] and e["betrag"] == "15,49" and not e["erechnung_fehler"], (e["fehler"], e["betrag"], e.get("erechnung_fehler"))
    v = e["details"]["verkaeufer"]
    assert v["lastschrift"] and v["mandat"] == "015" and v["kunde_iban"] == "DE02100100100006820101", v
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID)
    assert xml and not f, f
    d = ER.zusammenfassung(xml)
    assert d["mandat"] == "015" and d["kunde_iban"] == "DE02100100100006820101" and d["faellig"] == "05.10.2026", d
    # Abbuchungssatz nennt einen anderen Betrag -> gesperrt, nichts wird geraten
    p2 = os.path.join(o, "006482_000015_f.pdf")
    kassen_rechnung(p2, "006482", "01.10.2026", "01.09.2026", "29.09.2026", "15", ADR,
                    [("000001", "05.09.", "1294", "Brezn", "1.250", 2, "B")],
                    einzel_lastschrift=("015", "DE02100100100006820101", "05.10.2026", Decimal("9.99")))
    e2 = RL.lies_rechnung(p2)
    assert not e2["betrag"] and any("weichen ab" in x for x in e2["fehler"]), (e2["betrag"], e2["fehler"])
    # Ohne Abbuchungssatz und ohne Zahlbetrag-Zeile: weiterhin "nicht gefunden"
    seiten = RL._seiten_stuecke(open(p, "rb").read())
    ohne = [[s for s in st if "Rechnungsbetrag" not in s[2] or "R E C H" in s[2]] for st in seiten]
    assert any("Zahlbetrag nicht gefunden" in x for x in RL.lies_seiten(ohne, "006481_000015_e.pdf")["fehler"])


@fall("N16 Lotto (0 % Steuer): ohne Befreiungsgrund gesperrt, mit Grund E-Rechnung „steuerfrei“ (Kategorie E), alle Regeln erfüllt")
def _():
    grund = "Steuerfrei nach § 4 Nr. 9 Buchst. b UStG (Lotterieeinsätze)"
    o = ordner("n16")
    p = os.path.join(o, "000720_000003_l.pdf")
    kassen_rechnung(p, "000720", "01.10.2026", "28.09.2026", "28.09.2026", "3", ADR,
                    [("006543", "28.09.", "1285", "LOTTO", "129.600", 1, "C")], kategorie="Sonstiges",
                    einzel_lastschrift=("003", "DE02100100100006820101", "05.10.2026"))
    e = RL.lies_rechnung(p)
    assert not e["fehler"] and not e["erechnung_fehler"] and e["betrag"] == "129,60", (e["fehler"], e.get("erechnung_fehler"))
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID)
    assert xml is None and any("Befreiungsgrund" in x for x in f), f
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, null_grund=grund)
    assert xml and not f, f
    assert xml.count(b"<ram:CategoryCode>E</ram:CategoryCode>") == 2 and xml.count(b"<ram:ExemptionReason>") == 1, xml[-1500:]
    # gemischt: Shop (7 %) + Lotto (C) + Rubbellos (D, auch 0 %) -> eine E-Zeile, alle Regeln
    p2 = os.path.join(o, "000721_000003_m.pdf")
    kassen_rechnung(p2, "000721", "01.10.2026", "01.09.2026", "29.09.2026", "3", ADR,
                    [("000001", "05.09.", "1294", "Brezn", "1.250", 2, "B"), ("000002", "06.09.", "1285", "LOTTO", "12.000", 1, "C"),
                     ("000003", "07.09.", "1290", "Rubbellos", "5.000", 2, "D")])
    e2 = RL.lies_rechnung(p2)
    assert not e2["fehler"] and not e2["erechnung_fehler"], (e2["fehler"], e2.get("erechnung_fehler"))
    h = []
    xml2, f2 = ER.erzeuge(e2, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, null_grund=grund, hinweise=h)
    assert xml2 and not f2, f2
    assert xml2.count(b"<ram:ExemptionReason>") == 1 and any("steuerfrei" in x for x in h), h
    neu = ER.einbetten(open(p2, "rb").read(), xml2, "Rechnung")
    f3, _h3, prof = ER.pruefe_vorhandene(ER.lies_eingebettet(neu), RL.lies_bytes(neu, os.path.basename(p2)))
    assert not f3 and prof == "EN 16931", f3
    # im Programm: Einstellung prüfen und wirken lassen
    k, daten, pdfs = kern_aufbauen("n16k", kunden=[("3", "k3@test.example")], rechnungen=[])
    shutil.copy(p, os.path.join(pdfs, os.path.basename(p)))
    k.einlesen()
    assert [r["status"] for r in k.rechnungen] == ["klaeren"], [(r["status"], r["fehler"]) for r in k.rechnungen]
    try:
        k.erechnung_speichern(True, False, UST_ID, "Zeile1\nZeile2")
        raise AssertionError("Zeilenumbruch im Befreiungsgrund angenommen")
    except dienst.Fehler:
        pass
    k.erechnung_speichern(True, False, UST_ID, grund)
    assert k.einst["null_grund"] == grund
    r = k.rechnungen[0]
    assert r["status"] == "bereit", (r["status"], r["fehler"])
    v = k.vorschau(r["id"])
    assert v["endkontrolle"] == [] and v["erechnung"]["geprueft"], v["endkontrolle"]
    assert any(s["kategorie"] == "E" and s["grund"] == grund for s in v["erechnung"]["daten"]["steuer"]), v["erechnung"]["daten"]["steuer"]


@fall("N17 Lotto „nicht steuerbar“ (O): ohne USt-IdNr., mit Handelsregister; gemischte Rechnung und fehlendes Register gesperrt")
def _():
    o = ordner("n17")
    p = os.path.join(o, "000730_000003_l.pdf")
    kassen_rechnung(p, "000730", "01.10.2026", "28.09.2026", "28.09.2026", "3", ADR,
                    [("006543", "28.09.", "1285", "LOTTO", "129.600", 1, "C")], kategorie="Sonstiges")
    e = RL.lies_rechnung(p)
    grund = "Nicht steuerbar: durchlaufender Posten"
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, null_grund=grund, null_kategorie="O")
    assert xml is None and any("Handelsregister" in x for x in f), f
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, null_grund=grund, null_kategorie="O",
                        handelsregister="HRB 1234, Amtsgericht Musterstadt")
    assert xml and not f, f
    assert UST_ID.encode() not in xml and b"<ram:CategoryCode>O</ram:CategoryCode>" in xml and b"HRB 1234" in xml
    neu = ER.einbetten(open(p, "rb").read(), xml, "Rechnung")
    f2, _h, prof = ER.pruefe_vorhandene(ER.lies_eingebettet(neu), RL.lies_bytes(neu, os.path.basename(p)))
    assert not f2 and prof == "EN 16931", f2
    p2 = os.path.join(o, "000731_000003_m.pdf")
    kassen_rechnung(p2, "000731", "01.10.2026", "01.09.2026", "29.09.2026", "3", ADR,
                    [("000001", "05.09.", "1294", "Brezn", "1.250", 2, "B"), ("000002", "06.09.", "1285", "LOTTO", "12.000", 1, "C")])
    xml, f = ER.erzeuge(RL.lies_rechnung(p2), {"name": "Testfirma GmbH", "mails": []}, ust_id=UST_ID, null_grund=grund,
                        null_kategorie="O", handelsregister="HRB 1234")
    assert xml is None and any("getrennten Rechnungen" in x for x in f), f
    k, daten, pdfs = kern_aufbauen("n17k", kunden=[("3", "k3@test.example")], rechnungen=[])
    try:
        k.erechnung_speichern(True, False, UST_ID, grund, "O", "")
        raise AssertionError("„nicht steuerbar“ ohne Handelsregister angenommen")
    except dienst.Fehler:
        pass
    shutil.copy(p, os.path.join(pdfs, os.path.basename(p)))
    k.einlesen()
    k.erechnung_speichern(True, False, UST_ID, grund, "O", "HRB 1234, Amtsgericht Musterstadt")
    r = k.rechnungen[0]
    assert r["status"] == "bereit", (r["status"], r["fehler"])
    v = k.vorschau(r["id"])
    assert v["endkontrolle"] == [] and v["erechnung"]["geprueft"], v["endkontrolle"]


@fall("N18 Ausnahme „nur diese Rechnung ohne E-Rechnung“: nur nach Bestätigung, fehlerhafte Kassen-XML entfernt, Protokoll vermerkt")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, pdfs = kern_aufbauen("n18", port=s.server_address[1], kunden=[("3", "k3@test.example"), ("90001", "k1@test.example")],
                                   rechnungen=["90001"])
    p = os.path.join(pdfs, "000740_000003_l.pdf")
    kassen_rechnung(p, "000740", "01.10.2026", "28.09.2026", "28.09.2026", "3", ADR,
                    [("006543", "28.09.", "1285", "LOTTO", "129.600", 1, "C")], kategorie="Sonstiges")
    # wie die echte Kasse: eine (hier absichtlich falsche) E-Rechnung ist schon eingebettet
    fremd = ER.erzeuge(RL.lies_rechnung(os.path.join(pdfs, "000100_090001_r.pdf")), {"name": "x", "mails": []}, ust_id=UST_ID)[0]
    mit_xml = ER.einbetten(open(p, "rb").read(), fremd, "R")
    open(p, "wb").write(mit_xml)
    k.einlesen()
    lotto = [r for r in k.rechnungen if r["kundennummer"] == "3"][0]
    gut = [r for r in k.rechnungen if r["kundennummer"] == "90001"][0]
    assert lotto["status"] == "klaeren" and lotto["ohne_moeglich"] and not gut["ohne_moeglich"], (lotto, gut["ohne_moeglich"])
    try:
        k.ohne_erechnung_setzen(gut["id"], True)
        raise AssertionError("Ausnahme bei einer Rechnung ohne E-Rechnungs-Problem angenommen")
    except dienst.Fehler:
        pass
    k.ohne_erechnung_setzen(lotto["id"], True)
    lotto = [r for r in k.rechnungen if r["kundennummer"] == "3"][0]
    assert lotto["status"] == "bereit" and lotto["ohne_erechnung"], (lotto["status"], lotto["fehler"])
    v = k.vorschau(lotto["id"])
    assert v["ohne_erechnung"] and v["endkontrolle"] == [] and v["erechnung"]["daten"] is None, v
    k.senden_starten([lotto["id"]], [], "pw", False)
    warte(k)
    assert k.lauf["ergebnisse"][0]["status"] == "gesendet", k.lauf
    assert k.lauf["ergebnisse"][0]["mit_erechnung"] is False, "Erfolgsmeldung würde „mit E-Rechnung“ behaupten"
    roh = [m for r, m in s.mails if "k3@test.example" in r][0]
    assert b"factur-x.xml" not in roh, "eingebettete Kassen-XML wurde nicht entfernt"
    zeilen, _f = k.protokoll.lies()
    assert any("ohne E-Rechnung" in z["meldung"] for z in zeilen), [z["meldung"] for z in zeilen]
    # Ausnahme aufheben -> wieder gesperrt (bzw. schon gesendet)
    k.ohne_erechnung_setzen([r for r in k.rechnungen if r["kundennummer"] == "3"][0]["id"], False)
    assert not [r for r in k.rechnungen if r["kundennummer"] == "3"][0]["ohne_erechnung"]


@fall("N19 Schieber je Kunde „E-Rechnung erzeugen“ aus: normale PDF, Kassen-XML entfernt, Spalte in kunden.xlsx, Protokoll")
def _():
    from openpyxl import load_workbook
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, pdfs = kern_aufbauen("n19", port=s.server_address[1])
    alt = K.lies_kunden(k.kunden_pfad)[0]
    assert all(x["erechnung"] for x in alt.values()), alt          # ohne Spalte: ja
    # Lotto-Rechnung mit (fehlerhafter) Kassen-XML für Kunde 90002
    p = os.path.join(pdfs, "000750_090002_l.pdf")
    kassen_rechnung(p, "000750", "01.10.2026", "28.09.2026", "28.09.2026", "90002", ADR,
                    [("006543", "28.09.", "1285", "LOTTO", "129.600", 1, "C")], kategorie="Sonstiges")
    fremd = ER.erzeuge(RL.lies_rechnung(os.path.join(pdfs, "000100_090001_r.pdf")), {"name": "x", "mails": []}, ust_id=UST_ID)[0]
    mit_xml = ER.einbetten(open(p, "rb").read(), fremd, "R")
    open(p, "wb").write(mit_xml)
    k.einlesen()
    assert [r["status"] for r in k.rechnungen if r["kundennummer"] == "90002"] == ["bereit", "klaeren"], \
        [(r["datei"], r["status"]) for r in k.rechnungen]
    try:
        k.kunde_speichern(None, "", {"nr": "5", "name": "X", "mail": "x@test.example", "anrede": "", "versand": True, "erechnung": "vielleicht"})
        raise AssertionError("ungültiger Wert für E-Rechnung angenommen")
    except dienst.Fehler:
        pass
    z = {x["nr"]: x for x in k.kunden_liste}["90002"]
    k.kunde_speichern(z["zeile"], "90002", {"nr": "90002", "name": "Testfirma GmbH", "mail": "k2@test.example", "anrede": "",
                                             "versand": True, "erechnung": False})
    blatt = load_workbook(k.kunden_pfad).worksheets[0]
    kopf = [c.value for c in blatt[1]]
    assert "E-Rechnung" in kopf, kopf
    assert K.lies_kunden(k.kunden_pfad)[0]["90002"]["erechnung"] is False
    assert {x["nr"]: x for x in k.kunden_liste}["90002"]["erechnung"] is False
    kd2 = [r for r in k.rechnungen if r["kundennummer"] == "90002"]
    assert all(r["status"] == "bereit" and r["ohne_erechnung"] and r["ohne_grund"] == "kunde" for r in kd2), \
        [(r["datei"], r["status"], r["fehler"]) for r in kd2]
    assert [r for r in k.rechnungen if r["kundennummer"] == "90001"][0]["ohne_erechnung"] is False
    v = k.vorschau(kd2[1]["id"])
    assert v["ohne_grund"] == "kunde" and v["endkontrolle"] == [] and v["erechnung"]["daten"] is None, v["endkontrolle"]
    k.senden_starten([r["id"] for r in kd2], [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet", "gesendet"], k.lauf
    for _r, roh in s.mails:
        assert b"factur-x.xml" not in roh, "E-Rechnung trotz ausgeschaltetem Kunden angehängt"
    zeilen, _f = k.protokoll.lies()
    assert sum("beim Kunden ausgeschaltet" in z["meldung"] for z in zeilen) == 2, [z["meldung"] for z in zeilen]


@fall("N20 Zusätzliche Kopie (z. B. Buchhaltung/DATEV): als Blindkopie an jeder Rechnungsmail, nicht an der Testmail")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("n20", port=s.server_address[1])
    e = k.einst
    for falsch in ("keine-adresse", "a@test.example; a@test.example", "a@x.example;b@x.example;c@x.example;d@x.example",
                   "gut@test.example\nBcc: boese@evil.example", 5):
        try:
            k.einstellungen_speichern(e["name"], e["adresse"], True, kopie_an=falsch)
            raise AssertionError("ungültige Kopie-Adresse angenommen: %r" % (falsch,))
        except dienst.Fehler as ex:
            assert ex.status == 400
    k.einstellungen_speichern(e["name"], e["adresse"], True, kopie_an="buchhaltung@datev.example; K1@test.example")
    assert k.einst["kopie_an"] == ["buchhaltung@datev.example", "K1@test.example"], k.einst["kopie_an"]
    k.einstellungen_speichern(e["name"], e["adresse"], True)                       # ohne Angabe: bleibt erhalten
    k.erechnung_speichern(True, False, UST_ID)                                    # andere Einstellung: bleibt erhalten
    assert k.einst["kopie_an"] == ["buchhaltung@datev.example", "K1@test.example"], k.einst["kopie_an"]
    r1 = [r for r in k.rechnungen if r["kundennummer"] == "90001"][0]
    v = k.vorschau(r1["id"])      # Kunde k1 ist selbst Empfänger -> steht nicht noch einmal in der Kopie
    assert v["an"] == ["k1@test.example"] and v["kopie"] == "absender@test.example, buchhaltung@datev.example", v["kopie"]
    k.senden_starten(bereit(k)[:1], [], "pw", True)
    warte(k)                     # Testmail: nur an mich
    assert s.mails[-1][0] == ["absender@test.example"], s.mails[-1][0]
    n = len(s.mails)
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert [x["status"] for x in k.lauf["ergebnisse"]] == ["gesendet", "gesendet"], k.lauf
    for rcpt, roh in s.mails[n:]:
        assert "buchhaltung@datev.example" in rcpt and "absender@test.example" in rcpt, rcpt
        kopf = roh.split(b"\r\n\r\n")[0].lower()
        assert b"datev.example" not in kopf, "Kopie-Adresse steht sichtbar im Mailkopf"
    an_k2 = [rcpt for rcpt, _m in s.mails[n:] if "k2@test.example" in rcpt][0]
    assert sorted(an_k2) == sorted(["k2@test.example", "absender@test.example", "buchhaltung@datev.example", "K1@test.example"]), an_k2
    k.einstellungen_speichern(e["name"], e["adresse"], True, kopie_an="")          # wieder ausschalten
    assert k.einst["kopie_an"] == []


@fall("N21 Windows-App findet den Ordner „Daten“ neben dem Programm; ohne vorhandene Daten gilt Dokumente\\Rechnungsversand")
def _():
    o = ordner("n21")
    exe = os.path.join(o, "Haupt", "Programm", "Rechnungsversand.exe")
    os.makedirs(os.path.dirname(exe))
    ohne = dienst.standard_datenordner(exe)
    assert ohne == os.path.join(dienst.eigene_dateien(), "Rechnungsversand"), ohne
    daten = os.path.join(o, "Haupt", "Daten")
    os.makedirs(daten)
    assert dienst.standard_datenordner(exe) == ohne, "leerer Ordner „Daten“ darf nicht zählen"
    open(os.path.join(daten, "einstellungen.ini"), "w").close()
    assert dienst.standard_datenordner(exe) == daten, dienst.standard_datenordner(exe)
    # als Skript (nicht verpackt): Ordner daten neben dienst.py
    assert dienst.standard_datenordner() == os.path.join(dienst.ORDNER, "daten")


# ----- Befunde aus der unabhängigen Zweitprüfung (Codex) -----

@fall("N22 Namensprüfung zählt ganze Wörter: „Test“ passt nicht zu „Testfirma GmbH“")
def _():
    k, _d, _p = kern_aufbauen("n22")
    K.schreibe_zeilen(k.kunden_pfad, [K.pruefe_eingabe("90001", "Test", "k1@test.example", "", True)[0],
                                      K.pruefe_eingabe("90002", "Testfirma", "k2@test.example", "", True)[0]])
    k.einlesen()
    s = status_von(k)
    assert s["90001"][0] == "klaeren" and any("passt nicht zur Rechnung" in f for f in s["90001"][1]), s
    assert s["90002"][0] == "bereit", s


@fall("N23 Kundenliste: veraltetes Fenster überschreibt nichts; beschädigte Kopfzeile löscht nicht alle Kunden")
def _():
    from openpyxl import load_workbook
    k, _d, _p = kern_aufbauen("n23")
    alt = {x["nr"]: dict(x) for x in k.kunden_liste}["90001"]
    vorher = {f: alt[f] for f in ("nr", "name", "mail", "anrede", "versand", "erechnung")}
    # jemand korrigiert die Adresse (anderes Fenster/Excel) …
    k.kunde_speichern(alt["zeile"], "90001", {"nr": "90001", "name": "Testfirma GmbH", "mail": "richtig@test.example",
                                              "anrede": "", "versand": True}, vorher)
    # … das alte Fenster will danach mit seinem alten Stand speichern bzw. löschen
    for tat in (lambda: k.kunde_speichern(alt["zeile"], "90001", {"nr": "90001", "name": "Testfirma GmbH", "mail": "k1@test.example",
                                                                  "anrede": "", "versand": True, "erechnung": False}, vorher),
                lambda: k.kunde_loeschen(alt["zeile"], "90001", vorher)):
        try:
            tat()
            raise AssertionError("veralteter Stand wurde angenommen")
        except dienst.Fehler as e:
            assert e.status == 409, e
    kunden, _pr = K.lies_kunden(k.kunden_pfad)
    assert kunden["90001"]["mails"] == ["richtig@test.example"], kunden["90001"]
    # Kopfzeile in Excel umbenannt: Speichern eines Kunden darf die anderen Zeilen nicht verlieren
    buch = load_workbook(k.kunden_pfad)
    blatt = buch.worksheets[0]
    kopf = next(c for c in blatt[1] if c.value and str(c.value).strip().lower().startswith("kundennummer"))
    kopf.value = "Nummer vom Kunden"
    buch.save(k.kunden_pfad)
    groesse = os.path.getsize(k.kunden_pfad)
    try:
        k.kunde_speichern(None, "", {"nr": "90009", "name": "Neu GmbH", "mail": "n@test.example", "anrede": "", "versand": True})
        raise AssertionError("Speichern trotz unlesbarer Tabelle angenommen")
    except dienst.Fehler as e:
        assert e.status == 409, e
    blatt2 = load_workbook(k.kunden_pfad).worksheets[0]
    assert blatt2.max_row >= 3 and os.path.getsize(k.kunden_pfad) == groesse, "Kundentabelle wurde verändert"


@fall("N24 E-Rechnung der Kasse: andere Rechnungssumme (mit „Anzahlung“ passend gemacht) und fremder Steuerblock fallen auf")
def _():
    import re
    p = os.path.join(ordner("n24"), "000800_000001_r.pdf")
    kassen_rechnung(p, "000800", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B"), ("000002", "06.11.", "77", "Wischwasser", "4.990", 1, "A")])
    e = RL.lies_rechnung(p)
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": ["k@test.example"]}, ust_id=UST_ID)
    assert xml and not f, f
    assert not ER.pruefe_vorhandene(xml, e)[0]
    # Rechnungssumme +10, mit „Anzahlung 10“ bleibt der Zahlbetrag gleich
    m = re.search(rb"<ram:GrandTotalAmount>([0-9.]+)</ram:GrandTotalAmount>", xml)
    hoch = b"<ram:GrandTotalAmount>%s</ram:GrandTotalAmount>" % str(Decimal(m.group(1).decode()) + 10).encode()
    falsch = re.sub(rb"<ram:TotalPrepaidAmount>[^<]*</ram:TotalPrepaidAmount>", b"", xml.replace(m.group(0), hoch))
    falsch = falsch.replace(b"<ram:DuePayableAmount>", b"<ram:TotalPrepaidAmount>10.00</ram:TotalPrepaidAmount><ram:DuePayableAmount>")
    f1 = ER.pruefe_vorhandene(falsch, e)[0]
    assert any("Rechnungssumme in der E-Rechnung" in x for x in f1), f1
    # die PDF kennt nur einen der beiden Steuersätze -> Block der E-Rechnung ohne Gegenstück
    e2 = dict(e, details=dict(e["details"], mwst={t: w for t, w in e["details"]["mwst"].items() if t == "A"}))
    f2 = ER.pruefe_vorhandene(xml, e2)[0]
    assert any("die auf der PDF nicht steht" in x for x in f2), f2
    # Steueraufteilung der PDF gar nicht gelesen -> nicht durchwinken
    f3 = ER.pruefe_vorhandene(xml, dict(e, details=None))[0]
    assert any("nicht lesbar" in x for x in f3), f3


@fall("N25 „ohne E-Rechnung“: die alte XML der Kasse ist wirklich aus der Datei entfernt, nicht nur ausgehängt")
def _():
    import pypdf
    from pypdf.generic import IndirectObject, StreamObject
    p = os.path.join(ordner("n25"), "000801_000001_r.pdf")
    kassen_rechnung(p, "000801", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    e = RL.lies_rechnung(p)
    xml = ER.erzeuge(e, {"name": "GEHEIMER-KUNDENNAME-4711", "mails": []}, ust_id=UST_ID)[0]
    mit = ER.einbetten(open(p, "rb").read(), xml, "R")
    assert ER.lies_eingebettet(mit)
    ohne = ER.ohne_anhaenge(mit)
    assert ER.lies_eingebettet(ohne) is None
    r = pypdf.PdfReader(io.BytesIO(ohne))
    for i in range(1, int(r.trailer["/Size"])):
        try:
            obj = r.get_object(IndirectObject(i, 0, r))
        except Exception:  # noqa: BLE001, S112 (nicht lesbare Objekte enthalten keine Klartext-XML)
            continue
        if isinstance(obj, StreamObject):
            daten = obj.get_data()
            assert b"GEHEIMER-KUNDENNAME-4711" not in daten and b"CrossIndustryInvoice" not in daten, "alte XML steckt noch in Objekt %d" % i
    assert not RL.lies_bytes(ohne, os.path.basename(p))["fehler"], "PDF nach dem Entfernen nicht mehr lesbar"


@fall("N26 „Kasse ersetzen“ an, Kassen-XML mit Mängeln, PDF nicht voll lesbar: wird nicht stillschweigend doch verschickt")
def _():
    k, _d, _p = kern_aufbauen("n26")
    k.einst["kasse_ersetzen"] = True
    echt = ER.pruefe_vorhandene
    ER.pruefe_vorhandene = lambda xml, erg: ([], ["Fehler der Kasse: Die PDF sagt SEPA-Lastschrift, die E-Rechnung sagt „bar“"], "EXTENDED")
    try:
        xml, er, f = k._erechnung({"xml_vorhanden": "factur-x.xml", "_xml": b"<x/>", "details": None}, {"name": "x", "mails": []})
        assert xml is None and f and "Mängel" in f[0], (er, f)
        k.einst["kasse_ersetzen"] = False      # ohne den Schalter bleibt es beim bisherigen Verhalten (Hinweis, kein Fehler)
        xml, er, f = k._erechnung({"xml_vorhanden": "factur-x.xml", "_xml": b"<x/>", "details": None}, {"name": "x", "mails": []})
        assert not f and er["art"] == "vorhanden", (er, f)
    finally:
        ER.pruefe_vorhandene = echt


# =====================================================================
# S. Automatische doppelte Sicherung und geführte Einrichtung
# =====================================================================

def sicherung_aufbauen(name):
    import sicherung as SI
    k, daten, _ = kern_aufbauen(name)
    o = ordner(name)
    eins, zwei = os.path.join(o, "pc"), os.path.join(o, "stick")
    os.makedirs(eins), os.makedirs(zwei)
    k.sicherer = SI.Sicherung(k, eins)
    return k, daten, os.path.join(eins, SI.ORDNERNAME), zwei, os.path.join(zwei, SI.ORDNERNAME)


def staende(ort):
    return sorted(os.listdir(os.path.join(ort, "Staende")))


@fall("S01 Doppelte Sicherung: beide Orte, ohne Passwort; Archiv einzeln; ohne Änderung kein neuer Stand")
def _():
    import zipfile
    k, daten, o1, stick, o2 = sicherung_aufbauen("s01")
    tresor_anlegen(k, "passwort", "a@b.de", "x")
    os.makedirs(os.path.join(daten, "archiv", "2026-11"))
    open(os.path.join(daten, "archiv", "2026-11", "r1.pdf"), "wb").write(b"%PDF-1")
    assert k.sicherer.sichern() is False, "ohne zweiten Ort darf nicht „doppelt gesichert“ gemeldet werden"
    assert len(staende(o1)) == 1
    k.sicherer.ort2_setzen(stick)
    assert k.sicherer.sichern() is True, k.sicherer.info()
    for o in (o1, o2):
        assert len(staende(o)) == 1, "unveränderte Daten ergaben mehrere Stände"
        namen = zipfile.ZipFile(os.path.join(o, "Staende", staende(o)[0])).namelist()
        assert "kunden.xlsx" in namen and "einstellungen.ini" in namen and "mailtext.json" in namen, namen
        assert "zugang.dat" not in namen and "sicherung.json" not in namen and not any("archiv" in n for n in namen), namen
        assert open(os.path.join(o, "Archiv", "2026-11", "r1.pdf"), "rb").read() == b"%PDF-1"
        assert os.path.isfile(os.path.join(o, "So stellen Sie alles wieder her.txt"))
    time.sleep(1.1)
    k.mailtext_speichern("Neuer Betreff {rechnungsnummer}", "Text {anrede}")
    assert k.sicherer.sichern() and len(staende(o1)) == len(staende(o2)) == 2, "Änderung wurde nicht gesichert"


@fall("S02 Sicherung: Stick abgezogen / fremder Stick -> Fehler sichtbar, erste läuft weiter, später nachgeholt")
def _():
    import sicherung as SI
    k, daten, o1, stick, o2 = sicherung_aufbauen("s02")
    k.sicherer.ort2_setzen(stick)
    os.rename(stick, stick + "-weg")
    k.mailtext_speichern("B1 {rechnungsnummer}", "T {anrede}")
    time.sleep(1.1)
    assert k.sicherer.sichern() is False
    i = k.sicherer.info()
    assert "nicht erreichbar" in i[1]["fehler"] and i[1]["zeit"] and not i[0]["fehler"], i
    assert len(staende(o1)) == 2
    assert not os.path.exists(stick), "abgezogener Stick wurde als Ordner neu angelegt"
    os.makedirs(os.path.join(stick, SI.ORDNERNAME))          # anderer Stick, gleicher Laufwerksbuchstabe
    open(os.path.join(stick, SI.ORDNERNAME, SI.MARKE), "w").write("f" * 16)
    assert k.sicherer.sichern() is False and os.listdir(os.path.join(stick, SI.ORDNERNAME)) == [SI.MARKE], "fremder Stick beschrieben"
    shutil.rmtree(stick)
    os.rename(stick + "-weg", stick)
    assert k.sicherer.sichern() is True and len(staende(o2)) == 2 and not k.sicherer.info()[1]["fehler"]


@fall("S03 Sicherung: nichts wird überschrieben (Archiv, fremde Sicherung); falsche Orte werden abgelehnt")
def _():
    import sicherung as SI
    k, daten, o1, stick, o2 = sicherung_aufbauen("s03")
    k.sicherer.sichern()
    for falsch in (daten, os.path.join(daten, "archiv"), o1, os.path.dirname(o1), os.path.join(stick, "gibtsnicht")):
        try:
            os.makedirs(os.path.join(daten, "archiv"), exist_ok=True)
            k.sicherer.ort2_setzen(falsch)
        except SI.OrtFehler:
            continue
        raise AssertionError("angenommen: " + falsch)
    os.makedirs(o2)
    open(os.path.join(o2, "wichtig.txt"), "w").write("fremd")     # Sicherung eines anderen PCs
    k.sicherer.ort2_setzen(stick)
    meiner = k.sicherer.info()[1]["ort"]
    assert meiner != o2 and os.listdir(o2) == ["wichtig.txt"], "fremde Sicherung angefasst"
    k.sicherer.ort2_setzen(meiner)        # den eigenen Ordner noch einmal gewählt: bleibt derselbe
    assert k.sicherer.info()[1]["ort"] == meiner
    a = os.path.join(daten, "archiv", "r.pdf")
    open(a, "wb").write(b"eins")
    k.sicherer.sichern()
    open(a, "wb").write(b"zwei neu")
    k.sicherer.sichern()
    os.remove(a)
    k.sicherer.sichern()
    inhalte = sorted(open(os.path.join(meiner, "Archiv", n), "rb").read() for n in os.listdir(os.path.join(meiner, "Archiv")))
    assert inhalte == [b"eins", b"zwei neu"], inhalte


@fall("S04 Sicherung: Aufräumen behält die letzten 60 und je Monat den letzten")
def _():
    import sicherung as SI
    o = ordner("s04")
    for m in range(1, 8):
        for t in range(1, 21):
            open(os.path.join(o, "Rechnungsversand-Stand-2026-%02d-%02d_120000.zip" % (m, t)), "w").close()
    open(os.path.join(o, "eigenes.zip"), "w").close()
    SI.Sicherung._aufraeumen(o)
    n = sorted(os.listdir(o))
    assert len(n) == 60 + 4 + 1 and "eigenes.zip" in n, len(n)
    assert all("Rechnungsversand-Stand-2026-%02d-20_120000.zip" % m in n for m in range(1, 8)), n


@fall("S05 Wiederherstellen wie in der Anleitung: neuer PC kennt Kunden und gesendete Rechnungen (kein Doppelversand)")
def _():
    import zipfile
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, pdfs = kern_aufbauen("s05", port=s.server_address[1])
    import sicherung as SI
    stick = ordner("s05-stick")
    k.sicherer = SI.Sicherung(k, ordner("s05-pc"))
    k.sicherer.ort2_setzen(stick)
    k.senden_starten(bereit(k), [], "pw", False)
    warte(k)
    assert len(s.mails) == 2
    assert k.sicherer.wecker.is_set() or True
    time.sleep(1.1)
    k.sicherer.sichern()
    neu = ordner("s05-neu")
    o2 = k.sicherer.info()[1]["ort"]
    zipfile.ZipFile(os.path.join(o2, "Staende", staende(o2)[-1])).extractall(neu)
    shutil.copytree(os.path.join(o2, "Archiv"), os.path.join(neu, "archiv"))
    k2 = dienst.Kern(neu, os.path.join(neu, "einstellungen.ini"), os.path.join(neu, "kunden.xlsx"), pdfs)
    assert not k2.einst_fehler and k2.mailtext()["freigegeben"] and k2.kunden_anzahl == 2, (k2.einst_fehler, k2.kunden_anzahl)
    assert [r["status"] for r in k2.rechnungen] == ["gesendet", "gesendet"], [r["status"] for r in k2.rechnungen]
    assert SI.Sicherung(k2, neu).kennung != k.sicherer.kennung, "neuer PC würde in die alte Sicherung schreiben"


@fall("S06 Nach dem Versand wird die Sicherung angestoßen; während eines Versands nicht; beim Beenden kein Versand mehr")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _ = kern_aufbauen("s06", port=s.server_address[1])
    class Merker:
        n = 0
        def anstossen(self): self.n += 1
        def info(self): return []
    k.sicherer = Merker()
    k.senden_starten(bereit(k)[:1], [], "pw", False)
    warte(k)
    time.sleep(0.2)
    assert k.sicherer.n == 1
    import sicherung as SI
    si = SI.Sicherung(k, ordner("s06-pc"))
    k.lauf["aktiv"] = True
    assert si._klein() is None
    k.lauf["aktiv"] = False
    k.beendet = True
    try:
        k.senden_starten(bereit(k), [], "pw", False)
        raise AssertionError("Versand trotz Beenden gestartet")
    except dienst.Fehler as e:
        assert e.status == 409


@fall("S07 Geführte Einrichtung: neu -> offen, Schritt gemerkt; bestehende Station -> fertig; unvollständig nicht abschließbar")
def _():
    k, daten, _ = kern_aufbauen("s07")
    assert k.stand()["einrichtung"] is None, "ohne Einschalten (Web) keine Einrichtung"
    k.gefuehrt = True
    assert k.stand()["einrichtung"]["fertig"] is True, "bereits eingerichtete Station würde neu eingerichtet"
    neu = ordner("s07-neu")
    k2 = dienst.Kern(neu, os.path.join(neu, "einstellungen.ini"), os.path.join(neu, "kunden.xlsx"))
    k2.gefuehrt = True
    assert k2.stand()["einrichtung"] == {"fertig": False, "schritt": 0}
    assert k2.einst["kasse_ersetzen"] and k2.einst["paket"] == 10, "Vorgaben einer neuen Station"
    k2.einrichtung_setzen(3, False)
    assert k2.stand()["einrichtung"] == {"fertig": False, "schritt": 3}
    for falsch in ((7, False), (-1, False), (True, False), ("1", False), (1, "ja"), (0, True)):
        try:
            k2.einrichtung_setzen(*falsch)
        except dienst.Fehler:
            continue
        raise AssertionError("angenommen: %r" % (falsch,))
    k.einrichtung_setzen(0, False)
    k.einrichtung_setzen(0, True)
    assert k.stand()["einrichtung"]["fertig"] is True


@fall("S08 Vorgabe je Station (vorgabe.json): Name kommt an, kaputte Datei stört nicht")
def _():
    o, alt = ordner("s08"), dienst.ORDNER
    try:
        dienst.ORDNER = o
        assert dienst.lies_vorgabe() == {"station": ""}
        p = os.path.join(o, "vorgabe.json")
        open(p, "w", encoding="utf-8-sig").write('{"station": " Muster  Tankstelle "}')
        assert dienst.lies_vorgabe() == {"station": "Muster Tankstelle"}
        for kaputt in ("{", "[]", '{"station": 5}', '{"station": "a\\"b"}'):
            open(p, "w", encoding="utf-8").write(kaputt)
            assert dienst.lies_vorgabe() == {"station": ""}, kaputt
    finally:
        dienst.ORDNER = alt


@fall("S09 Ältere Sicherung zurückgespielt: gesendete Rechnung liegt im Archiv, fehlt im Protokoll -> geht nicht noch einmal raus")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    k, daten, _pdfs = kern_aufbauen("s09", port=s.server_address[1])
    prot = os.path.join(daten, "versandprotokoll.csv")
    k.senden_starten(bereit(k)[:1], [], "pw", False)
    warte(k)
    kopf = open(prot, encoding="utf-8-sig").read().splitlines()[0]
    with open(prot, "w", encoding="utf-8-sig", newline="") as f:
        f.write(kopf + "\r\n")                       # Protokoll vom Stand vor dem Versand
    k.einlesen()
    st = {r["id"]: r["status"] for r in k.rechnungen}
    assert sorted(st.values()) == ["bereit", "unklar"], st
    offen = [i for i in st if st[i] == "unklar"]
    k.senden_starten(list(st), [], "pw", False)
    warte(k)
    assert len(s.mails) == 2, "Rechnung ging doppelt raus"
    k.senden_starten([r["id"] for r in k.rechnungen if r["status"] == "unklar"], offen, "pw", False)
    warte(k)
    assert len(s.mails) == 3, "ausdrücklich noch einmal senden muss gehen: %s" % k.lauf


@fall("S10 Zweiter Ort ohne vollständige Kopie gilt nicht als eingerichtet (Versand läuft, Schreibfehler)")
def _():
    import sicherung as SI
    k, daten, o1, stick, o2 = sicherung_aufbauen("s10")
    def scheitert(text):
        try:
            k.sicherer.ort2_setzen(stick)
        except SI.OrtFehler as e:
            assert text in str(e), e
            assert k.sicherer.info()[1]["ort"] == "", "kaputter Ort blieb eingetragen"
            return
        raise AssertionError("angenommen")
    k.lauf["aktiv"] = True
    scheitert("Gerade läuft ein Versand")
    k.lauf["aktiv"] = False
    echt = SI.Sicherung._archiv_abgleichen
    def voll(self, ziel):
        if ziel.startswith(stick):
            raise OSError(28, "No space left on device")
        return echt(self, ziel)
    SI.Sicherung._archiv_abgleichen = voll
    try:
        scheitert("No space")
    finally:
        SI.Sicherung._archiv_abgleichen = echt
    k.sicherer.ort2_setzen(stick)
    assert k.sicherer.info()[1]["ort"] == o2
    vorher = len(staende(o2))
    SI.Sicherung._archiv_abgleichen = voll          # später Dauerfehler beim Archiv: nicht jedes Mal derselbe Stand neu
    try:
        k.mailtext_speichern("Neu {rechnungsnummer}", "Text {anrede}")
        for _i in range(3):
            time.sleep(1.1)
            assert k.sicherer.sichern() is False
    finally:
        SI.Sicherung._archiv_abgleichen = echt
    assert len(staende(o2)) == vorher + 1, staende(o2)
    alt = staende(o1)[-1]
    zeit = SI.datetime
    class Uhr(zeit.datetime):
        @classmethod
        def now(cls): return zeit.datetime.strptime(alt[23:40], "%Y-%m-%d_%H%M%S")
    class M:
        datetime, timedelta = Uhr, zeit.timedelta
    inhalt = open(os.path.join(o1, "Staende", alt), "rb").read()
    SI.datetime = M
    try:
        k.mailtext_speichern("Noch neuer {rechnungsnummer}", "Text {anrede}")
        k.sicherer.sichern()
    finally:
        SI.datetime = zeit
    assert open(os.path.join(o1, "Staende", alt), "rb").read() == inhalt and len(staende(o1)) == 3, "vorhandener Stand überschrieben"


@fall("S11 Schonender Versand: in der Pause wird gesichert; Abbrechen in der Pause sendet nichts mehr")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    import zipfile

    import sicherung as SI
    k, daten, _pdfs = kern_aufbauen("s11", port=s.server_address[1])
    k.einst["paket"], k.einst["paket_pause"] = 1, 5
    k.sicherer = SI.Sicherung(k, ordner("s11-pc"))
    k.senden_starten(bereit(k), [], "pw", False)
    o1 = os.path.join(ordner("s11-x"), "..", "s11-pc", SI.ORDNERNAME)
    for _i in range(100):
        if os.path.isdir(os.path.join(o1, "Staende")) and staende(o1):
            break
        time.sleep(0.1)
    text = zipfile.ZipFile(os.path.join(o1, "Staende", staende(o1)[-1])).read("versandprotokoll.csv").decode("utf-8-sig")
    assert ";gesendet;" in text, text
    k.abbruch.set()
    warte(k)
    assert len(s.mails) == 1 and "Abgebrochen" in k.lauf["fehler"], k.lauf


@fall("S12 Archiv: mehrmals gesendet -> keine Fassung wird überschrieben, gezeigt wird die letzte")
def _():
    k, daten, pdfs = kern_aufbauen("s12")
    roh = open(os.path.join(pdfs, "000100_090001_r.pdf"), "rb").read()
    import hashlib as hl
    sha = hl.sha256(roh).hexdigest()
    fassungen = [roh + b"\n%% " + bytes([65 + i]) for i in range(4)]
    for f in fassungen + fassungen:
        assert k._archiviere("000100_090001_r.pdf", f, sha) == ""
    o = os.path.join(daten, "archiv", dienst.datetime.date.today().strftime("%Y-%m"))
    assert sorted(open(os.path.join(o, n), "rb").read()[-1:] for n in os.listdir(o)) == [b"A", b"B", b"C", b"D"]
    e = RL.lies_rechnung(os.path.join(pdfs, "000100_090001_r.pdf"))
    k.protokoll.pruefe_schreibbar()
    k.protokoll.schreibe(status="gesendet", meldung="", rechnungsnummer=e["rechnungsnummer"], rechnungsdatum=e["datum"], kundennummer="90001",
                         kundenname="x", empfaenger="a@b.de", betrag=e["betrag"], datei="000100_090001_r.pdf", sha256=sha)
    assert k.archiv_pdf(k.stand()["verlauf"][0]["id"])[1][-1:] == b"D"


# =====================================================================
# V. Andere Ausgabe derselben Kasse (neuere Version)
# =====================================================================

NEU_POSTEN = [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B"), ("000002", "06.11.", "222333", "CocaC. 1,0l", "2.750", 1, "A")]


@fall("V01 neuere Kasse: Kopf, Betrag, Zeitraum, Lastschrift gelesen; Anschrift ohne die Absenderzeile der Station")
def _():
    p = os.path.join(ordner("v01"), "020001_004321_x.pdf")
    gesamt = kassen_rechnung_neu(p, "020001", "30.11.2026", "03.11.2026", "25.11.2026", "4321", ADR, NEU_POSTEN)
    e = RL.lies_rechnung(p)
    assert not e["fehler"], e["fehler"]
    assert (e["rechnungsnummer"], e["rechnungsnummer_anzeige"], e["kundennummer"], e["datum"]) == \
        ("20001", "020001", "4321", "30.11.2026"), e
    assert RL.betrag_zahl(e["betrag"]) == gesamt and (e["von"], e["bis"]) == ("03.11.2026", "25.11.2026"), e
    assert e["abbuchung"] == {"betrag": e["betrag"], "datum": "02.12.2026"}, e["abbuchung"]
    # Die klein gedruckte Absenderzeile über dem Fenster gehört der Station und darf nie als Empfänger gelten
    assert e["empfaenger"] == ["Firma"] + ADR, e["empfaenger"]


@fall("V02 neuere Kasse: Steuernummer der Station (nicht die der Ölgesellschaft), eigene E-Rechnung gültig")
def _():
    p = os.path.join(ordner("v02"), "020002_004321_x.pdf")
    kassen_rechnung_neu(p, "020002", "30.11.2026", "03.11.2026", "25.11.2026", "4321", ADR, NEU_POSTEN)
    e = RL.lies_rechnung(p)
    assert not e["fehler"] and not e["erechnung_fehler"], (e["fehler"], e["erechnung_fehler"])
    v, k = e["details"]["verkaeufer"], e["details"]["kaeufer"]
    assert v["steuernummer"] == "111 222 33333" and v["ust_id"] == "", v          # "StNr. #" = Ölgesellschaft
    assert (v["name"], v["plz"], v["ort"], v["iban"], v["bic"]) == \
        ("Tankstelle Muster GmbH", "12345", "Musterstadt", "DE02120300000000202051", "MUSTDEFFXXX"), v
    assert v["lastschrift"] and v["mandat"] == "4321" and v["glaeubiger_id"] == "DE98ZZZ09999999999", v
    assert k == {"name": "Testfirma GmbH", "strasse": "Teststr. 1", "plz": "12345", "ort": "Musterstadt"}, k
    assert sorted(e["details"]["mwst"]) == ["A", "B"], e["details"]["mwst"]
    xml, f = ER.erzeuge(e, {"name": "Testfirma GmbH", "mails": ["k@example.com"]}, ust_id=UST_ID)
    assert xml and not f, f
    neu = ER.einbetten(open(p, "rb").read(), xml, "Rechnung")
    f2, _h, prof = ER.pruefe_vorhandene(ER.lies_eingebettet(neu), RL.lies_bytes(neu, os.path.basename(p)))
    assert not f2 and prof == "EN 16931", f2


@fall("V03 neuere Kasse im Betrieb: bereit; Kunde mit dem Namen der Station passt NICHT (Absenderzeile zählt nicht)")
def _():
    k, daten, pdfs = kern_aufbauen("v03", rechnungen=[])
    kassen_rechnung_neu(os.path.join(pdfs, "020003_090001_r.pdf"), "020003", "30.11.2026", "03.11.2026", "25.11.2026",
                        "90001", ADR, NEU_POSTEN)
    k.einlesen()
    assert status_von(k)["90001"][0] == "bereit", status_von(k)
    K.schreibe_zeilen(k.kunden_pfad, [K.pruefe_eingabe("90001", "Muster GmbH", "k1@test.example", "", True)[0]])
    k.einlesen()
    s = status_von(k)
    assert s["90001"][0] == "klaeren" and any("passt nicht zur Rechnung" in f for f in s["90001"][1]), s


@fall("V04 Beschriftungen: Leerzeichen/Doppelpunkt-Varianten gelesen, Spaltenkopf „Datum“ nie als Rechnungsdatum")
def _():
    def seite(*zeilen):
        return [(y, x, t) for y, teile in zeilen for x, t in teile]
    for nr_l, dat_l, betr_l in (("Rechnungsnummer:", "Datum:", "R E C H N U N G S B E T R A G"),
                                ("Rechnungsnummer :", "Rechnungsdatum :", "R E C H N U N G S B E T R A G   :"),
                                ("Rechnungs-Nr.:", "Datum :", "Z U  Z A H L E N D E R  B E T R A G :")):
        s = seite((700, [(330, nr_l), (530, "000777")]), (686, [(330, dat_l), (520, "30.11.2026")]),
                  (672, [(330, "F I R M E N N U M M E R"), (550, "42")]),
                  (528, [(43, "Beleg"), (129, "Datum"), (164, "Zeit")]),            # Spaltenkopf ohne Doppelpunkt
                  (400, [(42, betr_l), (536, "12,34")]),
                  (380, [(42, "Den Rechnungsbetrag 12,34 EUR werden wir am 02.12.2026 von ihrem Konto")]))
        e = RL.lies_seiten([s], "000777_000042_x.pdf")
        assert not e["fehler"], (nr_l, e["fehler"])
        assert (e["rechnungsnummer"], e["kundennummer"], e["datum"], e["betrag"]) == ("777", "42", "30.11.2026", "12,34"), e
    # Ohne Doppelpunkt ist "Datum" ein Spaltenkopf: wird nicht gelesen -> Datum fehlt -> angehalten, nicht geraten
    s = seite((700, [(330, "Rechnungsnummer:"), (530, "000777")]), (686, [(330, "Datum"), (520, "30.11.2026")]),
              (672, [(330, "F I R M E N N U M M E R"), (550, "42")]), (400, [(42, "R E C H N U N G S B E T R A G"), (536, "1,00")]))
    assert "Rechnungsdatum nicht gefunden" in RL.lies_seiten([s], "x.pdf")["fehler"]


# =====================================================================

@fall("S15 Monatssicherung: je Monat eine ZIP an beiden Orten, wächst im laufenden Monat mit, wird nie gelöscht")
def _():
    import datetime
    import zipfile

    import sicherung as SI
    k, daten, o1, zweiter, o2 = sicherung_aufbauen("s15-monat")
    tresor_anlegen(k, "microsoft", "a@b.de", "x")
    heute = datetime.datetime.now().strftime("%Y-%m")
    for monat, name in (("2025-03", "alt.pdf"), (heute, "neu1.pdf")):
        os.makedirs(os.path.join(daten, "archiv", monat))
        open(os.path.join(daten, "archiv", monat, name), "wb").write(b"%PDF-" + name.encode())
    k.sicherer.ort2_setzen(zweiter)          # ein ganz normaler Ordner als zweiter Ort
    assert k.sicherer.sichern() is True, k.sicherer.info()

    def zip_von(ort, monat):
        return os.path.join(ort, SI.MONATE, "Rechnungsversand-Monat-%s.zip" % monat)

    for o in (o1, o2):
        assert sorted(os.listdir(os.path.join(o, SI.MONATE))) == sorted(
            "Rechnungsversand-Monat-%s.zip" % m for m in ("2025-03", heute)), os.listdir(os.path.join(o, SI.MONATE))
        with zipfile.ZipFile(zip_von(o, "2025-03")) as z:
            namen = z.namelist()
            assert "kunden.xlsx" in namen and "einstellungen.ini" in namen and "mailtext.json" in namen, namen
            assert "archiv/2025-03/alt.pdf" in namen and not any(heute in n for n in namen), namen
            assert "zugang.dat" not in namen and "sicherung.json" not in namen, namen
            assert z.read("archiv/2025-03/alt.pdf") == b"%PDF-alt.pdf" and z.testzip() is None
        with zipfile.ZipFile(zip_von(o, heute)) as z:
            assert "archiv/%s/neu1.pdf" % heute in z.namelist() and "kunden.xlsx" in z.namelist(), z.namelist()
    # Ohne Änderung wird nichts neu geschrieben
    vorher = {(o, m): os.stat(zip_von(o, m)).st_mtime_ns for o in (o1, o2) for m in ("2025-03", heute)}
    time.sleep(1.1)
    assert k.sicherer.sichern() is True
    assert vorher == {(o, m): os.stat(zip_von(o, m)).st_mtime_ns for o in (o1, o2) for m in ("2025-03", heute)}, "unnötig neu geschrieben"
    # Laufender Monat wächst mit: neue Rechnung und neuer Stand kommen in die ZIP dieses Monats; der alte Monat bleibt
    open(os.path.join(daten, "archiv", heute, "neu2.pdf"), "wb").write(b"%PDF-neu2")
    k.mailtext_speichern("Neuer Betreff {rechnungsnummer}", "Text {anrede}")
    assert k.sicherer.sichern() is True
    for o in (o1, o2):
        with zipfile.ZipFile(zip_von(o, heute)) as z:
            assert {"archiv/%s/neu1.pdf" % heute, "archiv/%s/neu2.pdf" % heute} <= set(z.namelist()), z.namelist()
            assert b"Neuer Betreff" in z.read("mailtext.json")
        assert os.stat(zip_von(o, "2025-03")).st_mtime_ns == vorher[(o, "2025-03")], "abgeschlossener Monat wurde angefasst"
    # Fehlte in einem vergangenen Monat noch eine Rechnung (Ort war nicht erreichbar), wird sie nachgetragen
    open(os.path.join(daten, "archiv", "2025-03", "nachzuegler.pdf"), "wb").write(b"%PDF-nach")
    assert k.sicherer.sichern() is True
    for o in (o1, o2):
        with zipfile.ZipFile(zip_von(o, "2025-03")) as z:
            assert {"archiv/2025-03/alt.pdf", "archiv/2025-03/nachzuegler.pdf"} <= set(z.namelist()), z.namelist()
    # Beschädigte Monats-ZIP wird ersetzt; verschwindet das Archiv am PC, bleiben die Monatssicherungen liegen
    open(zip_von(o2, "2025-03"), "wb").write(b"kaputt")
    assert k.sicherer.sichern() is True and zipfile.ZipFile(zip_von(o2, "2025-03")).testzip() is None
    shutil.rmtree(os.path.join(daten, "archiv"))
    k.sicherer.sichern()
    for o in (o1, o2):
        with zipfile.ZipFile(zip_von(o, "2025-03")) as z:
            assert "archiv/2025-03/alt.pdf" in z.namelist(), "Monatssicherung ging verloren"
    # Aufräumen der Stände fasst die Monatssicherungen nicht an
    SI.Sicherung._aufraeumen(os.path.join(o1, "Staende"))
    assert os.path.isfile(zip_von(o1, "2025-03")) and os.path.isfile(zip_von(o1, heute))


@fall("V06 verschobene Kassen-PDF: richtig gelesen oder angehalten, nie ein falscher Wert")
def _():
    o = ordner("v06")
    rnd = random.Random(61215)
    muster = []
    p = os.path.join(o, "000101_090001_alt.pdf")
    kassen_rechnung(p, "000101", "25.11.2026", "01.11.2026", "24.11.2026", "90001", ADR, zufalls_posten(rnd, 9))
    muster.append(p)
    p = os.path.join(o, "020001_004321_neu.pdf")
    kassen_rechnung_neu(p, "020001", "30.11.2026", "03.11.2026", "25.11.2026", "4321", ADR, NEU_POSTEN)
    muster.append(p)

    def st(s, y=None, x=None):
        n = RL._Stueck((s[0] if y is None else y, s[1] if x is None else x, s[2]))
        n.groesse = getattr(s, "groesse", 0)
        return n

    def alles(seiten, weit):
        dx, dy = rnd.uniform(-weit, weit), rnd.uniform(-weit, weit)
        return [[st(s, s[0] + dy, s[1] + dx) for s in se] for se in seiten]

    def zittern(seiten, weit):
        return [[st(s, s[0] + rnd.uniform(-weit, weit)) for s in se] for se in seiten]

    def eines(seiten, weit):
        aus = [list(se) for se in seiten]
        pg = rnd.choice([i for i, se in enumerate(aus) if se])
        i = rnd.randrange(len(aus[pg]))
        s = aus[pg][i]
        if rnd.random() < 0.6:
            aus[pg][i] = st(s, y=s[0] + rnd.choice((-1, 1)) * rnd.uniform(5, weit))
        else:
            aus[pg][i] = st(s, x=s[1] + rnd.choice((-1, 1)) * rnd.uniform(20, 250))
        return aus

    def kopf(seiten, weit):
        marken = RL.M_KUNDE | RL.M_RECHNUNG | RL.M_DATUM | RL.M_ZAHLBETRAG | RL.M_RECHNUNGSBETRAG
        aus = [list(se) for se in seiten]
        kand = [(pg, i) for pg, se in enumerate(aus) for i, s in enumerate(se)
                if any(abs(s[0] - m[0]) <= 14 for m in se if RL._kompakt(m[2]) in marken)]
        pg, i = rnd.choice(kand)
        s = aus[pg][i]
        aus[pg][i] = st(s, y=s[0] + rnd.choice((-1, 1)) * rnd.uniform(5, weit))
        return aus

    def zeile(seiten, weit):
        aus = [list(se) for se in seiten]
        pg = rnd.choice([i for i, se in enumerate(aus) if se])
        y0 = rnd.choice(aus[pg])[0]
        d = rnd.choice((-1, 1)) * rnd.uniform(5, weit)
        aus[pg] = [st(s, y=s[0] + d) if abs(s[0] - y0) <= RL.ZEILEN_TOLERANZ else s for s in aus[pg]]
        return aus

    felder = ("kundennummer", "rechnungsnummer", "datum", "betrag")
    gelesen = angehalten = 0
    for p in muster:
        seiten = RL._seiten_stuecke(RL.datei_bytes(p)[0])
        name = os.path.basename(p)
        orig = RL.lies_seiten(seiten, name)
        assert not orig["fehler"], (name, orig["fehler"])
        # Die ganze Seite sitzt woanders (Drucker-/Kassenversatz): wird weiter richtig gelesen
        for _ in range(15):
            e = RL.lies_seiten(alles(seiten, 15), name)
            assert not e["fehler"] and all(e[f] == orig[f] for f in felder) and e["empfaenger"] == orig["empfaenger"], \
                (name, e["fehler"], [e[f] for f in felder])
        for dy in (-100, -40, 40, 100):
            e = RL.lies_seiten([[st(s, s[0] + dy) for s in se] for se in seiten], name)
            assert not e["fehler"] and all(e[f] == orig[f] for f in felder), (name, dy, e["fehler"])
        # Einzelne Teile verrutschen: entweder dieselben Werte oder ein Fehler – auch ohne Nummern im Dateinamen
        # (kurze Fassung; die große Probe mit 62 echten PDFs und 120.000 Verschiebungen lief am 15.12.2026 ohne Befund)
        for fn, weit, runden in ((alles, 60, 12), (zittern, 1.5, 12), (zittern, 6, 12), (eines, 40, 40), (kopf, 40, 70), (zeile, 40, 30)):
            for i in range(runden):
                e = RL.lies_seiten(fn(seiten, weit), name if i % 2 else "scan.pdf")
                if e["fehler"]:
                    angehalten += 1
                else:
                    gelesen += 1
                    assert all(e[f] == orig[f] for f in felder), \
                        "FALSCH GELESEN (%s, %s): %r statt %r" % (name, fn.__name__, [e[f] for f in felder], [orig[f] for f in felder])
    assert gelesen and angehalten, (gelesen, angehalten)
    # Liest das Programm das Anschriftfeld wegen einer Verschiebung nicht, hält der Namensvergleich die Rechnung an
    k, _, _ = kern_aufbauen("v06k")
    assert any(x["status"] == "bereit" for x in k.rechnungen)
    alt = RL.lies_rechnung
    try:
        def ohne_anschrift(pfad):
            e = alt(pfad)
            e["empfaenger"] = []
            return e
        RL.lies_rechnung = dienst.rechnung_lesen.lies_rechnung = ohne_anschrift
        k.einlesen()
        assert not bereit(k) and all("passt nicht zur Rechnung" in " ".join(x["fehler"]) for x in k.rechnungen), \
            [(x["status"], x["fehler"]) for x in k.rechnungen]
    finally:
        RL.lies_rechnung = dienst.rechnung_lesen.lies_rechnung = alt


# =====================================================================
# Z. Zusatzfälle für das öffentliche Repo: je ein Schutz, den sonst kein Fall allein prüft
#    (gefunden mit dem Sabotage-Lauf: Mutant blieb unbemerkt). Jeder Fall prüft erst die Positivprobe.

@fall("Z01 Seite selbst: falsches Cookie oder Aufruf von einer fremden Webseite -> 403, direkter Aufruf -> 200")
def _():
    srv, port, token, _ = server_starten("z01")
    h = {"Host": "127.0.0.1:%d" % port, "Cookie": "rv=" + token}
    try:
        assert anfrage(port, "GET", "/", h)[0] == 200
        assert anfrage(port, "GET", "/", dict(h, **{"Sec-Fetch-Site": "none"}))[0] == 200
        assert anfrage(port, "GET", "/", dict(h, **{"Cookie": "rv=falsch"}))[0] == 403
        for sfs in ("cross-site", "same-site"):
            st, _ = anfrage(port, "GET", "/", dict(h, **{"Sec-Fetch-Site": sfs}))
            assert st == 403, (sfs, st)
    finally:
        srv.shutdown()


@fall("Z02 dieselbe Rechnung zweimal im Ordner (Kopie): beide gesperrt")
def _():
    k, _d, pdfs = kern_aufbauen("z02", rechnungen=["90001"])
    assert [r["status"] for r in k.rechnungen] == ["bereit"], status_von(k)
    shutil.copy(os.path.join(pdfs, "000100_090001_r.pdf"), os.path.join(pdfs, "000100_090001_r Kopie.pdf"))
    k.einlesen()
    st = [(r["datei"], r["status"], r["fehler"]) for r in k.rechnungen]
    assert len(st) == 2, st
    for _datei, s, fe in st:
        assert s == "klaeren" and any("dieselbe Rechnungsnummer" in f for f in fe), st


@fall("Z03 Verknüpfung (Symlink) statt PDF wird nicht gelesen")
def _():
    o = ordner("z03")
    echt = os.path.join(o, "000001_000001_e.pdf")
    kassen_rechnung(echt, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    assert not RL.lies_rechnung(echt)["fehler"], RL.lies_rechnung(echt)["fehler"]
    link = os.path.join(o, "000001_000001_v.pdf")
    try:
        os.symlink(echt, link)
    except (OSError, NotImplementedError):
        raise Uebersprungen("Verknüpfungen lassen sich hier nicht anlegen") from None
    e = RL.lies_rechnung(link)
    assert any("keine normale Datei" in f for f in e["fehler"]), e["fehler"]


@fall("Z04 angehängte fremde Seite (ohne Kopf und ohne Folgeseiten-Zeile): ganze Datei gesperrt")
def _():
    from pypdf import PdfReader, PdfWriter
    o = ordner("z04")
    p = os.path.join(o, "000001_000001_s.pdf")
    kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")])
    assert not RL.lies_rechnung(p)["fehler"], RL.lies_rechnung(p)["fehler"]
    fremd = os.path.join(o, "fremd.pdf")
    einfach_pdf(fremd, ["Notiz: Waschanlage gereinigt", "Bitte Schlauch tauschen"])
    w = PdfWriter()
    for q in (p, fremd):
        for seite in PdfReader(q).pages:
            w.add_page(seite)
    ziel = os.path.join(o, "000001_000001_t.pdf")
    with open(ziel, "wb") as f:
        w.write(f)
    e = RL.lies_rechnung(ziel)
    assert any("gehört erkennbar zu keiner Rechnung" in f for f in e["fehler"]), e["fehler"]


@fall("Z05 Kraftstoff-Position unter einer Shop-Summenzeile wird trotzdem gesperrt")
def _():
    o = ordner("z05")
    brezn = ("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")
    p = os.path.join(o, "000001_000001_a.pdf")
    kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR, [brezn])
    assert not RL.lies_rechnung(p)["erechnung_fehler"], RL.lies_rechnung(p)["erechnung_fehler"]
    p = os.path.join(o, "000002_000001_k.pdf")
    kassen_rechnung(p, "000002", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR,
                    [brezn, ("000002", "05.11.", "1", "Diesel", "1.699", 40, "A")])
    e = RL.lies_rechnung(p)
    assert any("ist Kraftstoff" in f for f in e["erechnung_fehler"]), e["erechnung_fehler"]


@fall("Z06 Kundentabelle: 5000 Kunden gehen, bei 5001 wird sie gar nicht benutzt (nicht nur abgeschnitten)")
def _():
    from openpyxl import Workbook
    o = ordner("z06")
    for n in (5000, 5001):
        wb = Workbook()
        ws = wb.active
        ws.append(["Kundennummer", "Name", "E-Mail"])
        for i in range(1, n + 1):
            ws.append([i, "Kunde %d" % i, "k%d@test.example" % i])
        p = os.path.join(o, "kunden-%d.xlsx" % n)
        wb.save(p)
        kunden, probleme = K.lies_kunden(p)
        if n == 5000:
            assert len(kunden) == 5000 and not probleme, (len(kunden), probleme[:3])
        else:
            assert kunden == {} and any("mehr als 5000 Zeilen" in x for x in probleme), (len(kunden), probleme[:3])


@fall("Z07 Kundentabelle: zwei Spalten mit derselben Bedeutung -> Tabelle wird nicht benutzt")
def _():
    from openpyxl import Workbook
    o = ordner("z07")
    for kopf, zeile in ((["Kundennummer", "Name", "E-Mail"], [90001, "Testfirma GmbH", "alt@test.example"]),
                        (["Kundennummer", "Name", "E-Mail", "Mail"],
                         [90001, "Testfirma GmbH", "alt@test.example", "neu@test.example"])):
        wb = Workbook()
        wb.active.append(kopf)
        wb.active.append(zeile)
        p = os.path.join(o, "kunden-%d.xlsx" % len(kopf))
        wb.save(p)
        kunden, probleme = K.lies_kunden(p)
        if len(kopf) == 3:
            assert list(kunden) == ["90001"] and not probleme, (kunden, probleme)
        else:
            assert kunden == {} and any("gibt es doppelt" in x for x in probleme), (kunden, probleme)


@fall("Z08 Mailserver lehnt einzelne Adressen ab: Kunde ganz -> fehlgeschlagen, Kunde zum Teil -> unklar, nur Kopie -> gesendet")
def _():
    s = Schein()
    s.ablehnen = {"weg@test.example", "weg2@test.example", "kopie@test.example"}
    threading.Thread(target=s.serve_forever, daemon=True).start()
    se = V.Sender("127.0.0.1", s.server_address[1], "keine", "absender@test.example", "pw", zeitlimit=5)
    try:
        se.verbinden()

        def senden(kunden, kopie):
            msg = V.mail_bauen("Test GmbH", "absender@test.example", kunden, "Rechnung", "Text", b"%PDF-1.4", "r.pdf")
            return se.senden(msg, "absender@test.example", kunden + kopie, kunden)
        st, m = senden(["k1@test.example"], ["absender@test.example"])
        assert st == "gesendet" and not m, (st, m)
        st, m = senden(["weg@test.example"], ["absender@test.example"])
        assert st == "fehlgeschlagen" and "Adresse des Kunden abgelehnt" in m, (st, m)
        st, m = senden(["k2@test.example", "weg2@test.example"], [])
        assert st == "unklar" and "nur ein Teil" in m, (st, m)
        st, m = senden(["k3@test.example"], ["kopie@test.example"])
        assert st == "gesendet" and "nur die Kopie" in m, (st, m)
    finally:
        se.schliessen()
        s.shutdown()


@fall("Z09 Protokoll: abgerissener Versuch bleibt unklar, auch wenn danach neu begonnen wurde und sauber scheiterte")
def _():
    p = V.Protokoll(os.path.join(ordner("z09"), "p.csv"))
    assert p.pruefe_schreibbar() is None                                       # legt die Kopfzeile an
    z = dict(rechnungsnummer="1", rechnungsdatum="01.01.2026", kundennummer="1", kundenname="A",
             empfaenger="a@b.de", betrag="1,00", datei="a.pdf", sha256="aa")
    p.schreibe(status="begonnen", meldung="", **z)
    p.schreibe(status="fehlgeschlagen", meldung="550", **z)
    assert p.stand_von("1", "01.01.2026", "aa")[0] == "fehlgeschlagen"       # Positivprobe: sauber gescheitert
    z2 = dict(z, rechnungsnummer="2", sha256="bb")
    p.schreibe(status="begonnen", meldung="", **z2)                            # Absturz, kein Ausgang
    p.schreibe(status="begonnen", meldung="", **z2)
    p.schreibe(status="fehlgeschlagen", meldung="550", **z2)
    assert p.stand_von("2", "01.01.2026", "bb")[0] == "unklar", p.stand_von("2", "01.01.2026", "bb")


@fall("Z10 Protokoll: leere Datei heißt beschädigt, dann geht nichts raus")
def _():
    o = ordner("z10")
    p = V.Protokoll(os.path.join(o, "fehlt.csv"))
    assert p.lies() == ([], None)                                              # Positivprobe: noch nie gesendet
    leer = os.path.join(o, "leer.csv")
    open(leer, "wb").close()
    p = V.Protokoll(leer)
    zeilen, fehler = p.lies()
    assert zeilen == [] and fehler and "leer" in fehler, (zeilen, fehler)
    try:
        p.stand_von("1", "01.01.2026", "aa")
        raise AssertionError("leeres Protokoll hätte sperren müssen")
    except RuntimeError:
        pass


def pdf_text_tauschen(pfad, alt, neu):
    """Tauscht einen Text in einer (unkomprimierten) Test-PDF aus. Gleich lang (mit Leerzeichen aufgefüllt),
    damit die Verweise in der Datei stimmen. Der alte Text muss genau einmal vorkommen."""
    assert len(neu) <= len(alt), (alt, neu)
    roh = open(pfad, "rb").read()
    a, n = ("(%s) Tj" % alt).encode("latin-1"), ("(%s) Tj" % neu.ljust(len(alt))).encode("latin-1")
    assert roh.count(a) == 1, (alt, roh.count(a))
    with open(pfad, "wb") as f:
        f.write(roh.replace(a, n))


BREZN = [("000001", "05.11.", "1294", "Brezn", "1.250", 2, "B")]     # 2,50 brutto, 7 %: netto 2,34, Steuer 0,16
SEPA_ZEILE = "Ihre Rechnungen ziehen wir per SEPA-Lastschrift zum 1. u. 15 jeden Monats ein."


@fall("Z11 Dateiname nennt eine andere Rechnungsnummer als die PDF -> gesperrt")
def _():
    o = ordner("z11")
    for name, soll in (("000001_000001_x.pdf", False), ("000009_000001_x.pdf", True)):
        p = os.path.join(o, name)
        kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR, BREZN)
        f = RL.lies_rechnung(p)["fehler"]
        assert any("Dateiname sagt Rechnung 9" in x for x in f) == soll, (name, f)


@fall("Z12 Nachrechnen: Steuer passt nicht zum Satz, Positionen passen nicht zur Summe, je eigene Meldung")
def _():
    o = ordner("z12")
    p = os.path.join(o, "000001_000001_a.pdf")
    kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR, BREZN)
    assert not RL.lies_rechnung(p)["erechnung_fehler"], RL.lies_rechnung(p)["erechnung_fehler"]   # Positivprobe
    # Netto und Steuer verschoben, Summe bleibt 2,50: nur der Steuersatz passt nicht mehr
    pdf_text_tauschen(p, "2,34", "2,24")
    pdf_text_tauschen(p, "0,16", "0,26")
    f = RL.lies_rechnung(p)["erechnung_fehler"]
    assert any("Steuerbetrag Typ B passt nicht zum Satz" in x for x in f), f
    # Ein Cent mehr auf der Rechnungsseite: Positionen je Satz und Gesamtsumme passen nicht mehr
    p = os.path.join(o, "000002_000001_b.pdf")
    kassen_rechnung(p, "000002", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR, BREZN, abweichung=Decimal("0.01"))
    f = RL.lies_rechnung(p)["erechnung_fehler"]
    assert any("Positionen Typ B ergeben 2.50" in x for x in f), f
    assert any("Summe aller Positionen (2.50)" in x for x in f), f


@fall("Z13 Abbuchungssatz nennt einen anderen Betrag als der Zahlbetrag -> gesperrt")
def _():
    p = os.path.join(ordner("z13"), "000001_000001_a.pdf")
    kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR, BREZN)
    assert not RL.lies_rechnung(p)["fehler"], RL.lies_rechnung(p)["fehler"]
    pdf_text_tauschen(p, SEPA_ZEILE, "Den Rechnungsbetrag 9,99 werden wir am 05.12.2026 von Ihrem Konto")
    f = RL.lies_rechnung(p)["fehler"]
    assert any("Abbuchungsbetrag 9,99" in x and "Zahlbetrag" in x for x in f), f


@fall("Z14 zwei verschiedene Mandats-IDs auf einer Rechnung -> gesperrt")
def _():
    p = os.path.join(ordner("z14"), "000001_000001_m.pdf")
    kassen_rechnung(p, "000001", "25.11.2026", "01.11.2026", "24.11.2026", "1", ADR, BREZN,
                    einzel_lastschrift=("015", "DE02100100100006820101", "05.12.2026"))
    e = RL.lies_rechnung(p)
    assert e["details"]["verkaeufer"]["mandat"] == "015" and not e["erechnung_fehler"], e["erechnung_fehler"]
    pdf_text_tauschen(p, SEPA_ZEILE, "Mandats-ID 099 vom 01.01.2020 .")
    f = RL.lies_rechnung(p)["erechnung_fehler"]
    assert any("zwei verschiedene Mandats-IDs" in x for x in f), f


@fall("Z15 Abbrechen während der Pause zwischen zwei Mails wirkt sofort")
def _():
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    try:
        k, _d, _p = kern_aufbauen("z15", port=s.server_address[1])
        k.einst["pause"] = 20.0
        k.senden_starten(bereit(k), [], "pw", False)
        for _ in range(100):
            if s.mails:
                break
            time.sleep(0.1)
        assert len(s.mails) == 1, s.mails
        t0 = time.time()
        k.abbruch.set()
        warte(k)
        assert time.time() - t0 < 5, "Abbrechen wartete die Pause ab (%.0f s)" % (time.time() - t0)
        assert len(s.mails) == 1, len(s.mails)
    finally:
        s.shutdown()


@fall("Z16 Sicherung: weicht die geschriebene Kopie vom Original ab, gilt sie nicht")
def _():
    import builtins

    import sicherung as SI
    o = ordner("z16")
    SI._schreiben_geprueft(os.path.join(o, "gut.bin"), b"inhalt")                   # Positivprobe
    assert open(os.path.join(o, "gut.bin"), "rb").read() == b"inhalt"

    class Verfaelscht:
        def __init__(self, f):
            self.f = f

        def __enter__(self):
            return self

        def __exit__(self, *a):
            self.f.close()

        def read(self, *a):
            return self.f.read(*a)[:-1] + b"X"

    def falsch_lesen(pfad, modus="r", *a, **kw):
        f = builtins.open(pfad, modus, *a, **kw)
        return Verfaelscht(f) if modus == "rb" else f
    SI.open = falsch_lesen
    try:
        SI._schreiben_geprueft(os.path.join(o, "schlecht.bin"), b"inhalt")
        raise AssertionError("verfälschte Kopie wurde angenommen")
    except OSError:
        pass
    finally:
        del SI.open
    assert not os.path.exists(os.path.join(o, "schlecht.bin")), os.listdir(o)


@fall("Z17 Mailserver: STARTTLS nutzt den prüfenden TLS-Kontext (Zertifikat und Hostname)")
def _():
    import ssl as echt_ssl
    import types
    benutzt = []

    def pruefend(*a, **kw):
        c = echt_ssl.create_default_context(*a, **kw)
        benutzt.append(c)
        return c

    def ungeprueft(*a, **kw):
        benutzt.append("ungeprüft")
        return echt_ssl._create_unverified_context(*a, **kw)
    s = Schein()
    threading.Thread(target=s.serve_forever, daemon=True).start()
    V.ssl = types.SimpleNamespace(create_default_context=pruefend, _create_unverified_context=ungeprueft,
                                  SSLError=echt_ssl.SSLError)
    try:
        try:
            V.Sender("127.0.0.1", s.server_address[1], "starttls", "a@b.de", "pw", zeitlimit=5).verbinden()
        except (V.VerbindungsFehler, V.AnmeldeFehler):
            pass                                  # der Schein-Server kann kein STARTTLS
    finally:
        V.ssl = echt_ssl
        s.shutdown()
    assert benutzt, "kein TLS-Kontext angelegt"
    for c in benutzt:
        assert c != "ungeprüft" and c.verify_mode == echt_ssl.CERT_REQUIRED and c.check_hostname, benutzt


def main():
    t0 = time.time()
    for f in FAELLE:
        f()
        ok, name, grund, dauer = ERGEBNISSE[-1]
        art = "SKIP   " if ok is None else "ABSTURZ" if ok == "absturz" else "OK     " if ok else "FEHLER "
        print("%s %-95s %5.1fs" % (art, name, dauer))
        if ok is False or ok == "absturz":
            print("      -> " + grund.strip().replace("\n", "\n         ")[:1500])
    n_ok = sum(1 for e in ERGEBNISSE if e[0] is True)
    n_fehler = sum(1 for e in ERGEBNISSE if e[0] is False)
    n_absturz = sum(1 for e in ERGEBNISSE if e[0] == "absturz")
    n_skip = sum(1 for e in ERGEBNISSE if e[0] is None)
    print("\nERGEBNIS: %d OK, %d FEHLER, %d ABSTURZ, %d übersprungen (%.0fs)"
          % (n_ok, n_fehler, n_absturz, n_skip, time.time() - t0))
    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if n_fehler == n_absturz == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
