"""Rechnungsversand, lokaler Dienst.

Start: "python3 dienst.py" (mit erfundenen Daten: "python3 demo.py").
Der Dienst
- lauscht nur auf 127.0.0.1:47821 und liefert genau eine Seite aus (Rechnungsversand.html),
- liest die PDFs eines gewählten Ordners (nicht die Unterordner) und ordnet sie über die
  Kundennummer der Kundentabelle kunden.xlsx zu,
- verschickt auf Klick je Rechnung eine Mail mit der Original-PDF im Anhang,
- führt daten/versandprotokoll.csv und legt gesendete PDFs nach daten/archiv/JJJJ-MM/.

Was der Browser schicken darf: nur Kennungen eingelesener Rechnungen, den Mailtext und das
Passwort für den einen Sendelauf. Pfade, Empfänger und Anhänge bestimmt allein der Dienst:
Ordner kommen aus dem Auswahlfenster des Diensts, Empfänger aus kunden.xlsx, und jede Datei
wird unmittelbar vor dem Senden neu gelesen und mit dem eingelesenen Stand verglichen.

Das Mail-Passwort wird nie gespeichert und nie ausgegeben. Es lebt nur im Speicher, solange
ein Sendelauf läuft.

Gesendet wird nur, wenn der Mailtext im Programm einmal ausdrücklich gespeichert wurde.
Absicherung gegen fremde Webseiten im selben Browser: exakter Host-Kopf, Origin,
Sec-Fetch-Site und ein Zufalls-Token je Start, das nur in der ausgelieferten Seite steht.
Nach dem Start schreibt der Dienst nichts mehr ins Fenster (Windows hält Programme an,
wenn im Fenster etwas markiert ist und sie etwas ausgeben wollen).
Ab Python 3.9. Zusatzpakete: siehe requirements.txt.
"""
from __future__ import annotations

import configparser
import dataclasses
import datetime
import hashlib
import hmac
import http.server
import json
import os
import re
import secrets
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.parse
import webbrowser
from email.message import EmailMessage
from typing import Any, Callable, Optional, Union

VERSION = "1.11.4"
GEPACKT = getattr(sys, "frozen", False)     # als Rechnungsversand.exe (PyInstaller)
ORDNER = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
if not GEPACKT:
    sys.path.insert(0, os.path.join(ORDNER, "lib"))

import erechnung  # noqa: E402
import kunden as kundentabelle  # noqa: E402
import rechnung_lesen  # noqa: E402
import sicherung as sicherungen  # noqa: E402
import versand  # noqa: E402
import zugang  # noqa: E402

SUPPORT_ADRESSE = os.environ.get("RV_SUPPORT_ADRESSE", "").strip()   # Ziel von "Problem melden" (Web: Pflicht-Einstellung)
HOST = "127.0.0.1"
PORT = 47821
MAX_DATEIEN = 500
MAX_ANFRAGE = 64 * 1024
MAX_PASSWORT = 200
MAX_FEHL_FOLGE = 3        # so viele abgelehnte Mails hintereinander -> Versand anhalten
MAX_PROJEKTE = 50         # gemerkte Rechnungsordner („Projekte“)
TOKEN_MARKE = b'<meta name="rv-token" content="">'
KEIN_ZUGANG = ("<!doctype html><meta charset=utf-8><title>Rechnungsversand</title><body style='font-family:"
               "Segoe UI,sans-serif;padding:40px'><h2>Kein Zugang</h2><p>Bitte den Rechnungsversand über das "
               "Symbol auf dem Desktop oder im Startmenü öffnen.</p></body>")
SEITE = "Rechnungsversand.html"

def wach_halten(an: bool) -> None:
    """Windows während eines Versands nicht von selbst in den Ruhezustand gehen lassen (der Bildschirm darf aus).
    Gilt für den aufrufenden Faden."""
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000001 if an else 0x80000000)  # type: ignore[attr-defined]  # gibt es nur unter Windows
    except (ImportError, AttributeError, OSError):
        pass    # nur Komfort: ohne den Aufruf kann der Rechner während des Versands einschlafen


def ordner_dialog(ausgabe: str, titel: str = "Ordner mit den Rechnungen") -> None:
    """Läuft in einem eigenen Prozess (Tk braucht den Hauptfaden). Schreibt den Pfad in die Datei ausgabe."""
    import tkinter
    from tkinter import filedialog
    w = tkinter.Tk()
    w.withdraw()
    w.attributes("-topmost", True)
    p = filedialog.askdirectory(title=titel, mustexist=True)
    with open(ausgabe, "w", encoding="utf-8") as f:
        f.write(p or "")


def dialog_befehl(ausgabe: str, titel: str = "Ordner mit den Rechnungen") -> list[str]:
    if GEPACKT:
        return [sys.executable, "--ordner-dialog", ausgabe, titel]
    return [sys.executable, os.path.abspath(__file__), "--ordner-dialog", ausgabe, titel]


# Bekannte Anbieter: Postausgangsserver je Domain der Absender-Adresse.
ANBIETER = {
    "web.de": ("smtp.web.de", 587, "starttls"),
    "gmx.de": ("mail.gmx.net", 587, "starttls"), "gmx.net": ("mail.gmx.net", 587, "starttls"),
    "gmx.at": ("mail.gmx.net", 587, "starttls"), "gmx.ch": ("mail.gmx.net", 587, "starttls"),
    "t-online.de": ("securesmtp.t-online.de", 465, "ssl"), "magenta.de": ("securesmtp.t-online.de", 465, "ssl"),
    "gmail.com": ("smtp.gmail.com", 587, "starttls"), "googlemail.com": ("smtp.gmail.com", 587, "starttls"),
    "outlook.de": ("smtp-mail.outlook.com", 587, "starttls"), "outlook.com": ("smtp-mail.outlook.com", 587, "starttls"),
    "hotmail.de": ("smtp-mail.outlook.com", 587, "starttls"), "hotmail.com": ("smtp-mail.outlook.com", 587, "starttls"),
    "freenet.de": ("mx.freenet.de", 587, "starttls"),
    "posteo.de": ("posteo.de", 587, "starttls"),
    "ionos.de": ("smtp.ionos.de", 587, "starttls"),
    "1und1.de": ("smtp.1und1.de", 587, "starttls"),
    "strato.de": ("smtp.strato.de", 465, "ssl"),
}

EINSTELLUNGEN_VORLAGE = """; Rechnungsversand, Einstellungen
; Wird im Programm unter "Einstellungen" gepflegt. Hier muss nichts von Hand geändert werden.
; Das Passwort steht hier NICHT. Es wird bei jedem Versand im Programm eingetippt.

[absender]
; So steht der Absender beim Kunden.
name = {name}
adresse = {adresse}

[smtp]
; Postausgangsserver. benutzer leer lassen heißt: dieselbe Adresse wie oben.
server = {server}
port = {port}
sicherheit = {sicherheit}
benutzer = {benutzer}

[versand]
; Pause zwischen zwei Mails in Sekunden (manche Anbieter bremsen, wenn es zu schnell geht).
pause_sekunden = {pause}
; Schonender Versand: nach so vielen Mails macht das Programm eine längere Pause (0 = aus, höchstens 100) ...
paket_groesse = {paket}
; ... und zwar so viele Minuten lang (1 bis 60). Danach geht es von selbst weiter.
paket_pause_minuten = {paket_pause}
; ja = jede Mail geht als Blindkopie auch an die eigene Adresse (Beleg im Posteingang).
kopie_an_absender = {kopie}
; Zusätzliche Blindkopie jeder Rechnungsmail an diese Adresse(n), z. B. das Buchhaltungs-/DATEV-Postfach.
; Mehrere mit Strichpunkt trennen (höchstens 3). Leer = keine.
kopie_an = {kopie_an}

[erechnung]
; ja = es geht nur raus, was eine gültige E-Rechnung (ZUGFeRD) enthält oder bekommen kann.
pflicht = {pflicht}
; ja = hat die E-Rechnung der Kasse Fehler (z. B. falsche Zahlungsart), ersetzt das Programm sie durch eine eigene.
kasse_ersetzen = {ersetzen}
; USt-IdNr. der Station (z. B. DE123456789). Pflicht in jeder E-Rechnung (EN 16931, Regel BR-CO-26),
; wird genommen, wenn sie nicht auf der Rechnung der Kasse steht.
ust_id = {ust_id}
; Positionen mit 0 % Steuer (z. B. Lotto): E = steuerfrei, O = nicht steuerbar (durchlaufender Posten).
; null_grund steht so in der E-Rechnung. Leer = solche Rechnungen stehen unter "Erst klären".
null_kategorie = {null_kategorie}
null_grund = {null_grund}
; Handelsregisternummer (z. B. HRB 1234, Amtsgericht Musterstadt). Pflicht für "nicht steuerbar" (O),
; weil die E-Rechnung dann keine USt-IdNr. enthalten darf.
handelsregister = {handelsregister}
"""


def einstellungen_text(name: str = "", adresse: str = "", server: str = "smtp.web.de", port: int = 587,
                       sicherheit: str = "starttls", benutzer: str = "", pause: object = "3", kopie: str = "ja",
                       pflicht: str = "ja", ersetzen: str = "nein", ust_id: str = "", null_grund: str = "",
                       null_kategorie: str = "E", handelsregister: str = "", kopie_an: str = "",
                       paket: object = "0", paket_pause: object = "5") -> str:
    return EINSTELLUNGEN_VORLAGE.format(name=name, adresse=adresse, server=server, port=port,
                                        sicherheit=sicherheit, benutzer=benutzer, pause=pause, kopie=kopie,
                                        pflicht=pflicht, ersetzen=ersetzen, ust_id=ust_id, null_grund=null_grund,
                                        null_kategorie=null_kategorie, handelsregister=handelsregister,
                                        kopie_an=kopie_an, paket=paket, paket_pause=paket_pause)


MAX_KOPIE_AN = 3


def pruefe_kopie_an(text: object) -> tuple[list[str], str]:
    """Zusätzliche Kopie-Adressen. -> (Liste gültiger Adressen, Fehler oder '')."""
    if not isinstance(text, str):
        return [], "Angaben ungültig."
    adressen = [a.strip() for a in re.split(r"[;,\s]+", text) if a.strip()]
    if len(adressen) > MAX_KOPIE_AN:
        return [], "Höchstens %d zusätzliche Kopie-Adressen." % MAX_KOPIE_AN
    kaputt = [a for a in adressen if not kundentabelle.mail_ok(a)]
    if kaputt:
        return [], "Diese Kopie-Adresse stimmt nicht: %s" % kaputt[0][:60]
    if len({a.lower() for a in adressen}) != len(adressen):
        return [], "Dieselbe Kopie-Adresse steht doppelt drin."
    return adressen, ""


def kopie_empfaenger(e: dict[str, Any], empfaenger: list[str]) -> list[str]:
    """Blindkopien einer Rechnungsmail: eigene Adresse (wenn eingeschaltet) und die festen Kopie-Adressen –
    ohne Doppelte und ohne Adressen, die ohnehin Empfänger sind."""
    schon = {a.lower() for a in empfaenger}
    aus = []
    for a in ([e["adresse"]] if e["kopie"] else []) + list(e.get("kopie_an") or []):
        if a and a.lower() not in schon:
            schon.add(a.lower())
            aus.append(a)
    return aus


def lies_vorgabe() -> dict[str, str]:
    """Für wen diese Ausgabe gebaut wurde (vorgabe.json neben dem Programmcode, siehe skripte\\paket-bauen.ps1)."""
    try:
        with open(os.path.join(ORDNER, "vorgabe.json"), encoding="utf-8-sig") as f:
            station = json.load(f).get("station", "")
    except (OSError, ValueError, AttributeError):
        return {"station": ""}
    station = " ".join(station.split())[:80] if isinstance(station, str) else ""
    return {"station": "" if re.search("[\\x00-\\x1f\\x7f\"]", station) else station}


def einst_text_aus(e: dict[str, Any], **neu: Any) -> str:
    """einstellungen.ini-Text aus dem aktuellen Stand e, einzelne Werte überschrieben."""
    w = dict(name=e["name"], adresse=e["adresse"], server=e["server"], port=e["port"], sicherheit=e["sicherheit"],
             benutzer="" if e["benutzer"] in ("", e["adresse"]) else e["benutzer"], pause="%g" % e["pause"],
             kopie="ja" if e["kopie"] else "nein", pflicht="ja" if e["erechnung"] else "nein",
             ersetzen="ja" if e["kasse_ersetzen"] else "nein", ust_id=e["ust_id"], null_grund=e["null_grund"],
             null_kategorie=e["null_kategorie"], handelsregister=e["handelsregister"],
             kopie_an="; ".join(e.get("kopie_an") or []), paket=e.get("paket", 0), paket_pause=e.get("paket_pause", 5))
    w.update(neu)
    return einstellungen_text(**w)


def zugangs_bindung(art: str, e: dict[str, Any]) -> list[Any] | None:
    """Wofür ein gemerkter Zugang gilt. Passwort: Server, Port, Benutzer. Microsoft (Token per SMTP): Server, Port.
    Google läuft über die Gmail-Schnittstelle, dort gibt es keinen einstellbaren Server."""
    if art == "passwort":
        return [str(e["server"]).strip().lower(), int(e["port"]), str(e["benutzer"]).strip().lower()]
    if art == "microsoft":
        return [str(e["server"]).strip().lower(), int(e["port"])]
    return None


def pruefe_null_grund(text: object) -> tuple[str, str]:
    """Befreiungsgrund für 0 %-Positionen. -> (bereinigter Text, Fehler oder '')."""
    text = text.strip() if isinstance(text, str) else ""
    if len(text) > 200:
        return text, "Der Befreiungsgrund ist zu lang (höchstens 200 Zeichen)."
    if re.search("[\\x00-\\x1f\\x7f{}]", text):
        return text, "Der Befreiungsgrund darf keine Zeilenumbrüche oder geschweiften Klammern enthalten."
    return text, ""


def eigene_dateien() -> str:
    """Ordner "Dokumente" des Benutzers (auch wenn er in OneDrive liegt)."""
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes
            puffer = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
            shell32 = ctypes.windll.shell32  # type: ignore[attr-defined]  # gibt es nur unter Windows
            if shell32.SHGetFolderPathW(None, 5, None, 0, puffer) == 0 and puffer.value:
                return puffer.value
        except (ImportError, AttributeError, OSError, ValueError):
            pass    # dann der übliche Ort unten
    return os.path.join(os.path.expanduser("~"), "Documents")


Mailweg = Union[versand.Sender, versand.GmailSender]


class Fehler(Exception):
    def __init__(self, status: int, text: str) -> None:
        Exception.__init__(self, text)
        self.status, self.text = status, text


class Auslassen(Exception):
    """Diese eine Rechnung geht nicht raus, der Lauf macht mit der nächsten weiter."""


class Anhalten(Exception):
    """Der Versand endet hier, der Rest bleibt liegen. Der Text steht danach in der Oberfläche."""


@dataclasses.dataclass
class Versandlauf:
    """Was für einen Lauf fest steht, dazu die zwei Zähler, die ihn bremsen."""
    sender: Any
    einst: dict
    ordner: str
    text: dict
    anpassungen: dict
    erneut: Any
    test: bool
    im_paket: int = 0           # Mails seit der letzten langen Pause
    fehl_folge: int = 0         # Ablehnungen hintereinander


def jetzt() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def verlauf_id(z: dict[str, Any]) -> str:
    """Kennung eines Verlaufseintrags (Zeile des Versandprotokolls) für die Oberfläche."""
    return hashlib.sha256(("%s\0%s\0%s" % (z["rechnungsnummer"], z["rechnungsdatum"], z["sha256"]))
                          .encode("utf-8", "surrogatepass")).hexdigest()[:16]


def projekt_name(name: object) -> str:
    """Name eines Projekts (zugleich Ordnername beim Anlegen). -> bereinigter Name, wirft Fehler(400)."""
    if not isinstance(name, str):
        raise Fehler(400, "Bitte einen Namen eingeben.")
    name = " ".join(name.split())
    if not name or len(name) > 60:
        raise Fehler(400, "Der Name muss 1 bis 60 Zeichen haben.")
    if re.search(r'[\\/:*?"<>|\x00-\x1f]', name) or name.startswith(".") or name.endswith("."):
        raise Fehler(400, 'Der Name darf keines dieser Zeichen enthalten: \\ / : * ? " < > | '
                          "und nicht mit einem Punkt beginnen oder enden.")
    if re.match(r"^(con|prn|aux|nul|com\d|lpt\d)(\..*)?$", name, re.IGNORECASE):
        raise Fehler(400, "Diesen Namen erlaubt Windows nicht. Bitte einen anderen wählen.")
    return name


def _pfad_gleich(a: str, b: str) -> bool:
    return os.path.normcase(os.path.normpath(a)) == os.path.normcase(os.path.normpath(b))


def archiv_stamm(name: str) -> str:
    """Dateiname (ohne .pdf), unter dem eine gesendete PDF im Archiv liegt."""
    return re.sub(r"[^A-Za-z0-9ÄÖÜäöüß._ -]", "_", os.path.splitext(name)[0]).strip(" .")[:110] or "rechnung"


def atomar_schreiben(ziel: str, roh: bytes) -> None:
    tmp = "%s.tmp-%s" % (ziel, secrets.token_hex(4))
    with open(tmp, "wb") as f:
        f.write(roh)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, ziel)


def lies_einstellungen(pfad: str) -> tuple[dict[str, Any], list[str]]:
    """-> (einst, fehlerliste). einst ist immer vollständig, bei Fehlern mit Vorgaben."""
    e: dict[str, Any] = {"name": "", "adresse": "", "server": "smtp.web.de", "port": 587, "sicherheit": "starttls",
         "benutzer": "", "pause": 3.0, "kopie": True, "erechnung": True, "kasse_ersetzen": False, "ust_id": "",
         "null_grund": "", "null_kategorie": "E", "handelsregister": "", "kopie_an": [], "paket": 0, "paket_pause": 5}
    fehler = []
    if not os.path.exists(pfad):
        try:
            with open(pfad, "w", encoding="utf-8", newline="\r\n") as f:
                # Neue Station: schonender Versand; mangelhafte E-Rechnungen der Kasse (z. B. „bar“ statt
                # Lastschrift) durch eigene ersetzen. Wie bei der eigenen Station.
                f.write(einstellungen_text(paket="10", ersetzen="ja"))
        except OSError:
            return e, ["einstellungen.ini fehlt und lässt sich nicht anlegen"]
    cp = configparser.ConfigParser(interpolation=None)
    try:
        with open(pfad, encoding="utf-8-sig") as f:
            cp.read_file(f)
    except (OSError, UnicodeDecodeError, configparser.Error) as ex:
        return e, ["einstellungen.ini ist nicht lesbar (%s)" % type(ex).__name__]
    def hole(s: str, k: str, d: str = "") -> str:
        return cp.get(s, k, fallback=d).strip()
    e["name"] = hole("absender", "name")[:120]
    e["adresse"] = hole("absender", "adresse")
    e["server"] = hole("smtp", "server", "smtp.web.de")
    e["sicherheit"] = hole("smtp", "sicherheit", "starttls").lower()
    e["benutzer"] = hole("smtp", "benutzer") or e["adresse"]
    if not e["name"] or re.search("[\\x00-\\x1f\\x7f\"]", e["name"]):
        fehler.append("Firmenname fehlt")
    if not kundentabelle.mail_ok(e["adresse"]):
        fehler.append("E-Mail-Adresse des Absenders fehlt")
    if not re.match(r"^[A-Za-z0-9.-]{1,253}$", e["server"]):
        fehler.append("einstellungen.ini: server ist ungültig")
    try:
        e["port"] = int(hole("smtp", "port", "587"))
        if not 1 <= e["port"] <= 65535:
            raise ValueError
    except ValueError:
        e["port"] = 587
        fehler.append("einstellungen.ini: port ist keine gültige Zahl")
    if e["sicherheit"] not in ("starttls", "ssl", "keine"):
        fehler.append("einstellungen.ini: sicherheit muss starttls oder ssl sein")
    elif e["sicherheit"] == "keine" and e["server"] not in versand.LOKAL:
        fehler.append("einstellungen.ini: sicherheit = keine ist nur für Tests auf diesem PC erlaubt")
    if e["benutzer"] and (re.search(r"[\x00-\x20\x7f]", e["benutzer"]) or len(e["benutzer"]) > 254):
        fehler.append("einstellungen.ini: benutzer ist ungültig")
    try:
        e["pause"] = float(hole("versand", "pause_sekunden", "3").replace(",", "."))
        if not 0 <= e["pause"] <= 120:
            raise ValueError
    except ValueError:
        e["pause"] = 3.0
        fehler.append("einstellungen.ini: pause_sekunden muss zwischen 0 und 120 liegen")
    # Fehlt der Eintrag (Einstellungen aus älterer Version), bleibt alles wie bisher: aus.
    for feld, schluessel, vorgabe, von, bis in (("paket", "paket_groesse", 0, 0, 100),
                                                ("paket_pause", "paket_pause_minuten", 5, 1, 60)):
        try:
            e[feld] = int(hole("versand", schluessel, str(vorgabe)))
            if not von <= e[feld] <= bis:
                raise ValueError
        except ValueError:
            e[feld] = vorgabe
            fehler.append("einstellungen.ini: %s muss eine ganze Zahl zwischen %d und %d sein" % (schluessel, von, bis))
    kopie = hole("versand", "kopie_an_absender", "ja").lower()
    if kopie in ("ja", "j", "1", "true"):
        e["kopie"] = True
    elif kopie in ("nein", "n", "0", "false"):
        e["kopie"] = False
    else:
        fehler.append("einstellungen.ini: kopie_an_absender muss ja oder nein sein")
    e["kopie_an"], f_kopie = pruefe_kopie_an(hole("versand", "kopie_an"))
    if f_kopie:
        fehler.append("einstellungen.ini: kopie_an – " + f_kopie)
    e["erechnung"] = hole("erechnung", "pflicht", "ja").lower() not in ("nein", "n", "0", "false")
    e["kasse_ersetzen"] = hole("erechnung", "kasse_ersetzen", "nein").lower() in ("ja", "j", "1", "true")
    e["ust_id"] = hole("erechnung", "ust_id").upper().replace(" ", "")
    if e["ust_id"] and not erechnung.P_UST_ID.match(e["ust_id"]):
        fehler.append("USt-IdNr. ist ungültig (Beispiel: DE123456789)")
    e["null_grund"], f_null = pruefe_null_grund(hole("erechnung", "null_grund"))
    if f_null:
        e["null_grund"] = ""
        fehler.append("einstellungen.ini: " + f_null)
    e["null_kategorie"] = hole("erechnung", "null_kategorie", "E").upper() or "E"
    if e["null_kategorie"] not in ("E", "O"):
        e["null_kategorie"] = "E"
        fehler.append("einstellungen.ini: null_kategorie muss E oder O sein")
    e["handelsregister"], f_hr = pruefe_null_grund(hole("erechnung", "handelsregister"))
    if f_hr or len(e["handelsregister"]) > 100:
        e["handelsregister"] = ""
        fehler.append("einstellungen.ini: handelsregister ist ungültig")
    return e, fehler


NAME_FUELLWORTE = {"gmbh", "mbh", "ag", "kg", "kgaa", "ohg", "gbr", "ug", "se", "ev", "ek", "ltd", "inc", "co",
                   "und", "haftungsbeschraenkt", "inh", "inhaber", "firma", "fa", "herr", "frau", "der", "die",
                   "das", "von", "vom"}


def _name_normal(text: str) -> str:
    text = (text or "").casefold()
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("ß", "ss")):
        text = text.replace(a, b)
    return text


def name_worte(name: str) -> list[str]:
    """Kennzeichnende Wörter eines Firmennamens (ohne Rechtsform und Füllwörter)."""
    return [w for w in re.split(r"[^0-9a-z]+", _name_normal(name)) if len(w) >= 2 and w not in NAME_FUELLWORTE]


def plausibel(erg: dict[str, Any]) -> list[str]:
    """Hinweise auf typische Bedienfehler (alter Ordner, falscher Monat, Nullrechnung)."""
    h = []
    try:
        d = datetime.datetime.strptime(erg.get("datum", ""), "%d.%m.%Y").date()
        heute = datetime.date.today()
        if (heute - d).days > 120:
            h.append("Rechnung ist vom %s – über 4 Monate alt. Richtiger Ordner?" % erg["datum"])
        elif (d - heute).days > 7:
            h.append("Rechnungsdatum %s liegt in der Zukunft. Datum am Kassen-PC prüfen?" % erg["datum"])
    except ValueError:
        pass
    b = erg.get("betrag", "")
    if b and b.lstrip("-").replace(".", "").replace(",", "").strip("0") == "":
        h.append("Rechnungsbetrag ist 0,00 €")
    elif b.startswith("-"):
        h.append("Betrag ist negativ (Gutschrift)")
    return h


class Kern:
    """Der ganze Zustand des Programms. Alle Zugriffe über self.schloss."""

    def __init__(self, daten: str, einst_pfad: str, kunden_pfad: str, start_ordner: str = "") -> None:
        self.daten, self.einst_pfad, self.kunden_pfad = daten, einst_pfad, kunden_pfad
        self.schloss = threading.RLock()
        self.dialog_schloss = threading.Lock()
        self.einst, self.einst_fehler = lies_einstellungen(einst_pfad)
        self.protokoll = versand.Protokoll(os.path.join(daten, "versandprotokoll.csv"))
        self.mailtext_pfad = os.path.join(daten, "mailtext.json")
        self.anpassungen_pfad = os.path.join(daten, "mailanpassungen.json")   # Betreff/Text je Rechnung
        self._anp: dict[str, Any] = {}
        self.ohne_pfad = os.path.join(daten, "ohne-erechnung.json")   # bestätigte Ausnahmen je Rechnung (PDF)
        self._ohne: dict[str, Any] = {}
        self.zustand_pfad = os.path.join(daten, "zustand.json")
        self.ordner = ""
        self.rechnungen: list[dict[str, Any]] = []          # öffentliche Sicht, Reihenfolge wie im Ordner
        self.intern: dict[str, dict[str, Any]] = {}              # id -> alles, was zum Senden gebraucht wird
        self.kunden_probleme: list[str] = []
        self.kunden_anzahl = 0
        self.eingelesen = ""
        self.lese_fehler = ""
        self.lauf: dict[str, Any] = {"aktiv": False, "test": False, "gesamt": 0, "erledigt": 0,
                                     "ergebnisse": [], "fehler": "", "ende": ""}
        self.abbruch = threading.Event()
        if start_ordner:
            self.ordner = start_ordner
        else:
            try:
                with open(self.zustand_pfad, encoding="utf-8") as f:
                    o = json.load(f).get("ordner", "")
                if isinstance(o, str) and os.path.isabs(o) and os.path.isdir(o):
                    self.ordner = o
            except (OSError, ValueError, AttributeError):
                pass
        self.kunden_liste: list[dict[str, Any]] = []
        self.projekt_kopiert = 0      # so viele PDFs hat das letzte „Neues Projekt“ mitgenommen
        self.ordner_hinweis = ""
        self.letzter_kontakt = time.time()
        self.tschuess = 0.0
        self.tresor = zugang.Tresor(os.path.join(daten, "zugang.dat"))
        self._zugang()                # ein Passwort aus einer älteren Version wird gelöscht (seit 1.11.3)
        self.oauth_konfig = zugang.lade_konfig(ORDNER)
        self.anmeldung: zugang.Anmeldung | None = None
        self.anmeldung_meldung = ""
        self.letzte_meldung = 0.0
        self.sicherer: sicherungen.Sicherung | None = None          # automatische doppelte Sicherung (nur lokale Version, siehe main)
        self.gefuehrt = False         # geführte Einrichtung anbieten (nur lokale Version, siehe main)
        self.beendet = False          # das Programm fährt gerade herunter: keinen Versand mehr beginnen
        self.vorgabe = lies_vorgabe()
        try:
            self.einlesen()
        except Fehler as e:
            self.lese_fehler = e.text

    # ----- Kunden im Programm -----

    def _kunden_neu(self) -> dict[str, dict[str, Any]]:
        kunden, probleme = kundentabelle.lies_kunden(self.kunden_pfad)
        self.kunden_probleme, self.kunden_anzahl = probleme, len(kunden)
        self.kunden_liste = kundentabelle.alle_zeilen(self.kunden_pfad)
        return kunden

    def kunde_speichern(self, zeile: int | None, alt_nr: Any, daten: Any, vorher: Any = None) -> None:
        """zeile=None: neuer Kunde. Sonst die Zeile aus der Liste, alt_nr muss noch dort stehen.
        vorher: die Zeile, wie das Fenster sie gezeigt hat (Schutz vor veralteten Fenstern)."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            if not isinstance(daten, dict):
                raise Fehler(400, "Angaben fehlen.")
            werte, fehler = kundentabelle.pruefe_eingabe(
                daten.get("nr", ""), daten.get("name", ""), daten.get("mail", ""),
                daten.get("anrede", ""), daten.get("versand"), daten.get("erechnung"))
            if fehler:
                raise Fehler(400, " ".join(fehler))
            liste = self._kundenliste_zum_schreiben()
            neu = [dict(k) for k in liste]
            if zeile is None:
                ziel = None
            else:
                ziel = next((i for i, k in enumerate(neu) if k["zeile"] == zeile and k["nr"] == alt_nr), None)
                if ziel is None:
                    raise Fehler(409, "Die Kundenliste hat sich inzwischen geändert. Bitte noch einmal öffnen.")
                self._unveraendert_seit(neu[ziel], vorher if vorher is not None else daten.get("vorher"))
            if any(k["nr"] == werte["nr"] for i, k in enumerate(neu) if i != ziel):
                raise Fehler(400, "Die Kundennummer %s gibt es schon." % werte["nr"])
            if ziel is None:
                neu.append(werte)
            else:
                werte["zeile"] = neu[ziel]["zeile"]     # Zusatzspalten dieser Zeile bleiben erhalten
                neu[ziel] = werte
            self._kunden_schreiben(neu)

    def kunde_loeschen(self, zeile: int | None, alt_nr: Any, vorher: Any = None) -> None:
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            liste = self._kundenliste_zum_schreiben()
            rest = [k for k in liste if not (k["zeile"] == zeile and k["nr"] == alt_nr)]
            if len(rest) != len(liste) - 1:
                raise Fehler(409, "Die Kundenliste hat sich inzwischen geändert. Bitte neu laden.")
            self._unveraendert_seit(next(k for k in liste if k["zeile"] == zeile and k["nr"] == alt_nr), vorher)
            self._kunden_schreiben(rest)

    def _kundenliste_zum_schreiben(self) -> list[dict[str, Any]]:
        """Aktuelle Zeilen der Kundentabelle – aber nur, wenn die Tabelle als Ganzes lesbar ist. Sonst würde
        das Speichern eines einzelnen Kunden (z. B. nach umbenannter Kopfzeile) alle anderen Zeilen löschen."""
        _kunden, probleme = kundentabelle.lies_kunden(self.kunden_pfad)
        grundsaetzlich = [p for p in probleme if not p.startswith("Zeile ")
                          and not p.startswith(("Kundentabelle fehlt", "Kundentabelle ist leer"))]
        if grundsaetzlich:
            raise Fehler(409, "Die Kundentabelle lässt sich gerade nicht sicher speichern: %s. Bitte zuerst in Excel "
                              "beheben (oder schließen) und dann noch einmal speichern." % grundsaetzlich[0][:200])
        return kundentabelle.alle_zeilen(self.kunden_pfad)

    @staticmethod
    def _unveraendert_seit(aktuell: dict[str, Any], vorher: Any) -> None:
        """Ein Fenster mit veraltetem Stand darf eine inzwischen geänderte Zeile nicht überschreiben (sonst käme
        z. B. eine schon korrigierte Mail-Adresse zurück). vorher = Zeile, wie das Fenster sie angezeigt hat."""
        if not isinstance(vorher, dict):
            return
        for feld in ("nr", "name", "mail", "anrede", "versand", "erechnung"):
            if feld in vorher and vorher[feld] != aktuell.get(feld):
                raise Fehler(409, "Dieser Kunde wurde inzwischen geändert (z. B. in Excel oder in einem anderen "
                                  "Fenster). Bitte die Seite neu laden und die Änderung noch einmal machen.")

    def _kunden_schreiben(self, zeilen: list[dict[str, Any]]) -> None:
        # Bedienfehler "versehentlich gelöscht/überschrieben": vorher eine Kopie ablegen (die letzten 30)
        try:
            if os.path.exists(self.kunden_pfad):
                ordner_v = os.path.join(self.daten, "versionen")
                os.makedirs(ordner_v, exist_ok=True)
                shutil.copy2(self.kunden_pfad, os.path.join(ordner_v, "kunden-%s.xlsx" % datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")))
                alt = sorted(x for x in os.listdir(ordner_v) if x.startswith("kunden-"))
                for x in alt[:-30]:
                    os.remove(os.path.join(ordner_v, x))
        except OSError:
            pass
        try:
            kundentabelle.schreibe_zeilen(self.kunden_pfad, zeilen)
        except PermissionError:
            raise Fehler(409, "Die Kundentabelle ist gerade in Excel geöffnet. Bitte Excel schließen und noch einmal speichern.") from None
        except ValueError as ex:
            raise Fehler(400, str(ex)) from ex
        try:
            self._einlesen()
        except Fehler as e:
            self.lese_fehler = e.text

    # ----- Einstellungen im Programm -----

    def erechnung_speichern(self, pflicht: Any, ersetzen: Any, ust_id: Any = None, null_grund: Any = None,
                            null_kategorie: Any = None, handelsregister: Any = None) -> None:
        """Einstellungen der E-Rechnung. None = Wert bleibt, wie er ist."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            if not isinstance(pflicht, bool) or not isinstance(ersetzen, bool):
                raise Fehler(400, "Angaben ungültig.")
            e = self.einst
            ust_id = e["ust_id"] if ust_id is None else ust_id
            null_grund = e["null_grund"] if null_grund is None else null_grund
            null_kategorie = e["null_kategorie"] if null_kategorie is None else null_kategorie
            handelsregister = e["handelsregister"] if handelsregister is None else handelsregister
            if not all(isinstance(x, str) for x in (ust_id, null_grund, null_kategorie, handelsregister)):
                raise Fehler(400, "Angaben ungültig.")
            ust_id = ust_id.strip().upper().replace(" ", "")
            if ust_id and not erechnung.P_UST_ID.match(ust_id):
                raise Fehler(400, "Die USt-IdNr. stimmt nicht (Beispiel: DE123456789).")
            null_grund, f_null = pruefe_null_grund(null_grund)
            if f_null:
                raise Fehler(400, f_null)
            null_kategorie = null_kategorie.strip().upper()
            if null_kategorie not in ("E", "O"):
                raise Fehler(400, "Steuerart für 0 %-Positionen muss „steuerfrei“ oder „nicht steuerbar“ sein.")
            handelsregister, f_hr = pruefe_null_grund(handelsregister)
            if f_hr or len(handelsregister) > 100:
                raise Fehler(400, "Die Handelsregisternummer stimmt nicht (höchstens 100 Zeichen, keine Zeilenumbrüche).")
            if null_kategorie == "O" and null_grund and not handelsregister:
                raise Fehler(400, "Für „nicht steuerbar“ braucht die E-Rechnung die Handelsregisternummer "
                                  "(z. B. „HRB 1234, Amtsgericht Musterstadt“), weil dann keine USt-IdNr. drinstehen darf.")
            inhalt = einst_text_aus(e, pflicht="ja" if pflicht else "nein", ersetzen="ja" if ersetzen else "nein",
                                    ust_id=ust_id, null_grund=null_grund, null_kategorie=null_kategorie,
                                    handelsregister=handelsregister)
            atomar_schreiben(self.einst_pfad, inhalt.replace("\n", "\r\n").encode("utf-8"))
            self.einst, self.einst_fehler = lies_einstellungen(self.einst_pfad)
            try:
                self._einlesen()
            except Fehler as ex:
                self.lese_fehler = ex.text

    def einstellungen_speichern(self, name: Any, adresse: Any, kopie: Any, server: Any = None, port: Any = None,
                                sicherheit: Any = None, kopie_an: Any = None, paket: Any = None,
                                paket_pause: Any = None) -> None:
        """kopie_an: zusätzliche Kopie-Adresse(n) als Text; paket/paket_pause: schonender Versand. None = bleibt, wie es ist."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            if kopie_an is None:
                kopie_liste = list(self.einst.get("kopie_an") or [])
            else:
                kopie_liste, f_kopie = pruefe_kopie_an(kopie_an)
                if f_kopie:
                    raise Fehler(400, f_kopie)
            try:
                paket = self.einst["paket"] if paket is None else int(str(paket).strip())
                paket_pause = self.einst["paket_pause"] if paket_pause is None else int(str(paket_pause).strip())
                if not 0 <= paket <= 100 or not 1 <= paket_pause <= 60:
                    raise ValueError
            except ValueError:
                raise Fehler(400, "Schonender Versand: höchstens 100 Mails je Päckchen und 1 bis 60 Minuten Pause.") from None
            name = name.strip() if isinstance(name, str) else ""
            adresse = adresse.strip() if isinstance(adresse, str) else ""
            if not name or len(name) > 120 or re.search("[\\x00-\\x1f\\x7f\"]", name):
                raise Fehler(400, "Bitte einen Firmennamen eintragen (ohne Anführungszeichen).")
            if not kundentabelle.mail_ok(adresse):
                raise Fehler(400, "Die E-Mail-Adresse stimmt nicht.")
            if kopie is not True and kopie is not False:
                raise Fehler(400, "Kopie muss an oder aus sein.")
            e = self.einst
            server = server.strip().lower() if isinstance(server, str) and server.strip() else e["server"]
            if not re.match(r"^[a-z0-9.-]{1,253}$", server) and server not in versand.LOKAL:
                raise Fehler(400, "Der Postausgangsserver stimmt nicht (z. B. smtp.web.de).")
            try:
                port = int(port) if port not in (None, "") else e["port"]
                if not 1 <= port <= 65535:
                    raise ValueError
            except (TypeError, ValueError):
                raise Fehler(400, "Der Port muss eine Zahl sein (meist 587 oder 465).") from None
            erlaubt = ("starttls", "ssl", "keine") if server in versand.LOKAL else ("starttls", "ssl")
            sicherheit = sicherheit if sicherheit in erlaubt else e["sicherheit"]
            if sicherheit not in erlaubt:
                sicherheit = "ssl" if port == 465 else "starttls"
            # Häufiger Fehler: Port und Verschlüsselung passen nicht zusammen -> stillschweigend richtigstellen
            if port == 465 and sicherheit == "starttls":
                sicherheit = "ssl"
            elif port == 587 and sicherheit == "ssl":
                sicherheit = "starttls"
            inhalt = einst_text_aus(e, name=name, adresse=adresse, server=server, port=port, sicherheit=sicherheit,
                                    kopie="ja" if kopie else "nein", kopie_an="; ".join(kopie_liste),
                                    paket=paket, paket_pause=paket_pause)
            geaendert = adresse.lower() != e["adresse"].lower() or server != e["server"]
            atomar_schreiben(self.einst_pfad, inhalt.replace("\n", "\r\n").encode("utf-8"))
            self.einst, self.einst_fehler = lies_einstellungen(self.einst_pfad)
            if geaendert:     # gespeicherte Anmeldung gehört zum alten Konto -> verwerfen
                self.tresor.loeschen()
            # Die erzeugten E-Rechnungen enthalten die Absender-Adresse -> mit den neuen Angaben neu bauen
            try:
                self._einlesen()
            except Fehler as ex:
                self.lese_fehler = ex.text

    # ----- Mailtext -----

    def mailtext(self) -> dict[str, Any]:
        try:
            with open(self.mailtext_pfad, encoding="utf-8") as f:
                m = json.load(f)
            if (isinstance(m, dict) and m.get("freigegeben") is True
                    and not versand.pruefe_vorlage(m.get("betreff"), m.get("text"))):
                return {"betreff": m["betreff"], "text": m["text"], "freigegeben": True,
                        "gespeichert": str(m.get("gespeichert", ""))[:19]}
        except (OSError, ValueError):
            pass
        return {"betreff": versand.VORSCHLAG_BETREFF, "text": versand.VORSCHLAG_TEXT,
                "freigegeben": False, "gespeichert": ""}

    def mailtext_speichern(self, betreff: Any, text: Any) -> None:
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            fehler = versand.pruefe_vorlage(betreff, text)
            if fehler:
                raise Fehler(400, "Mailtext nicht gespeichert: " + "; ".join(fehler))
            text = text.replace("\r\n", "\n").replace("\r", "\n")
            atomar_schreiben(self.mailtext_pfad, json.dumps(
                {"betreff": betreff.strip(), "text": text, "freigegeben": True, "gespeichert": jetzt()},
                ensure_ascii=False, indent=1).encode("utf-8"))

    # ----- Einzelne Mail anpassen (gilt nur für diese eine Rechnung) -----

    def _anpassungen(self) -> dict[str, Any]:
        """{sha256 der PDF: {"betreff", "text", "rechnungsnummer", "zeit"}} – nur gültige Einträge."""
        try:
            with open(self.anpassungen_pfad, encoding="utf-8") as f:
                roh = json.load(f)
        except (OSError, ValueError):
            return {}
        if not isinstance(roh, dict):
            return {}
        return {k: v for k, v in roh.items() if isinstance(k, str) and isinstance(v, dict)
                and not versand.pruefe_vorlage(v.get("betreff"), v.get("text"))}

    def mail_anpassen(self, kennung: Any, betreff: Any, text: Any) -> None:
        """Betreff und Text für genau diese Rechnung festlegen. betreff=text=None: zurück zum Standardtext.
        Empfänger bleiben bewusst aus der Kundenliste (Schutz vor dem falschen Empfänger)."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            r = self.intern.get(kennung) if isinstance(kennung, str) else None
            if r is None:
                raise Fehler(409, "Die Liste ist nicht mehr aktuell. Bitte neu einlesen.")
            sha = r["erg"]["sha256"]
            alle = self._anpassungen()
            if betreff is None and text is None:
                alle.pop(sha, None)
            else:
                fehler = versand.pruefe_vorlage(betreff, text)
                if fehler:
                    raise Fehler(400, "Nicht gespeichert: " + "; ".join(fehler))
                alle[sha] = {"betreff": betreff.strip(), "text": text.replace("\r\n", "\n").replace("\r", "\n"),
                             "rechnungsnummer": r["erg"]["rechnungsnummer_anzeige"], "zeit": jetzt()}
            atomar_schreiben(self.anpassungen_pfad, json.dumps(alle, ensure_ascii=False, indent=1).encode("utf-8"))
            self._anp = alle
            for o in self.rechnungen:
                if o["id"] == kennung:
                    o["angepasst"] = sha in alle

    # ----- Ausnahme: einzelne Rechnung ohne E-Rechnung senden -----

    def _ausnahmen_ohne(self) -> dict[str, Any]:
        """{sha256 der PDF: {"rechnungsnummer", "kundennummer", "zeit"}}"""
        try:
            with open(self.ohne_pfad, encoding="utf-8") as f:
                roh = json.load(f)
        except (OSError, ValueError):
            return {}
        return {k: v for k, v in roh.items() if isinstance(k, str) and isinstance(v, dict)} if isinstance(roh, dict) else {}

    def ohne_erechnung_setzen(self, kennung: Any, an: Any) -> None:
        """Diese eine Rechnung als normale PDF ohne E-Rechnung senden (an=True) oder die Ausnahme aufheben.
        Nur möglich, wenn die E-Rechnung der EINZIGE Grund ist, dass sie unter "Erst klären" steht.
        Gilt für genau diese PDF (Prüfsumme): eine geänderte Datei braucht eine neue Bestätigung."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            if an is not True and an is not False:
                raise Fehler(400, "Angaben ungültig.")
            r = self.intern.get(kennung) if isinstance(kennung, str) else None
            o = next((x for x in self.rechnungen if x["id"] == kennung), None)
            if r is None or o is None:
                raise Fehler(409, "Die Liste ist nicht mehr aktuell. Bitte neu einlesen.")
            alle = self._ausnahmen_ohne()
            sha = r["erg"]["sha256"]
            if an:
                if not o.get("ohne_moeglich"):
                    raise Fehler(400, "Das geht nur, wenn die E-Rechnung der einzige Grund für „Erst klären“ ist.")
                alle[sha] = {"rechnungsnummer": r["erg"]["rechnungsnummer_anzeige"],
                             "kundennummer": r["erg"]["kundennummer"], "zeit": jetzt()}
            else:
                alle.pop(sha, None)
            atomar_schreiben(self.ohne_pfad, json.dumps(alle, ensure_ascii=False, indent=1).encode("utf-8"))
            try:
                self._einlesen()
            except Fehler as ex:
                self.lese_fehler = ex.text

    def _vorlage_fuer(self, erg: dict[str, Any], standard: dict[str, str],
                      anpassungen: dict[str, Any]) -> tuple[str, str, bool]:
        """-> (betreff, text, angepasst) für diese Rechnung: eigene Fassung oder der Standard-Mailtext."""
        a = anpassungen.get(erg.get("sha256") or "")
        if a:
            return a["betreff"], a["text"], True
        return standard["betreff"], standard["text"], False

    # ----- Ordner und Einlesen -----

    def _dialog(self, titel: str) -> str:
        """Ordner-Auswahl in eigenem Prozess. -> Pfad oder ''."""
        ausgabe = os.path.join(self.daten, ".ordnerwahl-%s.txt" % secrets.token_hex(4))
        try:
            subprocess.run(dialog_befehl(ausgabe, titel), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                           timeout=900, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            with open(ausgabe, encoding="utf-8") as f:
                return f.read().strip()
        except FileNotFoundError:
            return ""
        except (OSError, subprocess.SubprocessError):
            raise Fehler(500, "Das Auswahlfenster ließ sich nicht öffnen.") from None
        finally:
            try:
                os.remove(ausgabe)
            except OSError:
                pass

    def ordner_oeffnen(self, was: Any) -> None:
        if was == "rechnungen":       # der Ordner des aktuellen Projekts – nie anlegen (kann ein Stick sein)
            ziel = self.ordner
            if not ziel or not os.path.isdir(ziel):
                raise Fehler(400, "Der Rechnungsordner ist gerade nicht erreichbar.")
        else:
            ziel = {"daten": self.daten, "archiv": os.path.join(self.daten, "archiv")}.get(was, "")
            if not ziel:
                raise Fehler(400, "Unbekannter Ordner.")
            os.makedirs(ziel, exist_ok=True)
        try:
            if os.name == "nt":
                os.startfile(ziel)  # type: ignore[attr-defined]  # fester Pfad, kein Wert aus der Anfrage
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", ziel])
        except OSError as e:
            raise Fehler(500, "Ordner ließ sich nicht öffnen (%s)" % (e.strerror or "Fehler")) from e

    def sicherung(self) -> str:
        """Alle Daten (Kunden, Einstellungen, Protokoll, Archiv) als ZIP in einen gewählten Ordner."""
        import zipfile
        if not self.dialog_schloss.acquire(blocking=False):
            raise Fehler(409, "Das Auswahlfenster ist schon offen (evtl. hinter diesem Fenster).")
        try:
            ziel = self._dialog("Wohin soll die Sicherung? (z. B. USB-Stick)")
            if not ziel:
                return ""
            ziel = os.path.abspath(ziel)
            try:
                drin = os.path.commonpath([ziel, os.path.abspath(self.daten)]) == os.path.abspath(self.daten)
            except ValueError:      # anderes Laufwerk
                drin = False
            if drin:
                raise Fehler(400, "Bitte einen Ordner außerhalb des Datenordners wählen, z. B. einen USB-Stick.")
            name = os.path.join(ziel, "Rechnungsversand-Sicherung-%s.zip" % datetime.datetime.now().strftime("%Y-%m-%d_%H%M"))
            with self.schloss:
                if self.lauf["aktiv"]:
                    raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
                tmp = name + ".tmp"
                try:
                    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
                        for wurzel, _ordner, dateien in os.walk(self.daten):
                            for d in dateien:
                                if d.startswith(".ordnerwahl-") or ".tmp-" in d or d == "zugang.dat":
                                    continue
                                voll = os.path.join(wurzel, d)
                                z.write(voll, os.path.relpath(voll, self.daten))
                    os.replace(tmp, name)
                except OSError as e:
                    try:
                        os.remove(tmp)
                    except OSError:
                        pass
                    raise Fehler(507, "Sicherung ging nicht (%s)" % (e.strerror or type(e).__name__)) from e
            self._zustand_setzen("letzte_sicherung", jetzt())
            return name
        finally:
            self.dialog_schloss.release()

    def _zustand(self) -> dict[str, Any]:
        try:
            with open(self.zustand_pfad, encoding="utf-8") as f:
                z = json.load(f)
            return z if isinstance(z, dict) else {}
        except (OSError, ValueError):
            return {}

    def _zustand_setzen(self, schluessel: str, wert: object) -> None:
        with self.schloss:
            z = self._zustand()
            z[schluessel] = wert
            try:
                atomar_schreiben(self.zustand_pfad, json.dumps(z).encode("utf-8"))
            except OSError:
                pass

    # ----- Automatische doppelte Sicherung -----

    def sicherung_ort(self) -> bool:
        """Zweiten Sicherungsort auswählen lassen. -> gewählt?"""
        if self.sicherer is None:
            raise Fehler(400, "Die automatische Sicherung ist hier nicht verfügbar.")
        if not self.dialog_schloss.acquire(blocking=False):
            raise Fehler(409, "Das Auswahlfenster ist schon offen (evtl. hinter diesem Fenster).")
        try:
            ziel = self._dialog("Zweiter Sicherungsort: einen Ordner auswählen")
            if not ziel:
                return False
            try:
                self.sicherer.ort2_setzen(ziel)
            except sicherungen.OrtFehler as ex:
                raise Fehler(400, str(ex)) from ex
            return True
        finally:
            self.dialog_schloss.release()

    def sicherung_jetzt(self) -> bool:
        if self.sicherer is None:
            raise Fehler(400, "Die automatische Sicherung ist hier nicht verfügbar.")
        if self.lauf["aktiv"]:
            raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
        return self.sicherer.sichern()

    # ----- Geführte Einrichtung -----

    EINRICHTUNG_SCHRITTE = 7

    def einrichtung_stand(self) -> dict[str, Any] | None:
        """None = keine geführte Einrichtung (Web). Sonst {"fertig", "schritt"}. Wer schon eingerichtet ist
        (Absender und Mailtext vorhanden, aber noch kein Eintrag: ältere Version), gilt als fertig."""
        if not self.gefuehrt:
            return None
        z = self._zustand().get("einrichtung")
        if not isinstance(z, dict):
            z = {"fertig": not self.einst_fehler and self.mailtext()["freigegeben"], "schritt": 0}
        schritt = z.get("schritt")
        if not isinstance(schritt, int) or isinstance(schritt, bool) or not 0 <= schritt < self.EINRICHTUNG_SCHRITTE:
            schritt = 0
        return {"fertig": z.get("fertig") is True, "schritt": schritt}

    def einrichtung_setzen(self, schritt: Any, fertig: Any) -> None:
        if not self.gefuehrt:
            raise Fehler(400, "Die Einrichtung ist hier nicht verfügbar.")
        if not isinstance(schritt, int) or isinstance(schritt, bool) or not 0 <= schritt < self.EINRICHTUNG_SCHRITTE \
                or not isinstance(fertig, bool):
            raise Fehler(400, "Angaben ungültig.")
        if fertig and (self.einst_fehler or not self.mailtext()["freigegeben"]):
            raise Fehler(400, "Es fehlen noch Angaben: Absender oder Mailtext.")
        self._zustand_setzen("einrichtung", {"schritt": schritt, "fertig": fertig})

    def ordner_waehlen(self) -> bool:
        if not self.dialog_schloss.acquire(blocking=False):
            raise Fehler(409, "Das Auswahlfenster ist schon offen (evtl. hinter dem Browser).")
        try:
            with self.schloss:
                if self.lauf["aktiv"]:
                    raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            pfad = self._dialog("Ordner mit den Rechnungen")
            if not pfad:
                return False
            pfad = os.path.abspath(pfad)
            if not os.path.isdir(pfad):
                raise Fehler(400, "Der gewählte Ordner ist nicht erreichbar.")
            with self.schloss:
                if self.lauf["aktiv"]:
                    raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
                liste = self._projekte()          # enthält den bisherigen Ordner: er bleibt als Projekt erhalten
                if not any(_pfad_gleich(p["pfad"], pfad) for p in liste):
                    if len(liste) >= MAX_PROJEKTE:
                        raise Fehler(400, "Es sind schon %d Projekte gemerkt. Bitte erst eines aus der Liste entfernen." % MAX_PROJEKTE)
                    liste.append({"name": self._freier_name(liste, os.path.basename(pfad.rstrip("\\/")) or pfad), "pfad": pfad})
                self._projekt_setzen(liste, pfad)
            return True
        finally:
            self.dialog_schloss.release()

    # ----- Projekte: mehrere Rechnungsordner, zwischen denen umgeschaltet wird -----

    def projekt_basis(self) -> str:
        """Hier legt „Neues Projekt“ die Ordner an: neben dem Datenordner, nicht darin (die Sicherung
        packt den Datenordner – Rechnungs-PDFs gehören dort nicht hinein)."""
        eltern, name = os.path.split(os.path.abspath(self.daten).rstrip("\\/"))
        return os.path.join(eltern, "Rechnungen" if name.lower() == "daten" else name + "-Rechnungen")

    def _projekte(self) -> list[dict[str, Any]]:
        """Gemerkte Projekte [{name, pfad}]. Der gerade benutzte Ordner gehört immer dazu."""
        roh = self._zustand().get("projekte")
        liste: list[dict[str, str]] = []
        for p in roh if isinstance(roh, list) else []:
            if not isinstance(p, dict):
                continue
            name, pfad = p.get("name"), p.get("pfad")
            if not (isinstance(name, str) and isinstance(pfad, str) and os.path.isabs(pfad)):
                continue
            if any(_pfad_gleich(x["pfad"], pfad) for x in liste):
                continue
            liste.append({"name": " ".join(name.split())[:60] or os.path.basename(pfad.rstrip("\\/")) or pfad, "pfad": pfad})
        if self.ordner and not any(_pfad_gleich(x["pfad"], self.ordner) for x in liste):
            liste.append({"name": self._freier_name(liste, os.path.basename(self.ordner.rstrip("\\/")) or self.ordner),
                          "pfad": self.ordner})
        return liste

    @staticmethod
    def _freier_name(liste: list[dict[str, Any]], wunsch: str) -> str:
        wunsch = " ".join(str(wunsch).split())[:54] or "Rechnungen"
        namen = {p["name"].lower() for p in liste}
        name, n = wunsch, 2
        while name.lower() in namen:
            name, n = "%s (%d)" % (wunsch, n), n + 1
        return name

    def _projekt_finden(self, liste: list[dict[str, Any]], pfad: Any) -> int:
        if isinstance(pfad, str) and pfad:
            for i, p in enumerate(liste):
                if _pfad_gleich(p["pfad"], pfad):
                    return i
        raise Fehler(404, "Dieses Projekt gibt es nicht mehr. Bitte das Fenster neu laden.")

    def _projekt_setzen(self, liste: list[dict[str, Any]], pfad: str) -> None:
        """Liste merken, auf pfad umschalten ('' = keiner) und neu einlesen. Nur unter self.schloss."""
        self.ordner = pfad
        self.ordner_hinweis = ""
        self._zustand_setzen("projekte", liste)
        self._zustand_setzen("ordner", pfad)
        try:
            self.einlesen()
        except Fehler as e:           # z. B. Ordner gerade nicht lesbar: sichtbar machen, nicht abbrechen
            self.rechnungen, self.intern = [], {}
            self.lese_fehler = e.text

    def _pdfs_kopieren(self, quelle: str, ziel: str) -> int:
        """Kopiert die PDFs aus quelle nach ziel. Überschreibt nie, löscht nie; die Originale bleiben liegen.
        Geht etwas schief, werden nur die in diesem Aufruf angelegten Kopien wieder entfernt. -> Anzahl"""
        try:
            namen = sorted(n for n in os.listdir(quelle)
                           if n.lower().endswith(".pdf") and not n.startswith((".", "~$"))
                           and os.path.isfile(os.path.join(quelle, n)))
        except OSError as e:
            raise Fehler(400, "Der bisherige Ordner ist nicht lesbar (%s). Steckt der Stick noch?" % (e.strerror or "Fehler")) from e
        if len(namen) > MAX_DATEIEN:
            raise Fehler(400, "Im bisherigen Ordner liegen mehr als %d PDFs." % MAX_DATEIEN)
        neu = []
        try:
            for n in namen:
                nach = os.path.join(ziel, n)
                if os.path.lexists(nach):
                    continue                      # liegt dort schon: nicht anfassen
                neu.append(nach)
                shutil.copy2(os.path.join(quelle, n), nach)
        except OSError as e:
            for nach in neu:
                try:
                    os.remove(nach)
                except OSError:
                    pass
            raise Fehler(500, "Die PDFs ließen sich nicht kopieren (%s). Es wurde nichts kopiert." % (e.strerror or type(e).__name__)) from e
        return len(neu)

    def projekt_anlegen(self, name: Any, mitnehmen: bool = False) -> str:
        """Neues Projekt: legt einen Ordner an und schaltet darauf um. mitnehmen=True kopiert die PDFs des
        bisherigen Ordners hinein (Kopie – der bisherige Ordner bleibt, wie er ist). -> Pfad"""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            name = projekt_name(name)
            if mitnehmen and not (self.ordner and os.path.isdir(self.ordner)):
                raise Fehler(400, "Es ist kein Ordner geladen, aus dem PDFs mitgenommen werden könnten.")
            liste = self._projekte()
            if len(liste) >= MAX_PROJEKTE:
                raise Fehler(400, "Es sind schon %d Projekte gemerkt. Bitte erst eines aus der Liste entfernen." % MAX_PROJEKTE)
            pfad = os.path.join(self.projekt_basis(), name)
            if any(p["name"].lower() == name.lower() or _pfad_gleich(p["pfad"], pfad) for p in liste):
                raise Fehler(400, "Ein Projekt mit diesem Namen gibt es schon.")
            try:
                os.makedirs(pfad, exist_ok=True)     # gibt es den Ordner schon, wird er übernommen (nichts gelöscht)
            except OSError as e:
                raise Fehler(500, "Der Ordner ließ sich nicht anlegen (%s)." % (e.strerror or type(e).__name__)) from e
            self.projekt_kopiert = self._pdfs_kopieren(self.ordner, pfad) if mitnehmen else 0
            liste.append({"name": name, "pfad": pfad})
            self._projekt_setzen(liste, pfad)
            return pfad

    def projekt_waehlen(self, pfad: Any) -> None:
        """Auf ein gemerktes Projekt umschalten. Nur Pfade aus der eigenen Liste – nie ein frei genannter."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            liste = self._projekte()
            p = liste[self._projekt_finden(liste, pfad)]
            if not os.path.isdir(p["pfad"]):
                raise Fehler(400, "Der Ordner von „%s“ ist gerade nicht erreichbar. Steckt der Stick?" % p["name"])
            self._projekt_setzen(liste, p["pfad"])

    def projekt_umbenennen(self, pfad: Any, name: Any) -> None:
        """Ändert nur den Namen in der Liste, nicht den Ordner auf der Festplatte."""
        with self.schloss:
            name = projekt_name(name)
            liste = self._projekte()
            i = self._projekt_finden(liste, pfad)
            if any(p["name"].lower() == name.lower() for j, p in enumerate(liste) if j != i):
                raise Fehler(400, "Ein Projekt mit diesem Namen gibt es schon.")
            liste[i]["name"] = name
            self._zustand_setzen("projekte", liste)

    def projekt_entfernen(self, pfad: Any) -> None:
        """Nimmt das Projekt aus der Liste. Der Ordner und seine PDFs bleiben unberührt."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            liste = self._projekte()
            i = self._projekt_finden(liste, pfad)
            aktiv = bool(self.ordner) and _pfad_gleich(liste[i]["pfad"], self.ordner)
            del liste[i]
            if aktiv:
                self._projekt_setzen(liste, "")
            else:
                self._zustand_setzen("projekte", liste)

    def _dateien(self) -> list[str]:
        try:
            namen = sorted(os.listdir(self.ordner), key=lambda n: n.lower())
        except OSError as e:
            raise Fehler(400, "Ordner nicht lesbar (%s). Steckt der Stick noch?" % (e.strerror or "Fehler")) from e
        pdfs = [n for n in namen if n.lower().endswith(".pdf") and not n.startswith((".", "~$"))]
        if len(pdfs) > MAX_DATEIEN:
            raise Fehler(400, "Im Ordner liegen mehr als %d PDFs. Bitte je Monat einen Ordner." % MAX_DATEIEN)
        return pdfs

    def _bewerte(self, name: str, erg: dict[str, Any], kunden: dict[str, dict[str, Any]],
                 staende: versand.Staende) -> tuple[dict[str, Any], dict[str, Any]]:
        """Leser-Ergebnis + Kundentabelle + Protokoll -> (öffentlich, intern)."""
        fehler, hinweise = list(erg["fehler"]), list(erg["hinweise"])
        kunde = kunden.get(erg["kundennummer"]) if erg["kundennummer"] else None
        lesbar = not fehler
        if lesbar:
            if kunde is None:
                fehler.append("Kundennummer %s ist noch nicht in der Kundenliste" % erg["kundennummer"])
            elif not kunde["versand"]:
                fehler.append("Bei Kunde %s ist „Rechnung per Mail senden“ ausgeschaltet" % kunde["nr"])
            else:
                # Schutz vor dem falschen Empfänger: Der Name aus der Kundenliste muss auf der Rechnung stehen.
                # Ganze Wörter vergleichen, nicht Wortteile: "Meyer" passt sonst auch zu "Obermeyer".
                worte = name_worte(kunde["name"])
                auf_rechnung = set(re.split(r"[^0-9a-z]+", _name_normal(
                    " ".join(erg["empfaenger"] or [erg.get("kopftext", "")]))))
                if not worte:
                    fehler.append("Bei Kunde %s fehlt der Name in der Kundenliste. Er wird gebraucht, um zu prüfen, "
                                  "ob die Rechnung wirklich zu diesem Kunden gehört." % kunde["nr"])
                elif not all(w in auf_rechnung for w in worte):
                    fehler.append("Name in der Kundenliste (%s) passt nicht zur Rechnung (%s). Bitte Kundennummer und "
                                  "Name prüfen – sonst ginge die Rechnung womöglich an den falschen Kunden."
                                  % (kunde["name"], ", ".join(erg["empfaenger"])[:80] or "kein Name gefunden"))
            if kunde and kunde["versand"]:
                for m in kunde["mails"]:
                    t = kundentabelle.tippfehler(m)
                    if t:
                        hinweise.append("E-Mail-Adresse %s: %s" % (m, t))
            hinweise.extend(plausibel(erg))
        # E-Rechnung: vorhandene prüfen oder eigene erzeugen
        er = {"art": "", "profil": "", "hinweise": []}
        xml_neu = None
        ohne_moeglich = ohne = null_offen = False
        ohne_grund = ""
        if (lesbar and kunde and kunde.get("erechnung") is False
                and (self.einst["erechnung"] or erg.get("xml_vorhanden"))):
            # In der Kundenliste ausgeschaltet (z. B. Privatkunde, Lotto, Eigenverbrauch): normale PDF.
            ohne, ohne_grund = True, "kunde"
            er = {"art": "ohne", "profil": "", "hinweise": []}
            hinweise.append("geht OHNE E-Rechnung als normale PDF raus (beim Kunden ausgeschaltet)")
        elif lesbar and self.einst["erechnung"]:
            try:
                xml_neu, er, f_er = self._erechnung(erg, kunde)
            except Exception as ex:  # noqa: BLE001 (fremde PDF: Fehler sperrt die Rechnung, nicht den Dienst)
                f_er = ["E-Rechnung: interner Fehler (%s)" % type(ex).__name__]
            if f_er and not fehler:
                # Einziger Grund der Sperre ist die E-Rechnung -> "Optionen…" anbieten
                ohne_moeglich = True
                d = erg.get("details") or {}
                null_offen = any((d.get("raten") or {}).get(t) == 0 for t in (d.get("mwst") or {}))
                a = self._ohne.get(erg["sha256"])
                if a:     # ausdrücklich bestätigte Ausnahme: diese PDF geht ohne E-Rechnung raus
                    ohne, xml_neu, ohne_grund = True, None, "ausnahme"
                    er = {"art": "ohne", "profil": "", "hinweise": []}
                    hinweise.append("geht OHNE E-Rechnung als normale PDF raus (Ausnahme, bestätigt %s). Grund: %s"
                                    % (str(a.get("zeit", ""))[:16], "; ".join(f_er)[:300]))
                    f_er = []
            fehler.extend(f_er)
            hinweise.extend("E-Rechnung: " + h for h in er["hinweise"])
        erg.pop("_xml", None)      # geprüft: die (evtl. große) XML nicht im Speicher halten
        prot_status, prot_zeile = "", None
        if erg["sha256"]:
            try:
                prot_status, prot_zeile = self.protokoll.stand_von(
                    erg["rechnungsnummer"], erg["datum"], erg["sha256"], staende)
            except RuntimeError as ex:
                fehler.append(str(ex))
        if fehler:
            status = "klaeren"
        elif prot_status in versand.BLOCKIERT:
            status = prot_status
        else:
            status = "bereit"
            if prot_status == "fehlgeschlagen" and prot_zeile:
                hinweise.append("letzter Versuch am %s fehlgeschlagen: %s"
                                % (prot_zeile["zeit"], prot_zeile["meldung"] or "ohne Meldung"))
        # In der Kennung steckt auch, an wen es geht und mit welchen Einstellungen. Ändern sich Kundentabelle,
        # Absender, Kopie-Adressen oder E-Rechnungs-Einstellungen, wird die Kennung eines alten Browser-Tabs
        # ungültig (409) und niemand sendet etwas, das er so nicht gesehen hat.
        zuordnung = json.dumps(kunde, sort_keys=True, ensure_ascii=True) if kunde else ""
        e = self.einst
        stand = json.dumps([e["name"], e["adresse"], e["kopie"], e.get("kopie_an"), e["erechnung"], e["kasse_ersetzen"],
                            e["ust_id"], e["null_kategorie"], e["null_grund"], e["handelsregister"]],
                           ensure_ascii=True)
        kennung = hashlib.sha256((name + "\0" + erg["sha256"] + "\0" + zuordnung + "\0" + stand)
                                 .encode("utf-8", "surrogatepass")).hexdigest()[:16]
        zeitraum = ("%s bis %s" % (erg["von"], erg["bis"])) if erg["von"] else ""
        oeffentlich = {
            "id": kennung, "datei": name, "status": status, "lesbar": lesbar,
            "rechnungsnummer": erg["rechnungsnummer_anzeige"], "kundennummer": erg["kundennummer"],
            "datum": erg["datum"], "zeitraum": zeitraum, "betrag": erg["betrag"],
            "auf_rechnung": erg["empfaenger"][:4], "seiten": erg["seiten"],
            "kundenname": kunde["name"] if kunde else "", "anrede": kunde["anrede"] if kunde else "",
            "mails": kunde["mails"] if kunde and kunde["versand"] else [],
            "fehler": fehler, "hinweise": hinweise,
            "protokoll": ({"zeit": prot_zeile["zeit"], "status": prot_zeile["status"],
                           "meldung": prot_zeile["meldung"], "empfaenger": prot_zeile["empfaenger"]}
                          if prot_zeile else None),
            "erechnung": {"art": er["art"], "profil": er["profil"]},
            "angepasst": bool(erg["sha256"]) and erg["sha256"] in self._anp,
            "ohne_moeglich": ohne_moeglich and not ohne and status == "klaeren",
            "null_offen": null_offen and not ohne,
            "ohne_erechnung": ohne,
            "ohne_grund": ohne_grund,
            # Kunde bekommt die Rechnung auf Papier („Rechnung per Mail senden“ aus): kein Problem, das zu klären
            # wäre. Der Status bleibt "klaeren" – damit bleibt jede Sperre gegen das Senden unverändert wirksam;
            # die Oberfläche zeigt diese Rechnungen nur in einem eigenen Bereich „Wird ausgedruckt“.
            "druck": bool(lesbar and kunde and not kunde["versand"]),
        }
        return oeffentlich, {"name": name, "erg": erg, "kunde": kunde, "status": status, "lesbar": lesbar,
                             "xml_neu": xml_neu, "ohne_er": ohne, "ohne_grund": ohne_grund}

    def _null_optionen(self) -> dict[str, str]:
        e = self.einst
        return {"null_grund": e["null_grund"], "null_kategorie": e["null_kategorie"],
                "handelsregister": e["handelsregister"]}

    def _erechnung(self, erg: dict[str, Any],
                   kunde: dict[str, Any] | None) -> tuple[bytes | None, dict[str, Any], list[str]]:
        """-> (xml_zum_einbetten oder None, {"art","profil","hinweise"}, fehler)."""
        er = {"art": "", "profil": "", "hinweise": []}
        if erg.get("xml_vorhanden"):
            if erg.get("_xml"):
                f, h, profil = erechnung.pruefe_vorhandene(erg["_xml"], erg)
            else:
                f, h, profil = ["eingebettete E-Rechnung ist nicht lesbar oder zu groß"], [], ""
            er["profil"] = profil
            if not f and not (h and self.einst["kasse_ersetzen"]):
                er["art"], er["hinweise"] = "vorhanden", h
                return None, er, []
            if self.einst["kasse_ersetzen"] and erg.get("details"):
                h2: list[str] = []
                xml, f2 = erechnung.erzeuge(erg, kunde, self.einst["adresse"], self.einst["ust_id"], h2,
                                            **self._null_optionen())
                if xml:
                    er.update(art="ersetzt", profil="EN 16931",
                              hinweise=["die E-Rechnung der Kasse hatte Fehler und wird durch eine eigene ersetzt"] + h2)
                    return xml, er, []
                return None, er, ["E-Rechnung der Kasse fehlerhaft, eigene nicht möglich: " + "; ".join(f + f2)]
            if f:
                return None, er, ["E-Rechnung der Kasse fehlerhaft: " + "; ".join(f)]
            if h and self.einst["kasse_ersetzen"]:
                # "Ersetzen" ist an und die E-Rechnung der Kasse hat bekannte Mängel, aber die PDF ließ sich nicht
                # vollständig lesen: dann NICHT stillschweigend doch die mangelhafte der Kasse verschicken.
                return None, er, ["E-Rechnung der Kasse hat Mängel (%s), eine eigene ließ sich nicht bauen, weil die "
                                  "Rechnungsseite der PDF nicht vollständig lesbar ist" % "; ".join(h)[:300]]
            er["art"], er["hinweise"] = "vorhanden", h
            return None, er, []
        h = []
        xml, f = erechnung.erzeuge(erg, kunde, self.einst["adresse"], self.einst["ust_id"], h,
                                   **self._null_optionen())
        if xml:
            er.update(art="erzeugt", profil="EN 16931", hinweise=h)
            return xml, er, []
        return None, er, ["Keine E-Rechnung möglich: " + "; ".join(f)]

    def einlesen(self) -> None:
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            self._einlesen()

    def _einlesen(self) -> None:
        self.lese_fehler = ""
        self._anp = self._anpassungen()
        self._ohne = self._ausnahmen_ohne()
        kunden = self._kunden_neu()
        self.rechnungen, self.intern = [], {}
        self.eingelesen = jetzt()
        if not self.ordner:
            return
        ergebnisse = [(n, rechnung_lesen.lies_rechnung(os.path.join(self.ordner, n))) for n in self._dateien()]
        je_nummer: dict[Any, Any] = {}
        for n, erg in ergebnisse:
            if erg["rechnungsnummer"] and erg["datum"]:
                je_nummer.setdefault((erg["rechnungsnummer"], erg["datum"]), []).append(n)
        for n, erg in ergebnisse:
            andere = [x for x in je_nummer.get((erg["rechnungsnummer"], erg["datum"]), []) if x != n]
            if andere:
                erg["fehler"].append("dieselbe Rechnungsnummer steht auch in: %s" % ", ".join(andere)[:160])
        staende = self.protokoll.staende()
        archiv = self._archiv_dateien()
        for n, erg in ergebnisse:
            o, i = self._bewerte(n, erg, kunden, staende)
            if o["status"] == "bereit" and self._im_archiv(n, erg, archiv):
                # Das Protokoll weiß nichts davon, die Kopie der gesendeten PDF ist aber da (ältere Sicherung
                # zurückgespielt): nicht noch einmal senden, außer jemand hakt es ausdrücklich an.
                o["status"] = i["status"] = "unklar"
                i["nur_archiv"] = True
                o["hinweise"].append("liegt schon im Archiv der gesendeten Rechnungen, fehlt aber im Verlauf "
                                     "(ältere Sicherung zurückgespielt?). Ging vermutlich schon raus.")
            self.rechnungen.append(o)
            self.intern[o["id"]] = i
        self.ordner_hinweis = self._ordner_pruefen()

    def _ordner_pruefen(self) -> str:
        """Typischer Bedienfehler: falscher Ordner (USB-Stick-Hauptordner, Downloads, Desktop)."""
        if not self.rechnungen:
            unter = []
            try:
                for d in sorted(os.listdir(self.ordner))[:200]:
                    p = os.path.join(self.ordner, d)
                    if os.path.isdir(p) and not d.startswith((".", "$")):
                        try:
                            if any(x.lower().endswith(".pdf") for x in os.listdir(p)[:2000]):
                                unter.append(d)
                        except OSError:
                            pass
            except OSError:
                return ""
            if unter:
                return ("In diesem Ordner liegen keine PDFs – aber in den Unterordnern %s. Bitte den passenden "
                        "Unterordner auswählen." % ", ".join("„%s“" % u for u in unter[:5]))
            return ("In diesem Ordner liegen noch keine PDF-Dateien. Rechnungen hineinlegen und auf „Neu einlesen“ "
                    "klicken – oder ein anderes Projekt wählen.")
        rechnungen = [r for r in self.rechnungen if r["rechnungsnummer"]]
        if not rechnungen:
            return "Keine der PDFs in diesem Ordner sieht wie eine Rechnung aus. Richtiger Ordner?"
        if len(rechnungen) * 2 < len(self.rechnungen) and len(self.rechnungen) >= 6:
            return ("Nur %d von %d PDFs sind Rechnungen. Ist das der richtige Ordner (z. B. nicht der ganze "
                    "USB-Stick oder Downloads)?" % (len(rechnungen), len(self.rechnungen)))
        return ""

    # ----- Zugang zum Postfach -----

    def _zugang(self) -> dict[str, Any] | None:
        """Gespeicherte Anmeldung (nur Google/Microsoft) oder None.
        Seit 1.11.3 wird kein Passwort mehr gespeichert: Ein Passwort, das eine ältere Version gemerkt hat,
        wird hier gelöscht und nie benutzt."""
        z = self.tresor.lies()
        if z and z.get("art") == "passwort":
            try:
                self.tresor.loeschen()
            except OSError:
                pass
            return None
        return z

    def _zugang_da(self) -> bool:
        """Gibt es einen gespeicherten Zugang? (Web-Version überschreibt: Microsoft-Anmeldung der Sitzung)"""
        return bool(self._zugang())

    def _sender(self, passwort: str) -> Mailweg:
        """Sender mit dem passenden Zugang: eingetipptes Passwort oder Anmeldung mit Google/Microsoft."""
        e = self.einst
        if passwort:
            return versand.Sender(e["server"], e["port"], e["sicherheit"], e["benutzer"], passwort)
        z = self._zugang()
        if not z:
            raise versand.AnmeldeFehler("Bitte das Passwort eintippen.")
        if z.get("konto", "").lower() != e["adresse"].lower():
            # Gespeicherter Zugang gehört zu einer anderen Adresse: nie für ein fremdes Konto benutzen.
            raise versand.AnmeldeFehler("Die gespeicherte Anmeldung passt nicht zur Absender-Adresse. Bitte neu anmelden.")
        if z.get("bindung") != zugangs_bindung(z["art"], e):
            # Mailserver oder Port wurden seit der Anmeldung geändert (oder Zugang aus älterer Version):
            # das gespeicherte Geheimnis nie an einen anderen Server schicken.
            raise versand.AnmeldeFehler("Der Mailserver wurde seit der Anmeldung geändert. "
                                        "Bitte unter Einstellungen neu anmelden.")
        try:
            token, neu = zugang.zugriffs_token(z["art"], self.oauth_konfig, z["geheim"])
        except zugang.ZugangsFehler as ex:
            raise versand.AnmeldeFehler("%s Bitte unter Einstellungen neu anmelden." % ex) from ex
        if neu != z["geheim"]:
            self.tresor.schreibe(z["art"], z["konto"], neu, z.get("bindung"))
        if z["art"] == "google":
            return versand.GmailSender(z["konto"], token)
        return versand.Sender(e["server"], e["port"], e["sicherheit"], z["konto"], None, oauth_token=token)

    def anmeldung_starten(self, anbieter: Any) -> None:
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            if self.anmeldung and self.anmeldung.stand()["zustand"] == "wartet":
                raise Fehler(409, "Eine Anmeldung läuft schon. Bitte im Browser abschließen.")
            try:
                self.anmeldung = zugang.Anmeldung(anbieter, self.oauth_konfig, webbrowser.open)
            except zugang.ZugangsFehler as ex:
                raise Fehler(400, str(ex)) from ex
        self.anmeldung.starten()

    def _anmeldung_uebernehmen(self) -> None:
        """Aufgerufen aus stand(): ist ein Browser-Login fertig, Zugang speichern und Absender setzen."""
        a = self.anmeldung
        if not a or self.lauf["aktiv"]:
            return
        st = a.stand()
        if st["zustand"] != "fertig" or not a.ergebnis:
            return
        erg, self.anmeldung = a.ergebnis, None
        if not kundentabelle.mail_ok(erg.get("konto", "")):
            self.anmeldung_meldung = "Der Anbieter hat keine gültige E-Mail-Adresse geliefert. Anmeldung verworfen."
            return
        server, port, sicherheit = zugang.ANBIETER[st["anbieter"]]["smtp"]
        self.tresor.schreibe(st["anbieter"], erg["konto"], erg["refresh"],
                             zugangs_bindung(st["anbieter"], {"server": server, "port": port, "benutzer": ""}))
        e = self.einst
        inhalt = einst_text_aus(e, adresse=erg["konto"], server=server, port=port, sicherheit=sicherheit, benutzer="")
        atomar_schreiben(self.einst_pfad, inhalt.replace("\n", "\r\n").encode("utf-8"))
        self.einst, self.einst_fehler = lies_einstellungen(self.einst_pfad)
        self.anmeldung_meldung = "Angemeldet mit %s als %s." % (zugang.ANBIETER[st["anbieter"]]["name"], erg["konto"])

    def abmelden(self) -> None:
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            self.tresor.loeschen()
            self.anmeldung = None

    # ----- Problem melden -----

    def problem_melden(self, text: Any, kontakt: Any, technik: Any, passwort: Any) -> None:
        if not SUPPORT_ADRESSE:
            raise Fehler(400, "Für diese Installation ist keine Support-Adresse eingerichtet. Bitte die technischen "
                              "Infos (Hilfe → „Technische Infos kopieren“) an Ihren Ansprechpartner schicken.")
        if not isinstance(text, str) or not text.strip() or len(text) > 5000:
            raise Fehler(400, "Bitte kurz beschreiben, was passiert ist (höchstens 5000 Zeichen).")
        kontakt = kontakt.strip() if isinstance(kontakt, str) else ""
        if kontakt and not kundentabelle.mail_ok(kontakt):
            raise Fehler(400, "Die Rückruf-Adresse stimmt nicht.")
        if time.time() - self.letzte_meldung < 60:
            raise Fehler(429, "Bitte eine Minute warten, bevor Sie noch eine Meldung schicken.")
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            if self.einst_fehler:
                raise Fehler(400, "Erst Absender und Mailserver eintragen – oder den Text kopieren und selbst schicken.")
            e = dict(self.einst)
        anhang = self.technik_text().encode("utf-8") if technik is True else None
        inhalt = "%s\n\n--\nRückmeldung an: %s\nFirma: %s\nVersion: %s\n" % (text.strip(), kontakt or e["adresse"], e["name"], VERSION)
        from email.message import EmailMessage
        msg = EmailMessage()
        msg["From"] = '"%s" <%s>' % (e["name"].replace('"', ""), e["adresse"])
        msg["To"] = SUPPORT_ADRESSE
        if kontakt or e["adresse"]:
            msg["Reply-To"] = kontakt or e["adresse"]
        msg["Subject"] = "Rechnungsversand %s: Problem gemeldet von %s" % (VERSION, e["name"][:60])
        msg.set_content(inhalt)
        if anhang:
            msg.add_attachment(anhang, maintype="text", subtype="plain", filename="technische-infos.txt")
        try:
            s = self._sender(passwort if isinstance(passwort, str) else "")
            s.verbinden()
            status, meldung = s.senden(msg, e["adresse"], [SUPPORT_ADRESSE], [SUPPORT_ADRESSE])
            s.schliessen()
        except (versand.AnmeldeFehler, versand.VerbindungsFehler) as ex:
            raise Fehler(400, str(ex)) from ex
        if status != "gesendet":
            raise Fehler(502, "Meldung ging nicht raus: %s" % (meldung or status))
        self.letzte_meldung = time.time()

    def technik_text(self) -> str:
        """Technische Infos für den Support – ohne Kundendaten, ohne Passwort."""
        import platform
        e = self.einst
        z = self.tresor.info()
        zeilen = ["Version: %s" % VERSION, "Windows: %s" % platform.platform(), "Python: %s" % sys.version.split()[0],
                  "Mailserver: %s:%s (%s)" % (e["server"], e["port"], e["sicherheit"]),
                  "Anmeldung: %s" % (z["art"] or "Passwort je Versand"),
                  "E-Rechnung: Pflicht=%s, Kasse ersetzen=%s" % (e["erechnung"], e["kasse_ersetzen"]),
                  "Einstellungsprobleme: %s" % ("; ".join(self.einst_fehler) or "keine"),
                  "Kunden: %d gültig, %d Probleme" % (self.kunden_anzahl, len(self.kunden_probleme)),
                  "Rechnungen im Ordner: %d (%s, ausdrucken=%d)" % (len(self.rechnungen), ", ".join(
                      "%s=%d" % (s, sum(1 for r in self.rechnungen if r["status"] == s and not r.get("druck")))
                      for s in ("bereit", "klaeren", "gesendet", "unklar")),
                      sum(1 for r in self.rechnungen if r.get("druck"))),
                  "Letzter Lauf: %s %s" % (self.lauf.get("ende", ""), self.lauf.get("fehler", "")),
                  "", "--- fehlerprotokoll.txt (Ende) ---"]
        try:
            with open(os.path.join(self.daten, "fehlerprotokoll.txt"), encoding="utf-8", errors="replace") as f:
                f.seek(0, 2)
                f.seek(max(0, f.tell() - 20000))
                zeilen.append(f.read())
        except OSError:
            zeilen.append("(keins)")
        text = "\n".join(zeilen)
        # Persönliche Pfade (Windows-Benutzername, Ordnernamen) unkenntlich machen
        for pfad, ersatz in ((self.daten, "<Datenordner>"), (self.ordner, "<Rechnungsordner>"), (os.path.expanduser("~"), "<Benutzer>")):
            if pfad:
                text = text.replace(pfad, ersatz).replace(pfad.replace("\\", "\\\\"), ersatz)
        return text

    # ----- Senden -----

    def senden_starten(self, ids: Any, erneut: Any, passwort: Any, test: Any) -> None:
        with self.schloss:
            if self.beendet:
                raise Fehler(409, "Das Programm wird gerade beendet. Bitte neu starten.")
            if self.lauf["aktiv"]:
                raise Fehler(409, "Es läuft schon ein Versand.")
            if self.einst_fehler:
                raise Fehler(400, "Erst die Einstellungen in Ordnung bringen: " + self.einst_fehler[0])
            if not isinstance(passwort, str) or len(passwort) > MAX_PASSWORT:
                raise Fehler(400, "Passwort ungültig.")
            if not passwort and not self._zugang_da():
                raise Fehler(400, "Bitte das Mail-Passwort eintippen (oder unter Einstellungen anmelden).")
            if (not isinstance(ids, list) or not ids or len(ids) > MAX_DATEIEN
                    or not all(isinstance(i, str) for i in ids) or len(set(ids)) != len(ids)
                    or not isinstance(erneut, list) or not all(isinstance(i, str) for i in erneut)):
                raise Fehler(400, "Auswahl ungültig. Bitte neu einlesen.")
            text = self.mailtext()
            if test:
                if len(ids) != 1:
                    raise Fehler(400, "Die Testmail geht mit genau einer Rechnung.")
            elif not text["freigegeben"]:
                raise Fehler(400, "Der Mailtext ist noch nicht gespeichert. Bitte erst unter Mailtext prüfen und speichern.")
            for i in ids:
                r = self.intern.get(i)
                if r is None:
                    raise Fehler(409, "Die Liste ist nicht mehr aktuell. Bitte neu einlesen.")
                if test:
                    if not r["lesbar"]:
                        raise Fehler(400, "Diese Rechnung ist nicht lesbar und taugt nicht für die Testmail.")
                elif r["status"] == "klaeren":
                    raise Fehler(400, "%s steht unter Klären und wird nicht gesendet." % r["name"])
                # Ob eine Rechnung schon raus ist, entscheidet allein _lauf am frischen Protokoll.
            if not test:
                # Bedienfehler: Protokoll gelöscht/verschoben, aber es wurde schon versendet -> sonst ginge alles doppelt raus
                if not os.path.exists(self.protokoll.pfad) and self._archiv_hat_dateien():
                    raise Fehler(409, "Das Versandprotokoll (versandprotokoll.csv) fehlt, obwohl schon Rechnungen versendet "
                                      "wurden (siehe Archiv). Damit nichts doppelt rausgeht, ist der Versand gesperrt. "
                                      "Bitte die Datei aus dem Papierkorb oder einer Sicherung zurückholen.")
                grund = self.protokoll.pruefe_schreibbar()
                if grund:
                    raise Fehler(409, grund)
                anderer = self._sperre_anderer_pc()
                if anderer:
                    raise Fehler(409, "Auf dem PC „%s“ läuft gerade ein Versand mit denselben Daten (z. B. über OneDrive "
                                      "geteilt). Bitte dort abwarten – sonst könnten Rechnungen doppelt rausgehen." % anderer)
                self._sperre_setzen()
            self.abbruch.clear()
            self.lauf = {"aktiv": True, "test": bool(test), "gesamt": len(ids), "erledigt": 0,
                         "ergebnisse": [], "fehler": "", "ende": "", "pause_bis": 0}
            auftrag = [(i, self.intern[i]) for i in ids]
            ordner = self.ordner
            anpassungen = self._anpassungen()     # Stand beim Klick auf Senden = Stand der Vorschau
        threading.Thread(target=self._lauf, daemon=True,
                         args=(auftrag, set(erneut), passwort, bool(test), text, ordner, anpassungen)).start()

    def _archiv_dateien(self) -> list[tuple[str, str]]:
        """-> [(Dateiname ohne .pdf in Kleinschrift, Pfad)] aller archivierten PDFs."""
        return [(os.path.splitext(d)[0].lower(), os.path.join(w, d))
                for w, _o, dateien in os.walk(os.path.join(self.daten, "archiv"))
                for d in dateien if d.lower().endswith(".pdf")]

    @staticmethod
    def _im_archiv(name: str, erg: dict[str, Any], archiv: list[tuple[str, str]]) -> bool:
        """Liegt genau diese Rechnung (Nummer und Datum) schon als gesendete Kopie im Archiv?"""
        stamm = archiv_stamm(name).lower()
        for s, pfad in archiv:
            if s == stamm or s.startswith(stamm + "_"):
                alt = rechnung_lesen.lies_rechnung(pfad)
                if (alt["rechnungsnummer"], alt["datum"]) == (erg["rechnungsnummer"], erg["datum"]):
                    return True
        return False

    def _archiv_hat_dateien(self) -> bool:
        for _w, _o, dateien in os.walk(os.path.join(self.daten, "archiv")):
            if any(d.lower().endswith(".pdf") for d in dateien):
                return True
        return False

    def _sperre_pfad(self) -> str:
        return os.path.join(self.daten, "versand-laeuft.json")

    def _sperre_anderer_pc(self) -> str:
        """Name des anderen PCs, wenn dort gerade (letzte 2 Stunden) ein Versand mit diesem Datenordner läuft."""
        try:
            with open(self._sperre_pfad(), encoding="utf-8") as f:
                s = json.load(f)
            if s.get("pc") != socket.gethostname() and time.time() - float(s.get("zeit", 0)) < 7200:
                return str(s.get("pc"))[:60]
        except (OSError, ValueError, TypeError, AttributeError):
            pass
        return ""

    def _sperre_setzen(self) -> None:
        try:
            atomar_schreiben(self._sperre_pfad(), json.dumps({"pc": socket.gethostname(), "zeit": time.time()}).encode("utf-8"))
        except OSError:
            pass

    def _sperre_loesen(self) -> None:
        try:
            os.remove(self._sperre_pfad())
        except OSError:
            pass

    def _melde(self, name: str, status: str, meldung: str, empfaenger: str = "", mit_er: bool | None = None) -> None:
        """mit_er: enthielt die tatsächlich gesendete PDF eine E-Rechnung? (None = nicht gesendet/unbekannt)"""
        with self.schloss:
            self.lauf["ergebnisse"].append({"datei": name, "status": status, "meldung": meldung,
                                           "empfaenger": empfaenger, "mit_erechnung": mit_er})
            self.lauf["erledigt"] += 1

    def _paket_pause(self, sender: Mailweg, minuten: float) -> str:
        """Schonender Versand: lange Pause zwischen zwei Päckchen. -> Fehlertext oder ''.
        Die Verbindung wird vorher geschlossen: Eine im Leerlauf gekappte Verbindung sähe beim nächsten
        Senden wie ein unklarer Ausgang aus. Abbrechen weckt die Pause sofort."""
        sender.schliessen()
        self._sperre_setzen()           # Sperre für andere PCs frisch halten (gilt 2 Stunden)
        dauer = minuten * 60
        with self.schloss:
            self.lauf["pause_bis"] = time.time() + dauer
        kopie = None
        if self.sicherer:               # schon unterwegs sichern: geht der PC jetzt kaputt, ist der Versand bis hier belegt
            kopie = threading.Thread(target=self.sicherer.sichern, args=(True,), daemon=True)
            kopie.start()
        abgebrochen = self.abbruch.wait(dauer)
        if kopie:
            kopie.join(60)
        with self.schloss:
            self.lauf["pause_bis"] = 0
        if not abgebrochen:             # bei Abbruch beendet der Lauf sich gleich selbst
            try:
                sender.verbinden()
            except (versand.AnmeldeFehler, versand.VerbindungsFehler) as ex:
                return str(ex)
        return ""

    def _lauf(self, auftrag: list[tuple[str, dict[str, Any]]], erneut: set[str], passwort: str, test: bool,
              text: dict[str, str], ordner: str, anpassungen: dict[str, Any] | None = None) -> None:
        """Hintergrundfaden eines Versands. Endet immer in _lauf_beenden, egal was unterwegs passiert."""
        wach_halten(True)
        einst = self.einst
        sender = None
        schluss = ""
        try:
            try:
                sender = self._sender(passwort)
                del passwort
                sender.verbinden()
            except (versand.AnmeldeFehler, versand.VerbindungsFehler) as ex:
                schluss = str(ex)
                return
            lauf = Versandlauf(sender, einst, ordner, text, anpassungen or {}, erneut, test)
            for i, (kennung, r) in enumerate(auftrag):
                self._pause_vor_mail(lauf, erste=i == 0)
                try:
                    self._sende_rechnung(lauf, kennung, r)
                except Auslassen as ex:
                    self._melde(r["name"], "ausgelassen", str(ex))
        except Anhalten as ex:
            schluss = str(ex)
        except Exception as ex:  # noqa: BLE001 (der Lauf muss sichtbar enden)
            schluss = "Unerwarteter Fehler (%s). Versand angehalten." % type(ex).__name__
            try:   # Stelle festhalten (ohne Variablen, also ohne Passwort)
                import traceback
                with open(os.path.join(self.daten, "fehlerprotokoll.txt"), "a", encoding="utf-8") as f:
                    f.write("%s Version %s\n%s\n" % (jetzt(), VERSION, traceback.format_exc()))
            except OSError:
                pass    # die Meldung selbst steht trotzdem in der Oberfläche
        finally:
            self._lauf_beenden(sender, test, schluss)

    def _lauf_beenden(self, sender: Mailweg | None, test: bool, schluss: str) -> None:
        wach_halten(False)
        if sender:
            sender.schliessen()
        if not test:
            self._sperre_loesen()
        with self.schloss:
            # Erst neu einlesen, DANN "fertig" melden – so sieht niemand eine halb aufgebaute Liste.
            try:
                self._einlesen()
            except Fehler as ex:
                self.lese_fehler = ex.text
            except Exception as ex:  # noqa: BLE001 (der Lauf muss sichtbar enden)
                self.lese_fehler = "Neu einlesen nach dem Versand ging nicht (%s)" % type(ex).__name__
            self.lauf["fehler"] = schluss
            self.lauf["ende"] = jetzt()
            self.lauf["aktiv"] = False
        if self.sicherer:
            self.sicherer.anstossen()      # nach jedem Versand sofort doppelt sichern

    def _pause_vor_mail(self, lauf: Versandlauf, erste: bool) -> None:
        e = lauf.einst
        if not lauf.test and e["paket"] and lauf.im_paket >= e["paket"]:
            lauf.im_paket = 0
            fehler = self._paket_pause(lauf.sender, e["paket_pause"])
            if fehler:
                raise Anhalten("%s Der Rest wurde nicht gesendet." % fehler)
        elif not erste and e["pause"] > 0:
            self.abbruch.wait(e["pause"])   # Abbrechen weckt die Pause sofort
        self._abbruch_pruefen()             # nach der Pause prüfen, nicht davor

    def _abbruch_pruefen(self) -> None:
        if self.abbruch.is_set():
            raise Anhalten("Abgebrochen. Der Rest wurde nicht gesendet.")

    def _sende_rechnung(self, lauf: Versandlauf, kennung: Any, r: dict[str, Any]) -> None:
        """Eine Rechnung: frisch prüfen, "begonnen" ins Protokoll, senden, Ausgang ins Protokoll, archivieren."""
        name, alt, e = r["name"], r["erg"], lauf.einst
        anhang = self._anhang_frisch(lauf, r)
        kunde, empfaenger, alle = self._empfaenger_frisch(lauf, kennung, r)
        msg = self._mail_fuer(lauf, r, kunde, empfaenger, anhang)
        zeile = dict(rechnungsnummer=alt["rechnungsnummer"], rechnungsdatum=alt["datum"],
                     kundennummer=alt["kundennummer"], kundenname=kunde["name"],
                     empfaenger=", ".join(empfaenger), betrag=alt["betrag"], datei=name,
                     sha256=alt["sha256"])
        self._abbruch_pruefen()             # letzter Blick, bevor wirklich etwas rausgeht
        if not lauf.test:
            try:
                self.protokoll.schreibe(status="begonnen", meldung="", **zeile)
            except OSError as ex:
                raise Anhalten("Das Versandprotokoll lässt sich nicht schreiben. Versand angehalten, "
                               "bevor %s rausging." % name) from ex
        status, meldung = lauf.sender.senden(msg, e["adresse"], alle, empfaenger)
        lauf.im_paket += 1
        if r.get("ohne_er") and status == "gesendet":     # im Protokoll festhalten
            meldung = ("ohne E-Rechnung (beim Kunden ausgeschaltet)" if r.get("ohne_grund") == "kunde"
                       else "ohne E-Rechnung (bestätigte Ausnahme)") + ("; " + meldung if meldung else "")
        if not lauf.test:
            try:
                self.protokoll.schreibe(status=status, meldung=meldung, **zeile)
            except OSError as ex:
                self._melde(name, "unklar", "Ausgang (%s) ließ sich nicht ins Protokoll schreiben" % status,
                            ", ".join(empfaenger))
                raise Anhalten("Das Versandprotokoll lässt sich nicht schreiben. Versand angehalten.") from ex
            if status == "gesendet":
                meldung = self._archiviere(name, anhang, alt["sha256"]) or meldung
        mit_er = None
        if status == "gesendet":       # am wirklich gesendeten Anhang ablesen, nicht an der Einstellung
            try:
                mit_er = bool(erechnung.lies_eingebettet(anhang))
            except Exception:  # noqa: BLE001 (Versand ist schon durch, hier geht es nur um die Anzeige)
                mit_er = None
        self._melde(name, status, meldung, ", ".join(empfaenger), mit_er)
        self._bremse_pruefen(lauf, status, meldung)

    def _anhang_frisch(self, lauf: Versandlauf, r: dict[str, Any]) -> bytes:
        """Die Datei noch einmal von der Platte lesen: Es geht nur raus, was beim Einlesen geprüft wurde."""
        alt = r["erg"]
        roh, grund = rechnung_lesen.datei_bytes(os.path.join(lauf.ordner, r["name"]))
        if roh is None:
            raise Auslassen("Datei nicht mehr lesbar: %s" % grund)
        if hashlib.sha256(roh).hexdigest() != alt["sha256"]:
            raise Auslassen("Datei hat sich seit dem Einlesen geändert. Bitte neu einlesen.")
        try:
            anhang = self._anhang_bauen(r, roh)
        except Exception as ex:
            raise Auslassen("E-Rechnung ließ sich nicht einbetten (%s)" % type(ex).__name__) from ex
        if not lauf.test:
            probleme = self._endkontrolle(r, anhang)
            if probleme:
                raise Auslassen("Endkontrolle: " + "; ".join(probleme)[:400] +
                                ". Nichts gesendet – bitte neu einlesen und in der Vorschau prüfen.")
        return anhang

    def _empfaenger_frisch(self, lauf: Versandlauf, kennung: Any,
                           r: dict[str, Any]) -> tuple[dict[str, Any], list[str], list[str]]:
        """-> (kunde, Kundenadressen, alle Adressen samt Kopien)."""
        e, alt = lauf.einst, r["erg"]
        if lauf.test:
            kunde = r["kunde"] or {"anrede": kundentabelle.STANDARD_ANREDE, "name": "", "nr": alt["kundennummer"]}
            return kunde, [e["adresse"]], [e["adresse"]]
        # Vor JEDER Mail frisch lesen: Wird die Tabelle während eines langen Laufs in Excel
        # geändert, geht die Rechnung nicht an eine Adresse, die niemand mehr gesehen hat.
        kunden, _p = kundentabelle.lies_kunden(self.kunden_pfad)
        kunde = kunden.get(alt["kundennummer"])
        if kunde != r["kunde"] or not kunde or not kunde["versand"]:
            raise Auslassen("Kundentabelle hat sich geändert. Bitte neu einlesen.")
        empfaenger = list(kunde["mails"])
        alle = empfaenger + kopie_empfaenger(e, empfaenger)
        try:
            stand, _z = self.protokoll.stand_von(alt["rechnungsnummer"], alt["datum"], alt["sha256"])
        except RuntimeError as ex:
            raise Anhalten("%s Versand angehalten." % ex) from ex
        if stand in versand.BLOCKIERT and kennung not in lauf.erneut:
            raise Auslassen("steht im Protokoll schon als %s" % stand)
        if r.get("nur_archiv") and kennung not in lauf.erneut:
            raise Auslassen("liegt schon im Archiv der gesendeten Rechnungen")
        return kunde, empfaenger, alle

    def _mail_fuer(self, lauf: Versandlauf, r: dict[str, Any], kunde: dict[str, Any], empfaenger: list[str],
                   anhang: bytes) -> EmailMessage:
        e = lauf.einst
        werte = versand.werte_fuer(r["erg"], kunde, e["name"])
        v_betreff, v_text, _angepasst = self._vorlage_fuer(r["erg"], lauf.text, lauf.anpassungen)
        betreff = versand.fuelle(v_betreff, werte)
        if lauf.test:
            betreff = "[TEST] " + betreff
        try:
            return versand.mail_bauen(e["name"], e["adresse"], empfaenger, betreff,
                                      versand.fuelle(v_text, werte), anhang, r["name"])
        except ValueError as ex:
            raise Auslassen("Mail ließ sich nicht bauen: %s" % ex) from ex

    @staticmethod
    def _bremse_pruefen(lauf: Versandlauf, status: str, meldung: str) -> None:
        """Nach jeder Mail: anhalten, wenn der Anbieter bremst, und eine abgerissene Verbindung erneuern."""
        lauf.fehl_folge = lauf.fehl_folge + 1 if status == "fehlgeschlagen" else 0
        if lauf.fehl_folge >= MAX_FEHL_FOLGE:
            # Manche Anbieter bremsen mit dauerhaften Fehlercodes (5xx). Nicht weiter gegen
            # das Konto anrennen (Sperrgefahr) – anhalten, der Rest kann später raus.
            raise Anhalten("%d Mails hintereinander abgelehnt (letzte Meldung: %s). Versand angehalten, damit das "
                           "Mailkonto nicht gesperrt wird. Bitte die Meldungen prüfen und den Rest später senden – "
                           "bereits gesendete gehen nicht doppelt raus." % (lauf.fehl_folge, meldung[:160]))
        if getattr(lauf.sender, "gebremst", False):
            raise Anhalten("Der Mailanbieter nimmt gerade keine weiteren Mails an (zu viele in kurzer Zeit). "
                           "Versand angehalten – die restlichen Rechnungen bitte in etwa einer Stunde noch einmal senden. "
                           "Bereits gesendete gehen dabei nicht doppelt raus. Meldung des Anbieters: %s" % meldung[:200])
        if not lauf.sender.verbunden():
            try:
                lauf.sender.verbinden()
            except (versand.AnmeldeFehler, versand.VerbindungsFehler) as ex:
                raise Anhalten("%s Der Rest wurde nicht gesendet." % ex) from ex

    @staticmethod
    def _anhang_bauen(r: dict[str, Any], roh: bytes) -> bytes:
        """Die PDF, die beim Kunden ankommt (mit eingebetteter E-Rechnung, falls eine erzeugt wurde)."""
        alt = r["erg"]
        if r.get("ohne_er"):
            # Ausnahme "ohne E-Rechnung": eine evtl. mitgelieferte (fehlerhafte) E-Rechnung der Kasse
            # entfernen, damit die Buchhaltung des Kunden keine falschen Daten einliest.
            return erechnung.ohne_anhaenge(roh) if alt.get("xml_vorhanden") else roh
        if not r.get("xml_neu"):
            return roh
        basis = erechnung.ohne_anhaenge(roh) if alt.get("xml_vorhanden") else roh
        return erechnung.einbetten(basis, r["xml_neu"], "Rechnung %s" % alt["rechnungsnummer_anzeige"])

    def _endkontrolle(self, r: dict[str, Any], anhang: bytes) -> list[str]:
        """Letzte Prüfung der PDF, die WIRKLICH rausgeht (nach dem Einbetten), unabhängig vom Einlesen:
        neu lesen und mit dem eingelesenen Stand vergleichen, eingebettete E-Rechnung erneut gegen
        Schema, alle EN-16931-Regeln und die PDF prüfen. -> Liste von Problemen (leer = in Ordnung)."""
        alt = r["erg"]
        try:
            neu = rechnung_lesen.lies_bytes(anhang, r["name"])
        except Exception as ex:  # noqa: BLE001 (nicht lesbar heißt nicht senden)
            return ["fertige PDF nicht lesbar (%s)" % type(ex).__name__]
        probleme = list(neu.get("fehler") or [])
        for feld, text in (("rechnungsnummer", "Rechnungsnummer"), ("kundennummer", "Kundennummer"),
                           ("datum", "Rechnungsdatum"), ("betrag", "Betrag"), ("von", "Zeitraum"), ("bis", "Zeitraum")):
            if neu.get(feld) != alt.get(feld):
                probleme.append("%s in der fertigen PDF (%s) ≠ eingelesen (%s)" % (text, neu.get(feld), alt.get(feld)))
        if alt.get("details") and (neu.get("details") or {}).get("mwst") != alt["details"].get("mwst"):
            probleme.append("Steueraufteilung der fertigen PDF weicht vom Einlesen ab")
        if alt.get("details") and len((neu.get("details") or {}).get("positionen") or []) != len(alt["details"]["positionen"]):
            probleme.append("Positionen der fertigen PDF weichen vom Einlesen ab")
        xml_soll = r.get("xml_neu")
        if r.get("ohne_er"):
            if erechnung.lies_eingebettet(anhang):
                probleme.append("die fertige PDF enthält noch eine E-Rechnung, obwohl sie ohne gesendet werden soll")
            return probleme
        if xml_soll or alt.get("xml_vorhanden"):
            xml = erechnung.lies_eingebettet(anhang)
            if not xml:
                return probleme + ["E-Rechnung fehlt in der fertigen PDF"]
            if xml_soll:
                ist, soll = erechnung.kanonisch(xml), erechnung.kanonisch(xml_soll)
                if ist is None or ist != soll:
                    probleme.append("eingebettete E-Rechnung weicht von der geprüften ab")
            f, _h, _p = erechnung.pruefe_vorhandene(xml, alt)
            probleme.extend(f)
            daten = erechnung.zusammenfassung(xml) or {}
            if not erechnung._nummer_gleich(daten.get("kaeufer_nr"), alt.get("kundennummer")):
                probleme.append("Kundennummer in der E-Rechnung (%s) ≠ Rechnung (%s)"
                                % (daten.get("kaeufer_nr") or "keine", alt.get("kundennummer")))
        elif self.einst["erechnung"]:
            probleme.append("keine E-Rechnung vorhanden, obwohl nur E-Rechnungen versendet werden sollen")
        return probleme

    # ----- Vorschau: die fertige Mail vor dem Senden ansehen -----

    def _vorschau_daten(self,
                        kennung: Any) -> tuple[dict[str, Any], dict[str, Any], str, dict[str, Any], dict[str, Any]]:
        with self.schloss:
            r = self.intern.get(kennung) if isinstance(kennung, str) else None
            if r is None:
                raise Fehler(409, "Die Liste ist nicht mehr aktuell. Bitte neu einlesen.")
            leer: dict[str, Any] = {}
            oeffentlich = next((x for x in self.rechnungen if x["id"] == kennung), leer)
            return r, oeffentlich, self.ordner, dict(self.einst), self.mailtext()

    def _vorschau_pdf_bytes(self, r: dict[str, Any], ordner: str) -> bytes:
        roh, grund = rechnung_lesen.datei_bytes(os.path.join(ordner, r["name"]))
        if roh is None:
            raise Fehler(409, "Datei nicht mehr lesbar: %s" % grund)
        if hashlib.sha256(roh).hexdigest() != r["erg"]["sha256"]:
            raise Fehler(409, "Die Datei hat sich seit dem Einlesen geändert. Bitte neu einlesen.")
        return roh

    def vorschau(self, kennung: Any) -> dict[str, Any]:
        """Genau die Mail, die beim Senden rausgehen würde: Absender, Empfänger, Betreff, Text,
        Anhang und der Inhalt der E-Rechnung."""
        r, o, ordner, e, text = self._vorschau_daten(kennung)
        roh = self._vorschau_pdf_bytes(r, ordner)
        alt, kunde = r["erg"], r["kunde"]
        empfaenger = list(kunde["mails"]) if kunde and kunde["versand"] else []
        werte = versand.werte_fuer(alt, kunde or {"anrede": kundentabelle.STANDARD_ANREDE, "name": "",
                                                  "nr": alt["kundennummer"]}, e["name"])
        anhang_fehler, groesse, endkontrolle = "", len(roh), []
        try:
            anhang = self._anhang_bauen(r, roh)
            groesse = len(anhang)
            if r["status"] != "klaeren":    # dieselbe Endkontrolle wie beim Senden
                endkontrolle = self._endkontrolle(r, anhang)
        except Exception as ex:  # noqa: BLE001 (die Vorschau zeigt den Grund an)
            anhang_fehler = "E-Rechnung ließ sich nicht einbetten (%s)" % type(ex).__name__
        xml = r.get("xml_neu")
        if not xml and alt.get("xml_vorhanden") and not r.get("ohne_er"):
            xml = erechnung.lies_eingebettet(roh)
        er = o.get("erechnung") or {}
        v_betreff, v_text, angepasst = self._vorlage_fuer(alt, text, self._anpassungen())
        return {
            "id": kennung, "datei": r["name"], "status": r["status"],
            "fehler": o.get("fehler", []), "hinweise": o.get("hinweise", []),
            "kunde": {"nr": kunde["nr"], "name": kunde["name"]} if kunde else None,
            "auf_rechnung": alt.get("empfaenger", [])[:4],
            "von": "%s <%s>" % (e["name"], e["adresse"]),
            "an": empfaenger,
            "kopie": ", ".join(kopie_empfaenger(e, empfaenger)),
            "betreff": versand.fuelle(v_betreff, werte),
            "text": versand.fuelle(v_text, werte),
            "angepasst": angepasst,
            "standard": {"betreff": versand.fuelle(text["betreff"], werte), "text": versand.fuelle(text["text"], werte)},
            "darf_anpassen": r["status"] in ("bereit", "klaeren", "unklar") and r["lesbar"],
            "mailtext_freigegeben": text["freigegeben"],
            "anhang": {"name": r["name"], "groesse": groesse, "fehler": anhang_fehler},
            "endkontrolle": endkontrolle,
            "ohne_erechnung": bool(r.get("ohne_er")),
            "ohne_grund": r.get("ohne_grund", ""),
            "erechnung": {"art": er.get("art", ""), "profil": er.get("profil", ""),
                          "daten": erechnung.zusammenfassung(xml) if xml else None,
                          "geprueft": bool(xml) and r["status"] != "klaeren" and not endkontrolle and not anhang_fehler},
        }

    def vorschau_pdf(self, kennung: Any) -> tuple[str, bytes]:
        """Die fertige PDF, genau wie sie beim Kunden ankäme. -> (Dateiname, Bytes)"""
        r, _o, ordner, _e, _t = self._vorschau_daten(kennung)
        roh = self._vorschau_pdf_bytes(r, ordner)
        try:
            pdf = self._anhang_bauen(r, roh)
        except Exception as ex:
            raise Fehler(400, "E-Rechnung ließ sich nicht einbetten (%s)" % type(ex).__name__) from ex
        stamm = re.sub(r"[^A-Za-z0-9ÄÖÜäöüß._ -]", "_", os.path.splitext(r["name"])[0]).strip(" .")[:100] or "rechnung"
        return "VORSCHAU %s.pdf" % stamm, pdf

    def vorschau_pdf_oeffnen(self, kennung: Any) -> None:
        """Die fertige PDF (mit E-Rechnung) im PDF-Programm öffnen. Liegt im Temp-Ordner des Benutzers."""
        if os.name != "nt":
            raise Fehler(501, "Nur unter Windows.")
        r, _o, _ordner, _e, _t = self._vorschau_daten(kennung)
        _name, pdf = self.vorschau_pdf(kennung)
        import tempfile
        ziel_ordner = os.path.join(tempfile.gettempdir(), "Rechnungsversand-Vorschau")
        os.makedirs(ziel_ordner, exist_ok=True)
        for alt_datei in os.listdir(ziel_ordner):      # alte Vorschauen wegräumen (offene bleiben stehen)
            try:
                os.remove(os.path.join(ziel_ordner, alt_datei))
            except OSError:
                pass
        stamm = re.sub(r"[^A-Za-z0-9ÄÖÜäöüß._ -]", "_", os.path.splitext(r["name"])[0]).strip(" .")[:100] or "rechnung"
        ziel = os.path.join(ziel_ordner, "VORSCHAU %s %s.pdf" % (stamm, secrets.token_hex(3)))
        atomar_schreiben(ziel, pdf)
        os.startfile(ziel)  # type: ignore[attr-defined]  # gibt es nur unter Windows

    def archiv_pdf(self, kennung: Any) -> tuple[str, bytes]:
        """Die archivierte Kopie einer gesendeten Rechnung – genau die PDF, die beim Kunden ankam (mit
        E-Rechnung). kennung: verlauf_id des Eintrags. -> (Dateiname, Bytes)"""
        if not isinstance(kennung, str) or not re.match(r"^[0-9a-f]{16}$", kennung):
            raise Fehler(400, "Angaben ungültig.")
        zeilen, fehler = self.protokoll.lies()
        if fehler:
            raise Fehler(409, fehler)
        z = None
        for x in zeilen:
            if x["status"] == "gesendet" and verlauf_id(x) == kennung:
                z = x                      # die zuletzt gesendete Fassung gilt
        if z is None:
            raise Fehler(404, "Zu diesem Eintrag gibt es keine gesendete Rechnung.")
        monat = z["zeit"][:7]
        if not re.match(r"^\d{4}-\d{2}$", monat):
            raise Fehler(404, "Die Archivkopie dieser Rechnung wurde nicht gefunden.")
        datei = z["datei"].lstrip("'")
        stamm = archiv_stamm(datei)
        ordner = os.path.join(self.daten, "archiv", monat)
        # Gleichnamige Dateien eines Monats bekommen im Archiv den Anfang der Prüfsumme angehängt. Welche
        # Datei zu diesem Eintrag gehört, entscheidet deshalb nicht der Name allein: Die Kopie wird neu
        # gelesen und muss Rechnungsnummer und -datum dieses Eintrags tragen – sonst wird nichts gezeigt.
        anfang = "%s_%s" % (stamm, z["sha256"][:8])
        try:
            weitere = [n for n in os.listdir(ordner) if re.match(re.escape(anfang) + r"(_\d+)?\.pdf$", n)]
        except OSError:
            weitere = []
        # mehrmals gesendet: die höchste Nummer ist die letzte Fassung
        weitere.sort(key=lambda n: (len(n), n), reverse=True)
        for name in weitere + [stamm + ".pdf"]:
            roh, _grund = rechnung_lesen.datei_bytes(os.path.join(ordner, name))
            if roh is None:
                continue
            try:
                erg = rechnung_lesen.lies_bytes(roh, datei)
            except Exception:  # noqa: BLE001, S112 (unlesbare Kopie ist nicht die gesuchte)
                continue
            if erg.get("rechnungsnummer") == z["rechnungsnummer"] and erg.get("datum") == z["rechnungsdatum"]:
                return name, roh
        raise Fehler(404, "Die Archivkopie dieser Rechnung wurde nicht gefunden (Ordner archiv\\%s). "
                          "Wurde sie verschoben oder gelöscht?" % monat)

    def archiv_pdf_oeffnen(self, kennung: Any) -> None:
        """Die Archivkopie im PDF-Programm öffnen – als Kopie im Temp-Ordner, das Archiv bleibt unberührt."""
        if os.name != "nt":
            raise Fehler(501, "Nur unter Windows.")
        name, pdf = self.archiv_pdf(kennung)
        import tempfile
        ziel_ordner = os.path.join(tempfile.gettempdir(), "Rechnungsversand-Archiv")
        os.makedirs(ziel_ordner, exist_ok=True)
        for alt_datei in os.listdir(ziel_ordner):      # alte Kopien wegräumen (offene bleiben stehen)
            try:
                os.remove(os.path.join(ziel_ordner, alt_datei))
            except OSError:
                pass
        ziel = os.path.join(ziel_ordner, "%s %s.pdf" % (os.path.splitext(name)[0][:100], secrets.token_hex(3)))
        atomar_schreiben(ziel, pdf)
        os.startfile(ziel)  # type: ignore[attr-defined]  # gibt es nur unter Windows

    def _archiviere(self, name: str, roh: bytes, sha: str) -> str:
        """Kopie der gesendeten PDF ablegen. -> Hinweistext bei Problem, sonst ''."""
        try:
            ziel_ordner = os.path.join(self.daten, "archiv", datetime.date.today().strftime("%Y-%m"))
            os.makedirs(ziel_ordner, exist_ok=True)
            stamm = archiv_stamm(name)
            ziel = os.path.join(ziel_ordner, stamm + ".pdf")
            if os.path.exists(ziel):
                with open(ziel, "rb") as f:
                    if f.read() == roh:
                        return ""
                for nr in range(1, 1000):      # gleicher Name, anderer Inhalt: nie eine gesendete Fassung überschreiben
                    ziel = os.path.join(ziel_ordner, "%s_%s%s.pdf" % (stamm, sha[:8], "" if nr == 1 else "_%d" % nr))
                    if not os.path.exists(ziel):
                        break
                    with open(ziel, "rb") as f:
                        if f.read() == roh:
                            return ""
            atomar_schreiben(ziel, roh)
            return ""
        except OSError:
            return "gesendet, aber die Archivkopie ließ sich nicht ablegen"

    def stand(self) -> dict[str, Any]:
        with self.schloss:
            try:
                self._anmeldung_uebernehmen()
            except Exception as ex:  # noqa: BLE001 (wird als Meldung angezeigt)
                self.anmeldung, self.anmeldung_meldung = None, "Anmeldung ließ sich nicht speichern (%s)." % type(ex).__name__
            zeilen, prot_fehler = self.protokoll.lies() if not self.lauf["aktiv"] else ([], None)
            letzte = {}
            for z in zeilen:
                letzte[(z["rechnungsnummer"], z["rechnungsdatum"], z["sha256"])] = z
            verlauf = sorted(({"id": verlauf_id(z), "zeit": z["zeit"], "status": "unklar" if z["status"] == "begonnen" else z["status"],
                               "rechnungsnummer": z["rechnungsnummer"].lstrip("'"), "datum": z["rechnungsdatum"],
                               "kundennummer": z["kundennummer"], "kundenname": z["kundenname"].lstrip("'"),
                               "empfaenger": z["empfaenger"], "betrag": z["betrag"], "datei": z["datei"].lstrip("'"),
                               "meldung": z["meldung"]} for z in letzte.values()),
                             key=lambda v: v["zeit"], reverse=True)[:1000]
            e = self.einst
            return {
                "ordner": self.ordner, "eingelesen": self.eingelesen, "lese_fehler": self.lese_fehler,
                "rechnungen": self.rechnungen,
                "kunden": {"anzahl": self.kunden_anzahl, "probleme": self.kunden_probleme[:50],
                           "datei": os.path.basename(self.kunden_pfad), "liste": self.kunden_liste},
                "einstellungen": {"name": e["name"], "adresse": e["adresse"], "server": e["server"],
                                  "port": e["port"], "sicherheit": e["sicherheit"],
                                  "erechnung": e["erechnung"], "kasse_ersetzen": e["kasse_ersetzen"],
                                  "ust_id": e["ust_id"], "null_grund": e["null_grund"],
                                  "null_kategorie": e["null_kategorie"], "handelsregister": e["handelsregister"],
                                  "kopie": e["kopie"], "kopie_an": "; ".join(e.get("kopie_an") or []),
                                  "pause": e["pause"], "paket": e["paket"], "paket_pause": e["paket_pause"],
                                  "fehler": self.einst_fehler},
                "anbieter": {k: {"server": v[0], "port": v[1], "sicherheit": v[2]} for k, v in ANBIETER.items()},
                "version": VERSION,
                "verlauf": None if self.lauf["aktiv"] else verlauf,
                "daten_ordner": self.daten,
                "zugang": dict(self.tresor.info(),
                               google=zugang.eingerichtet(self.oauth_konfig, "google"),
                               microsoft=zugang.eingerichtet(self.oauth_konfig, "microsoft"),
                               anmeldung=self.anmeldung.stand() if self.anmeldung else None,
                               meldung=self.anmeldung_meldung),
                "support": SUPPORT_ADRESSE,
                "ordner_name": os.path.basename(self.ordner.rstrip("\\/")) if self.ordner else "",
                "ordner_hinweis": self.ordner_hinweis,
                "projekte": [{"name": p["name"], "pfad": p["pfad"],
                              "aktiv": bool(self.ordner) and _pfad_gleich(p["pfad"], self.ordner)} for p in self._projekte()],
                "projekt_basis": self.projekt_basis(),
                "sicherung": self.sicherer.info() if self.sicherer else None,
                "einrichtung": self.einrichtung_stand(),
                "station": self.vorgabe["station"],
                "letzte_sicherung": str(self._zustand().get("letzte_sicherung", ""))[:19],
                "mailtext": dict(self.mailtext(), platzhalter=list(versand.PLATZHALTER)),
                "lauf": dict(self.lauf, ergebnisse=list(self.lauf["ergebnisse"])),
                "protokoll_fehler": prot_fehler or "",
            }


# ---------- Schnittstelle der Seite ----------
# Je Weg eine kleine Funktion (kern, obj) -> Antwort. None heißt {"ok": true}. Was nicht hier steht, gibt 404.
ApiFunktion = Callable[["Kern", dict[str, Any]], Optional[dict[str, Any]]]
API: dict[str, ApiFunktion] = {}


def weg(pfad: str) -> Callable[[ApiFunktion], ApiFunktion]:
    def eintragen(f: ApiFunktion) -> ApiFunktion:
        API[pfad] = f
        return f
    return eintragen


def _zeilennummer(obj: dict[str, Any], pflicht: bool) -> int | None:
    zeile = obj.get("zeile")
    if zeile is None and not pflicht:
        return None
    if not isinstance(zeile, int) or isinstance(zeile, bool):
        raise Fehler(400, "Angaben ungültig.")
    return zeile


@weg("/api/ordner-oeffnen")
def _api_ordner_oeffnen(kern: Kern, obj: dict[str, Any]) -> None:
    kern.ordner_oeffnen(obj.get("was"))


@weg("/api/sicherung")
def _api_sicherung(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    return {"ok": True, "datei": kern.sicherung()}


@weg("/api/sicherung-ort")
def _api_sicherung_ort(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    return {"ok": True, "gewaehlt": kern.sicherung_ort()}


@weg("/api/sicherung-jetzt")
def _api_sicherung_jetzt(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    return {"ok": True, "alles": kern.sicherung_jetzt()}


@weg("/api/einrichtung")
def _api_einrichtung(kern: Kern, obj: dict[str, Any]) -> None:
    kern.einrichtung_setzen(obj.get("schritt"), obj.get("fertig"))


@weg("/api/kunde")
def _api_kunde(kern: Kern, obj: dict[str, Any]) -> None:
    kern.kunde_speichern(_zeilennummer(obj, pflicht=False), str(obj.get("alt_nr", "")), obj.get("kunde"),
                         obj.get("vorher"))


@weg("/api/kunde-loeschen")
def _api_kunde_loeschen(kern: Kern, obj: dict[str, Any]) -> None:
    kern.kunde_loeschen(_zeilennummer(obj, pflicht=True), str(obj.get("alt_nr", "")), obj.get("vorher"))


@weg("/api/erechnung")
def _api_erechnung(kern: Kern, obj: dict[str, Any]) -> None:
    kern.erechnung_speichern(obj.get("pflicht"), obj.get("ersetzen"), obj.get("ust_id"), obj.get("null_grund"),
                             obj.get("null_kategorie"), obj.get("handelsregister"))


@weg("/api/einstellungen")
def _api_einstellungen(kern: Kern, obj: dict[str, Any]) -> None:
    kern.einstellungen_speichern(obj.get("name"), obj.get("adresse"), obj.get("kopie"),
                                 obj.get("server"), obj.get("port"), obj.get("sicherheit"),
                                 obj.get("kopie_an"), obj.get("paket"), obj.get("paket_pause"))


@weg("/api/ordner-waehlen")
def _api_ordner_waehlen(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    return {"ok": True, "gewaehlt": kern.ordner_waehlen()}


@weg("/api/einlesen")
def _api_einlesen(kern: Kern, obj: dict[str, Any]) -> None:
    kern.einlesen()


@weg("/api/mailtext")
def _api_mailtext(kern: Kern, obj: dict[str, Any]) -> None:
    kern.mailtext_speichern(obj.get("betreff"), obj.get("text"))


@weg("/api/anmelden")
def _api_anmelden(kern: Kern, obj: dict[str, Any]) -> None:
    kern.anmeldung_starten(obj.get("anbieter"))


@weg("/api/abmelden")
def _api_abmelden(kern: Kern, obj: dict[str, Any]) -> None:
    kern.abmelden()


@weg("/api/problem-melden")
def _api_problem_melden(kern: Kern, obj: dict[str, Any]) -> None:
    kern.problem_melden(obj.get("text"), obj.get("kontakt"), obj.get("technik"), obj.get("passwort"))


@weg("/api/technik")
def _api_technik(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    return {"text": kern.technik_text()}


@weg("/api/vorschau")
def _api_vorschau(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    return kern.vorschau(obj.get("id"))


@weg("/api/ohne-erechnung")
def _api_ohne_erechnung(kern: Kern, obj: dict[str, Any]) -> None:
    kern.ohne_erechnung_setzen(obj.get("id"), obj.get("an"))


@weg("/api/mail-anpassen")
def _api_mail_anpassen(kern: Kern, obj: dict[str, Any]) -> None:
    kern.mail_anpassen(obj.get("id"), obj.get("betreff"), obj.get("text"))


@weg("/api/vorschau-pdf")
def _api_vorschau_pdf(kern: Kern, obj: dict[str, Any]) -> None:
    kern.vorschau_pdf_oeffnen(obj.get("id"))


@weg("/api/archiv-pdf")
def _api_archiv_pdf(kern: Kern, obj: dict[str, Any]) -> None:
    kern.archiv_pdf_oeffnen(obj.get("id"))


@weg("/api/projekt")
def _api_projekt(kern: Kern, obj: dict[str, Any]) -> dict[str, Any] | None:
    aktion = obj.get("aktion")
    if aktion == "anlegen":
        kern.projekt_anlegen(obj.get("name"), obj.get("mitnehmen") is True)
        return {"ok": True, "kopiert": kern.projekt_kopiert}
    if aktion == "waehlen":
        kern.projekt_waehlen(obj.get("pfad"))
    elif aktion == "umbenennen":
        kern.projekt_umbenennen(obj.get("pfad"), obj.get("name"))
    elif aktion == "entfernen":
        kern.projekt_entfernen(obj.get("pfad"))
    else:
        raise Fehler(400, "Angaben ungültig.")
    return None


@weg("/api/senden")
def _api_senden(kern: Kern, obj: dict[str, Any]) -> None:
    kern.senden_starten(obj.get("ids"), obj.get("erneut", []), obj.get("passwort"), obj.get("test") is True)


@weg("/api/abbrechen")
def _api_abbrechen(kern: Kern, obj: dict[str, Any]) -> None:
    kern.abbruch.set()


class Handler(http.server.BaseHTTPRequestHandler):
    """Prüft Herkunft und Schlüssel jeder Anfrage. baue_handler() bindet Kern, Token und Port daran."""
    server_version = "Rechnungsversand"
    sys_version = ""
    timeout = 15
    kern: Kern
    token = ""
    token_b = b""
    erlaubt = ()

    def log_message(self, fmt: str, *args: object) -> None:
        pass

    def _antwort(self, status: int, body: bytes, typ: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", typ)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", "frame-ancestors 'none'")
        self.send_header("X-Frame-Options", "DENY")
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def _json(self, status: int, obj: object) -> None:
        self._antwort(status, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                      "application/json; charset=utf-8")

    def _pruefe(self, api: bool) -> None:
        host = self.headers.get("Host", "")
        if host not in self.erlaubt:
            raise Fehler(403, "falscher Host")
        o = self.headers.get("Origin")
        if o is not None and o != "http://" + host:
            raise Fehler(403, "fremde Herkunft")
        sfs = self.headers.get("Sec-Fetch-Site")
        if api:
            if sfs is not None and sfs != "same-origin":
                raise Fehler(403, "fremde Herkunft")
            t = self.headers.get("X-RV-Token", "").encode("utf-8", "surrogateescape")
            if not secrets.compare_digest(t, self.token_b):
                raise Fehler(403, "Token fehlt oder falsch. Seite neu laden.")
        elif sfs not in (None, "none", "same-origin"):
            raise Fehler(403, "fremde Herkunft")

    def _rest_lesen(self) -> None:
        """Ungelesenen (kleinen) Anfrage-Inhalt abholen, bevor eine Ablehnung rausgeht. Sonst setzt Windows
        die Verbindung hart zurück und der Browser sieht statt der Meldung nur einen Verbindungsabbruch."""
        if getattr(self, "_gelesen", False) or self.command != "POST":
            return
        self._gelesen = True
        try:
            laenge = int(self.headers.get("Content-Length", "0"))
            if 0 < laenge <= MAX_ANFRAGE:
                self.rfile.read(laenge)
        except (ValueError, OSError):
            pass    # die Ablehnung geht trotzdem raus

    def _sicher(self, arbeit: Callable[[], None]) -> None:
        self._gelesen = False
        try:
            arbeit()
        except Fehler as e:
            self._rest_lesen()
            self._json(e.status, {"fehler": e.text})
        except OSError as e:
            self._json(507, {"fehler": "Platte: %s" % (e.strerror or type(e).__name__)[:160]})
        except Exception as e:  # noqa: BLE001 (letzte Schranke der Schnittstelle, Antwort statt Abbruch)
            self._json(500, {"fehler": "interner Fehler (%s)" % type(e).__name__})

    def do_GET(self) -> None:
        self._sicher(self._get)

    def do_HEAD(self) -> None:
        self._sicher(self._get)

    def do_POST(self) -> None:
        self._sicher(self._post)

    def _cookie_ok(self) -> bool:
        for teil in (self.headers.get("Cookie") or "").split(";"):
            name, _, wert = teil.strip().partition("=")
            if name == "rv" and secrets.compare_digest(wert.encode("utf-8", "surrogateescape"), self.token_b):
                return True
        return False

    def _get(self) -> None:
        teile = urllib.parse.urlsplit(self.path)
        if teile.path == "/":
            self._seite(teile.query)
        elif self.path == "/api/stand":
            self._pruefe(True)
            self.kern.letzter_kontakt = time.time()
            self._json(200, self.kern.stand())
        elif self.path == "/symbol.ico":
            self._pruefe(False)
            with open(os.path.join(ORDNER, "symbol.ico"), "rb") as f:
                self._antwort(200, f.read(), "image/x-icon")
        else:
            raise Fehler(404, "nicht gefunden")

    def _seite(self, abfrage: str) -> None:
        """Die Seite enthält den API-Schlüssel. Sie gibt es NUR für das Fenster, das das Programm selbst
        öffnet (Einmal-Link ?zugang=… -> Cookie). Andere Programme / andere Windows-Benutzer auf dem
        PC bekommen 403 und damit nie den Schlüssel."""
        self._pruefe(False)
        zugang_q = urllib.parse.parse_qs(abfrage).get("zugang", [""])[0]
        if zugang_q:
            if not secrets.compare_digest(zugang_q.encode("utf-8", "surrogateescape"), self.token_b):
                raise Fehler(403, "kein Zugang")
            self.send_response(303)
            self.send_header("Location", "/")
            self.send_header("Set-Cookie", "rv=%s; HttpOnly; SameSite=Strict; Path=/" % self.token)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        if abfrage or not self._cookie_ok():
            self._antwort(403, KEIN_ZUGANG.encode(), "text/html; charset=utf-8")
            return
        with open(os.path.join(ORDNER, SEITE), "rb") as f:
            html = f.read()
        if html.count(TOKEN_MARKE) != 1:
            raise Fehler(500, "%s hat keine Token-Stelle" % SEITE)
        self._antwort(200, html.replace(
            TOKEN_MARKE, b'<meta name="rv-token" content="' + self.token_b + b'">'), "text/html; charset=utf-8")

    def _koerper(self) -> dict[str, Any]:
        if self.headers.get("Content-Type", "").split(";")[0].strip().lower() != "application/json":
            raise Fehler(415, "nur JSON")
        try:
            laenge = int(self.headers.get("Content-Length", ""))
        except ValueError:
            raise Fehler(411, "Länge fehlt") from None
        if not 0 <= laenge <= MAX_ANFRAGE:
            raise Fehler(413, "Anfrage zu groß")
        self._gelesen = True
        try:
            obj = json.loads(self.rfile.read(laenge).decode("utf-8")) if laenge else {}
        except (ValueError, UnicodeDecodeError):
            raise Fehler(400, "kein gültiges JSON") from None
        if not isinstance(obj, dict):
            raise Fehler(400, "kein gültiges JSON")
        return obj

    def _post(self) -> None:
        if self.path == "/api/tschuess":
            # Fenster wird geschlossen (sendBeacon, ohne Token). Nur von der eigenen Seite.
            self._pruefe(False)
            if self.headers.get("Sec-Fetch-Site") != "same-origin":
                raise Fehler(403, "fremde Herkunft")
            self.kern.tschuess = time.time()
            self._json(200, {"ok": True})
            return
        if self.path != "/api/puls" and self.path not in API:
            raise Fehler(404, "nicht gefunden")
        self._pruefe(True)
        self.kern.letzter_kontakt = time.time()
        obj = self._koerper()
        if self.path == "/api/puls":
            self._json(200, self._puls())
            return
        antwort = API[self.path](self.kern, obj)
        self._json(200, {"ok": True} if antwort is None else antwort)

    def _puls(self) -> dict[str, Any]:
        """Ein zweiter Programmstart fragt mit einer Zufallszahl nach: Nur der echte Dienst kennt
        den Schlüssel und kann den Beweis bilden (kein fremdes Programm auf dem alten Port)."""
        nonce = self.headers.get("X-RV-Nonce", "")
        if nonce and re.match(r"^[A-Za-z0-9_-]{16,64}$", nonce):
            return {"ok": True, "beweis": sitzungs_beweis(self.token, nonce)}
        return {"ok": True}


def baue_handler(kern: Kern, token: str, port: int) -> type[Handler]:
    return type("GebundenerHandler", (Handler,), {
        "kern": kern, "token": token, "token_b": token.encode("ascii"),
        "erlaubt": ("%s:%d" % (HOST, port), "localhost:%d" % port)})


class Server(http.server.ThreadingHTTPServer):
    daemon_threads = True
    # Unter Windows darf sich kein zweites Programm auf denselben Port setzen (dort erlaubt
    # SO_REUSEADDR genau das). Auf Mac und Linux braucht es SO_REUSEADDR, sonst sperrt ein
    # gerade beendeter Lauf den Port noch kurz, und zwei Lauscher lässt es dort ohnehin nicht zu.
    allow_reuse_address = os.name != "nt"

    def server_bind(self) -> None:
        if os.name == "nt":
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)  # type: ignore[attr-defined]  # gibt es nur unter Windows
        super().server_bind()


def hinweis(text: str) -> None:
    """Meldung, die auch ohne schwarzes Fenster (pythonw) gesehen wird."""
    print(text)
    if os.name == "nt" and sys.stdout is None:
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, "Rechnungsversand", 0x40)  # type: ignore[attr-defined]  # gibt es nur unter Windows
        except (ImportError, AttributeError, OSError):
            pass    # ohne Konsole und ohne Fenster gibt es keinen weiteren Weg, etwas anzuzeigen


def _sitzungs_pfad(daten: str) -> str:
    """Sitzungsdatei im privaten Profilordner des Windows-Benutzers (andere Benutzer können sie nicht lesen)."""
    basis = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    ordner_s = os.path.join(basis, "Rechnungsversand", "sitzungen")
    os.makedirs(ordner_s, exist_ok=True)
    kennung = hashlib.sha256(os.path.normcase(os.path.abspath(daten)).encode("utf-8")).hexdigest()[:16]
    return os.path.join(ordner_s, kennung + ".json")


def sitzung_schreiben(daten: str, port: int, token: str) -> None:
    try:
        atomar_schreiben(_sitzungs_pfad(daten), json.dumps({"port": port, "token": token, "pid": os.getpid()}).encode("utf-8"))
    except OSError:
        pass


_START_SPERRE: list[Any] = []      # offene Sperrdatei, solange das Programm läuft (nicht schließen!)


def start_sperren(daten: str) -> bool:
    """Verhindert zwei gleichzeitig startende Programme mit denselben Daten (Doppelklick, während
    das erste noch die Rechnungen einliest). -> True, wenn wir die Sperre haben."""
    try:
        f = open(_sitzungs_pfad(daten) + ".sperre", "a+b")
    except OSError:
        return True           # ohne Sperrdatei lieber starten als gar nicht
    try:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)  # type: ignore[attr-defined]  # gibt es nur unter Windows
        else:
            import fcntl
            fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        f.close()
        return False
    _START_SPERRE.append(f)   # das Betriebssystem gibt die Sperre beim Beenden frei, auch bei Absturz
    return True


def sitzung_loeschen(daten: str) -> None:
    """Sitzungsdatei beim Beenden entfernen – aber nur die eigene (gleiche Prozessnummer)."""
    try:
        pfad = _sitzungs_pfad(daten)
        with open(pfad, encoding="utf-8") as f:
            eigene = json.load(f).get("pid") == os.getpid()
        if eigene:          # erst nach dem Schließen löschen (Windows löscht keine offene Datei)
            os.remove(pfad)
    except (OSError, ValueError, AttributeError):
        pass


def sitzungs_beweis(token: str, nonce: str) -> str:
    return hmac.new(token.encode("ascii"), nonce.encode("ascii"), hashlib.sha256).hexdigest()


def sitzung_pruefen(daten: str) -> str:
    """Läuft schon eine Instanz? -> Einmal-Link für deren Fenster, sonst ''.
    Nur wenn der Dienst auf dem gemerkten Port wirklich UNSER Dienst ist: Er muss mit dem
    Schlüssel einen Beweis über eine frische Zufallszahl bilden. Ein fremdes Programm, das sich
    nach dem Beenden auf den alten Port gesetzt hat, kann das nicht."""
    try:
        with open(_sitzungs_pfad(daten), encoding="utf-8") as f:
            s = json.load(f)
        port, token = int(s["port"]), str(s["token"])
        token.encode("ascii")
    except (OSError, ValueError, KeyError, TypeError, UnicodeError):
        return ""
    import http.client
    nonce = secrets.token_urlsafe(24)
    try:
        c = http.client.HTTPConnection(HOST, port, timeout=3)
        c.request("POST", "/api/puls", body=b"{}", headers={"Host": "%s:%d" % (HOST, port), "X-RV-Token": token,
                                                              "X-RV-Nonce": nonce, "Content-Type": "application/json"})
        r = c.getresponse()
        if r.status == 200:
            beweis = json.loads(r.read(4096).decode("utf-8")).get("beweis", "")
            if isinstance(beweis, str) and hmac.compare_digest(beweis, sitzungs_beweis(token, nonce)):
                return "http://%s:%d/?zugang=%s" % (HOST, port, token)
    except (OSError, http.client.HTTPException, ValueError, AttributeError):
        pass
    return ""


def fenster_oeffnen(url: str) -> None:
    """Öffnet die Seite als eigenes Programmfenster (Edge/Chrome im App-Modus, ohne Adressleiste).
    Gibt es keinen der beiden, im normalen Browser."""
    if os.name == "nt":
        orte = []
        for basis in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"), os.environ.get("LOCALAPPDATA")):
            if basis:
                orte.append(os.path.join(basis, "Microsoft", "Edge", "Application", "msedge.exe"))
                orte.append(os.path.join(basis, "Google", "Chrome", "Application", "chrome.exe"))
        for exe in orte:
            if os.path.isfile(exe):
                try:
                    subprocess.Popen([exe, "--app=" + url, "--window-size=1240,880"],
                                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                     creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                    return
                except OSError:
                    pass
    webbrowser.open(url)


def waechter(kern: Kern, srv: Server) -> None:
    """Beendet den Dienst, wenn das Programmfenster zu ist. Nie während eines Versands.
    Fenster geschlossen: die Seite meldet sich ab (tschuess) und kommt nicht wieder.
    Sonst: lange kein Lebenszeichen (Puls alle 15 s; im Hintergrund drosselt der Browser auf 1/min)."""
    vorher = time.time()
    while True:
        time.sleep(3)
        jetzt_ = time.time()
        if jetzt_ - vorher > 30:          # PC hat geschlafen: Zeit neu zählen
            kern.letzter_kontakt = jetzt_
        vorher = jetzt_
        with kern.schloss:      # unter dem Schloss entscheiden: ab dann beginnt kein Versand mehr (kern.beendet)
            if kern.lauf["aktiv"]:
                continue
            weg = kern.tschuess and kern.letzter_kontakt < kern.tschuess and jetzt_ - kern.tschuess > 6
            if not (weg or jetzt_ - kern.letzter_kontakt > 200):
                continue
            kern.beendet = True
            sitzung_loeschen(kern.daten)
        if kern.sicherer:       # außerhalb des Schlosses: die Sicherung braucht es selbst
            kern.sicherer.beim_beenden()
        os._exit(0)


def standard_datenordner(exe: str | None = None) -> str:
    """Wo die Daten liegen, wenn beim Start nichts angegeben ist.
    Als Windows-App (exe): ein Ordner "Daten" neben dem Programm oder bis zu drei Ebenen darüber, wenn dort
    schon Einstellungen liegen (so findet die App die Daten, die bisher über die Startdatei benutzt wurden) –
    sonst Dokumente\\Rechnungsversand. Als Skript: der Ordner daten neben dienst.py."""
    if not GEPACKT and exe is None:
        return os.path.join(ORDNER, "daten")
    ort = os.path.dirname(os.path.abspath(exe or sys.executable))
    for _ in range(4):
        kandidat = os.path.join(ort, "Daten")
        if os.path.isfile(os.path.join(kandidat, "einstellungen.ini")):
            return kandidat
        if os.path.dirname(ort) == ort:
            break
        ort = os.path.dirname(ort)
    return os.path.join(eigene_dateien(), "Rechnungsversand")


def main(argv: list[str]) -> int:
    if len(argv) in (3, 4) and argv[1] == "--ordner-dialog":
        ordner_dialog(*argv[2:])
        return 0
    daten = standard_datenordner()
    port, port_fest, browser, einst, kunden_pfad, start_ordner = PORT, False, True, None, None, ""
    i = 1
    try:  # Schalter nur für den Prüfstand
        while i < len(argv):
            if argv[i] == "--port":
                port, port_fest = int(argv[i + 1]), True
                i += 2
            elif argv[i] == "--daten":
                daten = os.path.abspath(argv[i + 1])
                i += 2
            elif argv[i] == "--einstellungen":
                einst = os.path.abspath(argv[i + 1])
                i += 2
            elif argv[i] == "--kunden":
                kunden_pfad = os.path.abspath(argv[i + 1])
                i += 2
            elif argv[i] == "--ordner":
                start_ordner = os.path.abspath(argv[i + 1])
                i += 2
            elif argv[i] == "--kein-browser":
                browser = False
                i += 1
            else:
                raise ValueError(argv[i])
    except (ValueError, IndexError):
        hinweis("Unbekannte oder unvollständige Angabe beim Start.")
        return 1
    einst = einst or os.path.join(daten, "einstellungen.ini")
    kunden_pfad = kunden_pfad or os.path.join(daten, "kunden.xlsx")
    print("Rechnungsversand")
    print("================")
    if sys.version_info < (3, 9):  # noqa: UP036 (verständliche Meldung statt Absturz auf alten Rechnern)
        hinweis("Python ist zu alt (mindestens 3.9 nötig).")
        return 1
    try:
        import facturx  # noqa: F401 (hier zählt nur, ob es da ist)
        import lxml  # noqa: F401
        import openpyxl  # noqa: F401
        import pypdf  # noqa: F401
    except ImportError as e:
        hinweis("Es fehlt ein Paket (%s). Bitte einmal ausführen: pip install -r requirements.txt" % str(e)[:120])
        return 4
    os.makedirs(daten, exist_ok=True)
    try:
        kundentabelle.vorlage_anlegen(kunden_pfad)
    except OSError:
        pass
    # Läuft schon eine Instanz mit diesen Daten (für DIESEN Windows-Benutzer)? Dann nur deren Fenster öffnen.
    laufend = sitzung_pruefen(daten)
    if laufend:
        print("Das Programm läuft schon. Fenster wird geöffnet.")
        if browser:
            fenster_oeffnen(laufend)
        return 2
    if not start_sperren(daten):
        hinweis("Das Programm startet gerade schon (die Rechnungen werden noch eingelesen). Bitte kurz warten – "
                "das Fenster öffnet sich gleich von selbst.")
        return 2
    try:
        # Ohne --port: zufälliger freier Port. Niemand kann einen festen Port vorher besetzen und
        # sich als Rechnungsversand ausgeben.
        srv = Server((HOST, port if port_fest else 0), http.server.BaseHTTPRequestHandler)
    except OSError:
        hinweis("Der Rechnungsversand kann nicht starten: Port %d ist von einem anderen Programm belegt." % port)
        return 2
    port = srv.server_address[1]
    token = secrets.token_urlsafe(32)
    url = "http://%s:%d/" % (HOST, port)
    kern = Kern(daten, einst, kunden_pfad, start_ordner)
    srv.RequestHandlerClass = baue_handler(kern, token, port)
    kern.gefuehrt = True
    kern.sicherer = sicherer = sicherungen.Sicherung(kern, os.environ.get("RV_SICHERUNG") or os.path.expanduser("~"))
    sicherer.starten()
    sitzung_schreiben(daten, port, token)
    print("Läuft. Adresse: %s" % url)
    print("Dieses Fenster offen lassen, solange mit dem Programm gearbeitet wird.")
    print("Nicht hineinklicken. Zum Beenden: Fenster schließen.")
    if sys.stdout is not None:
        sys.stdout.flush()
    if browser:
        fenster_oeffnen(url + "?zugang=" + token)
        threading.Thread(target=waechter, args=(kern, srv), daemon=True).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
        sitzung_loeschen(daten)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
