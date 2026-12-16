# -*- coding: utf-8 -*-
"""Rechnungsversand, lokaler Dienst.

Start: unter Windows über die Verknüpfung "Rechnungsversand" (Setup, pythonw.exe ohne Konsolenfenster),
ohne Setup per "Rechnungen versenden.bat" bzw. "python3 dienst.py".
Per Setup installiert liegen Einstellungen, Kundentabelle und daten/ unter %LOCALAPPDATA%\\Rechnungsversand,
sonst im Programmordner (siehe datenwurzel). Beendet wird über "Programm beenden" auf der Seite.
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
wenn im Fenster etwas markiert ist und sie etwas ausgeben wollen). Ohne Konsolenfenster gehen
Start- und Fehlermeldungen nach daten/dienst.log, Startfehler zusätzlich in ein Meldungsfenster.
Ab Python 3.9. Zusatzpakete liegen fertig im Ordner lib, es wird nichts installiert.
"""
import base64
import configparser
import datetime
import hashlib
import http.server
import json
import os
import re
import secrets
import socket
import subprocess
import sys
import threading
import time
import webbrowser

ORDNER = os.path.dirname(os.path.abspath(__file__))
# Das mitgelieferte Windows-Python (Setup) nimmt den Programmordner nicht von selbst in den
# Suchpfad (python314._pth), deshalb beide Ordner ausdrücklich.
sys.path.insert(0, ORDNER)
sys.path.insert(0, os.path.join(ORDNER, "lib"))

VERSION = "1.1.0"
# Liegt diese Datei im Programmordner, wurde per Setup installiert: dann liegen Einstellungen,
# Kundentabelle und Protokoll getrennt vom Programm, damit ein Update sie nie überschreibt.
INSTALL_MARKE = "installiert.txt"
CREATE_NO_WINDOW = 0x08000000

# Scheitert ein Import (Datei fehlt, lib unvollständig), gibt es hier noch kein Log und kein
# Meldungsfenster. Deshalb nur merken, main() meldet es sichtbar.
IMPORT_FEHLER = ""
try:
    import kunden as kundentabelle          # noqa: E402
    import rechnung_lesen                   # noqa: E402
    import versand                          # noqa: E402
except Exception as _ex:                    # noqa: BLE001
    IMPORT_FEHLER = "%s: %s" % (type(_ex).__name__, str(_ex)[:200])

HOST = "127.0.0.1"
PORT = 47821
MAX_DATEIEN = 500
MAX_ANFRAGE = 64 * 1024
MAX_PASSWORT = 200
TOKEN_MARKE = b'<meta name="rv-token" content="">'
SEITE = "Rechnungsversand.html"

ORDNER_DIALOG = (
    "import sys, tkinter\n"
    "from tkinter import filedialog\n"
    "w = tkinter.Tk(); w.withdraw(); w.attributes('-topmost', True)\n"
    "p = filedialog.askdirectory(title='Ordner mit den Rechnungen', mustexist=True)\n"
    "sys.stdout.buffer.write((p or '').encode('utf-8'))\n"
)

# Unter Windows: der Ordner-Dialog von Windows selbst (das mitgelieferte Python hat kein tkinter).
# Fester Text ohne Eingaben von außen, der Pfad kommt als UTF-8-Bytes zurück.
# Exit 0 = gewählt oder abgebrochen (dann keine Ausgabe), Exit 3 = der Dialog selbst ging nicht.
ORDNER_DIALOG_PS = (
    "$ErrorActionPreference = 'Stop'\n"
    "try {\n"
    "  Add-Type -AssemblyName System.Windows.Forms\n"
    "  $f = New-Object System.Windows.Forms.Form -Property @{TopMost=$true; ShowInTaskbar=$false}\n"
    "  $d = New-Object System.Windows.Forms.FolderBrowserDialog\n"
    "  $d.Description = 'Ordner mit den Rechnungen'\n"
    "  $d.ShowNewFolderButton = $false\n"
    "  if ($d.ShowDialog($f) -eq [System.Windows.Forms.DialogResult]::OK) {\n"
    "    $b = [System.Text.Encoding]::UTF8.GetBytes($d.SelectedPath)\n"
    "    $o = [Console]::OpenStandardOutput(); $o.Write($b, 0, $b.Length); $o.Flush()\n"
    "  }\n"
    "  exit 0\n"
    "} catch { exit 3 }\n"
)


def dialog_befehl(windows=None):
    """Befehl und Startflags für das Auswahlfenster. Unter Windows ohne Konsolenfenster."""
    if windows is None:
        windows = os.name == "nt"
    if windows:
        ps = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32",
                          "WindowsPowerShell", "v1.0", "powershell.exe")
        kodiert = base64.b64encode(ORDNER_DIALOG_PS.encode("utf-16-le")).decode("ascii")
        return [ps, "-NoProfile", "-STA", "-EncodedCommand", kodiert], CREATE_NO_WINDOW
    return [sys.executable, "-c", ORDNER_DIALOG], 0


class StartFehler(Exception):
    """Der Start wird mit dieser Meldung abgebrochen (sichtbar, nie still)."""


def ist_installiert(programmordner):
    """Per Setup installiert? Marke im Programmordner ODER das mitgelieferte Python daneben."""
    return (os.path.isfile(os.path.join(programmordner, INSTALL_MARKE))
            or os.path.isfile(os.path.join(os.path.dirname(programmordner), "python", "pythonw.exe")))


def lokaler_appdata_ordner(umgebung):
    """%LOCALAPPDATA% des angemeldeten Kontos: erst von Windows selbst, sonst aus der Umgebung."""
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes
            puffer = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
            # CSIDL_LOCAL_APPDATA = 0x1c, SHGFP_TYPE_CURRENT = 0
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x1c, None, 0, puffer) == 0 and puffer.value:
                return puffer.value
        except Exception:
            pass
    return umgebung.get("LOCALAPPDATA", "")


def datenwurzel(programmordner, appdata, windows):
    """Wo Einstellungen, Kundentabelle und daten/ liegen.

    Per Setup installiert unter Windows: <appdata>\\Rechnungsversand. Ist der Ordner dort nicht
    bestimmbar, wird NICHT auf den Programmordner ausgewichen (den ersetzt jedes Update),
    sondern der Start abgebrochen. Ohne Setup wie bisher im Programmordner.
    """
    if windows and ist_installiert(programmordner):
        if not appdata or not os.path.isabs(appdata):
            raise StartFehler("Windows nennt keinen Datenordner (LOCALAPPDATA). Der Rechnungsversand startet "
                              "nicht, damit keine Daten im Programmordner landen.")
        return os.path.join(appdata, "Rechnungsversand")
    return programmordner


UEBERNAHME_OFFEN = "uebernahme-offen.txt"
MUTEX_NAME = "Local\\RechnungsversandLaeuft"
_MUTEX = []


def mutex_halten():
    """Benannte Windows-Sperre, an der das Setup erkennt, dass das Programm läuft (auch über python.exe)."""
    if os.name != "nt":
        return
    try:
        import ctypes
        griff = ctypes.windll.kernel32.CreateMutexW(None, False, MUTEX_NAME)
        if griff:
            _MUTEX.append(griff)
    except Exception:
        pass


# Kennung im Antwortkopf. Die Fassung ohne Setup meldet sich nur mit "Rechnungsversand": läuft sie
# noch auf dem Port, gilt sie deshalb als fremd, und die neue Fassung öffnet nicht deren Seite.
KENNUNG = "Rechnungsversand/" + VERSION


def ist_eigener_dienst(port, wartezeit=3):
    """Antwortet auf dem Port ein Rechnungsversand dieser Fassung? (Kennung im Kopf, Token-Stelle in der Seite)"""
    import http.client
    try:
        c = http.client.HTTPConnection(HOST, port, timeout=wartezeit)
        c.request("GET", "/", headers={"Host": "%s:%d" % (HOST, port)})
        r = c.getresponse()
        koerper = r.read(200000)
        c.close()
    except (OSError, http.client.HTTPException):
        return False
    return (r.status == 200 and (r.getheader("Server") or "").strip() == KENNUNG
            and b'name="rv-token"' in koerper)


def meldung_zeigen(text, fehler=False):
    """Schreibt die Meldung ins Fenster bzw. ins Log. Ohne Konsole unter Windows zusätzlich als Meldungsfenster."""
    try:
        print(text)
    except Exception:      # volles Laufwerk o.ä.: das Meldungsfenster muss trotzdem kommen
        pass
    if OHNE_KONSOLE and os.name == "nt":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, "Rechnungsversand", 0x10 if fehler else 0x40)
        except Exception:
            pass


# pythonw.exe (Start über die Verknüpfung) hat kein Fenster: dann gibt es sys.stdout nicht.
OHNE_KONSOLE = sys.stdout is None or sys.stderr is None


def ausgabe_ins_log(daten):
    """Ohne Konsole gehen Ausgaben und Fehlerspuren nach daten/dienst.log (über 1 MB wird neu begonnen)."""
    pfad = os.path.join(daten, "dienst.log")
    try:
        os.makedirs(daten, exist_ok=True)
        if os.path.isfile(pfad) and os.path.getsize(pfad) > 1024 * 1024:
            os.replace(pfad, pfad + ".alt")
        f = open(pfad, "a", encoding="utf-8", buffering=1)
        gut = True
    except OSError:
        f = open(os.devnull, "w", encoding="utf-8")
        gut = False
    sys.stdout = f
    sys.stderr = f
    return gut

EINSTELLUNGEN_VORLAGE = """; Rechnungsversand, Einstellungen
; Nach einer Änderung das Programm beenden und neu starten.
; Das Passwort steht hier NICHT. Es wird bei jedem Versand im Programm eingetippt.

[absender]
; So steht der Absender beim Kunden, z.B. name = Tankstelle Muster GmbH
name =
; Die E-Mail-Adresse der Station, von der die Rechnungen verschickt werden.
adresse =

[smtp]
; Vorgabe für web.de. benutzer leer lassen heißt: dieselbe Adresse wie oben.
server = smtp.web.de
port = 587
sicherheit = starttls
benutzer =

[versand]
; Pause zwischen zwei Mails in Sekunden (web.de bremst, wenn es zu schnell geht).
pause_sekunden = 3
; ja = jede Mail geht als Blindkopie auch an die eigene Adresse (Beleg im Posteingang).
kopie_an_absender = ja
"""


class Fehler(Exception):
    def __init__(self, status, text):
        Exception.__init__(self, text)
        self.status, self.text = status, text


def jetzt():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def atomar_schreiben(ziel, roh):
    tmp = "%s.tmp-%s" % (ziel, secrets.token_hex(4))
    with open(tmp, "wb") as f:
        f.write(roh)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, ziel)


def lies_einstellungen(pfad):
    """-> (einst, fehlerliste). einst ist immer vollständig, bei Fehlern mit Vorgaben."""
    e = {"name": "", "adresse": "", "server": "smtp.web.de", "port": 587, "sicherheit": "starttls",
         "benutzer": "", "pause": 3.0, "kopie": True}
    fehler = []
    if not os.path.exists(pfad):
        try:
            with open(pfad, "w", encoding="utf-8", newline="\r\n") as f:
                f.write(EINSTELLUNGEN_VORLAGE)
        except OSError:
            return e, ["einstellungen.ini fehlt und lässt sich nicht anlegen"]
    cp = configparser.ConfigParser(interpolation=None)
    try:
        with open(pfad, "r", encoding="utf-8-sig") as f:
            cp.read_file(f)
    except (OSError, UnicodeDecodeError, configparser.Error) as ex:
        return e, ["einstellungen.ini ist nicht lesbar (%s)" % type(ex).__name__]
    hole = lambda s, k, d="": cp.get(s, k, fallback=d).strip()
    e["name"] = hole("absender", "name")[:120]
    e["adresse"] = hole("absender", "adresse")
    e["server"] = hole("smtp", "server", "smtp.web.de")
    e["sicherheit"] = hole("smtp", "sicherheit", "starttls").lower()
    e["benutzer"] = hole("smtp", "benutzer") or e["adresse"]
    if not e["name"] or re.search("[\\x00-\\x1f\\x7f\"]", e["name"]):
        fehler.append("einstellungen.ini: Absender-Name fehlt oder enthält Sonderzeichen")
    if not kundentabelle.mail_ok(e["adresse"]):
        fehler.append("einstellungen.ini: unter [absender] fehlt eine gültige adresse")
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
    if not e["benutzer"] or re.search(r"[\x00-\x20\x7f]", e["benutzer"]) or len(e["benutzer"]) > 254:
        fehler.append("einstellungen.ini: benutzer ist ungültig")
    try:
        e["pause"] = float(hole("versand", "pause_sekunden", "3").replace(",", "."))
        if not 0 <= e["pause"] <= 120:
            raise ValueError
    except ValueError:
        e["pause"] = 3.0
        fehler.append("einstellungen.ini: pause_sekunden muss zwischen 0 und 120 liegen")
    kopie = hole("versand", "kopie_an_absender", "ja").lower()
    if kopie in ("ja", "j", "1", "true"):
        e["kopie"] = True
    elif kopie in ("nein", "n", "0", "false"):
        e["kopie"] = False
    else:
        fehler.append("einstellungen.ini: kopie_an_absender muss ja oder nein sein")
    return e, fehler


class Kern:
    """Der ganze Zustand des Programms. Alle Zugriffe über self.schloss."""

    def __init__(self, daten, einst_pfad, kunden_pfad, start_ordner=""):
        self.daten, self.einst_pfad, self.kunden_pfad = daten, einst_pfad, kunden_pfad
        self.schloss = threading.RLock()
        self.dialog_schloss = threading.Lock()
        self.beendet = False          # nach "Programm beenden" startet kein Versand mehr
        self.einst, self.einst_fehler = lies_einstellungen(einst_pfad)
        self.protokoll = versand.Protokoll(os.path.join(daten, "versandprotokoll.csv"))
        self.mailtext_pfad = os.path.join(daten, "mailtext.json")
        self.zustand_pfad = os.path.join(daten, "zustand.json")
        self.ordner = ""
        self.rechnungen = []          # öffentliche Sicht, Reihenfolge wie im Ordner
        self.intern = {}              # id -> alles, was zum Senden gebraucht wird
        self.kunden_probleme = []
        self.kunden_anzahl = 0
        self.eingelesen = ""
        self.lese_fehler = ""
        self.lauf = {"aktiv": False, "test": False, "gesamt": 0, "erledigt": 0,
                     "ergebnisse": [], "fehler": "", "ende": ""}
        self.abbruch = threading.Event()
        if start_ordner:
            self.ordner = start_ordner
        else:
            try:
                with open(self.zustand_pfad, "r", encoding="utf-8") as f:
                    o = json.load(f).get("ordner", "")
                if isinstance(o, str) and os.path.isabs(o) and os.path.isdir(o):
                    self.ordner = o
            except (OSError, ValueError, AttributeError):
                pass
        if self.ordner:
            try:
                self.einlesen()
            except Fehler as e:
                self.lese_fehler = e.text

    # ----- Mailtext -----

    def mailtext(self):
        try:
            with open(self.mailtext_pfad, "r", encoding="utf-8") as f:
                m = json.load(f)
            if (isinstance(m, dict) and m.get("freigegeben") is True
                    and not versand.pruefe_vorlage(m.get("betreff"), m.get("text"))):
                return {"betreff": m["betreff"], "text": m["text"], "freigegeben": True,
                        "gespeichert": str(m.get("gespeichert", ""))[:19]}
        except (OSError, ValueError):
            pass
        return {"betreff": versand.VORSCHLAG_BETREFF, "text": versand.VORSCHLAG_TEXT,
                "freigegeben": False, "gespeichert": ""}

    def mailtext_speichern(self, betreff, text):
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

    # ----- Ordner und Einlesen -----

    def ordner_waehlen(self):
        if not self.dialog_schloss.acquire(blocking=False):
            raise Fehler(409, "Das Auswahlfenster ist schon offen (evtl. hinter dem Browser).")
        try:
            with self.schloss:
                if self.lauf["aktiv"]:
                    raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
                if self.beendet:
                    raise Fehler(409, "Das Programm wird gerade beendet.")
            try:
                befehl, flags = dialog_befehl()
                erg = subprocess.run(befehl, stdout=subprocess.PIPE, stdin=subprocess.DEVNULL,
                                     stderr=subprocess.DEVNULL, timeout=900, creationflags=flags)
            except (OSError, subprocess.SubprocessError):
                raise Fehler(500, "Das Auswahlfenster ließ sich nicht öffnen.")
            if erg.returncode != 0:
                raise Fehler(500, "Das Auswahlfenster meldet einen Fehler (Code %d). Einzelheiten kennt Windows, "
                                  "bitte Bescheid geben." % erg.returncode)
            pfad = erg.stdout.decode("utf-8", "replace").strip()
            if not pfad:
                return False
            pfad = os.path.abspath(pfad)
            if not os.path.isdir(pfad):
                raise Fehler(400, "Der gewählte Ordner ist nicht erreichbar.")
            with self.schloss:
                # Während das Fenster offen war, kann ein anderer Tab gesendet oder beendet haben.
                if self.lauf["aktiv"]:
                    raise Fehler(409, "Inzwischen läuft ein Versand. Der Ordner bleibt, wie er war.")
                # Beendet kann es hier nicht sein: beenden() wird abgewiesen, solange das Fenster offen ist.
                self.ordner = pfad
                try:
                    atomar_schreiben(self.zustand_pfad, json.dumps({"ordner": pfad}).encode("utf-8"))
                except OSError:
                    pass
                self.einlesen()
            return True
        finally:
            self.dialog_schloss.release()

    def _dateien(self):
        try:
            namen = sorted(os.listdir(self.ordner), key=lambda n: n.lower())
        except OSError as e:
            raise Fehler(400, "Ordner nicht lesbar (%s). Steckt der Stick noch?" % (e.strerror or "Fehler"))
        pdfs = [n for n in namen if n.lower().endswith(".pdf") and not n.startswith((".", "~$"))]
        if len(pdfs) > MAX_DATEIEN:
            raise Fehler(400, "Im Ordner liegen mehr als %d PDFs. Bitte je Monat einen Ordner." % MAX_DATEIEN)
        return pdfs

    def _bewerte(self, name, erg, kunden, staende):
        """Leser-Ergebnis + Kundentabelle + Protokoll -> (öffentlich, intern)."""
        fehler, hinweise = list(erg["fehler"]), list(erg["hinweise"])
        kunde = kunden.get(erg["kundennummer"]) if erg["kundennummer"] else None
        lesbar = not fehler
        if lesbar:
            if kunde is None:
                fehler.append("Kunde %s steht nicht (oder nicht gültig) in der Kundentabelle" % erg["kundennummer"])
            elif not kunde["versand"]:
                fehler.append("Kunde %s: Versand steht in der Tabelle auf nein" % kunde["nr"])
            elif kunde["name"]:
                auf_rechnung = " ".join(erg["empfaenger"]).casefold()
                worte = [w for w in re.split(r"[^0-9a-zäöüß]+", kunde["name"].casefold()) if len(w) >= 3]
                if worte and not any(w in auf_rechnung for w in worte):
                    hinweise.append("Name in der Tabelle (%s) steht nicht auf der Rechnung (%s)"
                                    % (kunde["name"], ", ".join(erg["empfaenger"])[:80] or "kein Name gefunden"))
        prot_status, prot_zeile = "", None
        if erg["sha256"]:
            try:
                prot_status, prot_zeile = self.protokoll.stand_von(
                    erg["rechnungsnummer"], erg["datum"], erg["sha256"], staende)
            except RuntimeError as e:
                fehler.append(str(e))
        if fehler:
            status = "klaeren"
        elif prot_status in versand.BLOCKIERT:
            status = prot_status
        else:
            status = "bereit"
            if prot_status == "fehlgeschlagen":
                hinweise.append("letzter Versuch am %s fehlgeschlagen: %s"
                                % (prot_zeile["zeit"], prot_zeile["meldung"] or "ohne Meldung"))
        # In der Kennung steckt auch, an wen es geht. Ändert sich die Kundentabelle, wird die
        # Kennung eines alten Browser-Tabs ungültig (409) und niemand sendet an eine Adresse,
        # die er nicht gesehen hat.
        zuordnung = json.dumps(kunde, sort_keys=True, ensure_ascii=True) if kunde else ""
        kennung = hashlib.sha256((name + "\0" + erg["sha256"] + "\0" + zuordnung)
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
        }
        return oeffentlich, {"name": name, "erg": erg, "kunde": kunde, "status": status, "lesbar": lesbar}

    def einlesen(self):
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Bitte warten.")
            self._einlesen()

    def _einlesen(self):
        self.lese_fehler = ""
        kunden, probleme = kundentabelle.lies_kunden(self.kunden_pfad)
        self.kunden_probleme, self.kunden_anzahl = probleme, len(kunden)
        self.rechnungen, self.intern = [], {}
        self.eingelesen = jetzt()
        if not self.ordner:
            return
        ergebnisse = [(n, rechnung_lesen.lies_rechnung(os.path.join(self.ordner, n))) for n in self._dateien()]
        je_nummer = {}
        for n, erg in ergebnisse:
            if erg["rechnungsnummer"] and erg["datum"]:
                je_nummer.setdefault((erg["rechnungsnummer"], erg["datum"]), []).append(n)
        for n, erg in ergebnisse:
            andere = [x for x in je_nummer.get((erg["rechnungsnummer"], erg["datum"]), []) if x != n]
            if andere:
                erg["fehler"].append("dieselbe Rechnungsnummer steht auch in: %s" % ", ".join(andere)[:160])
        staende = self.protokoll.staende()
        for n, erg in ergebnisse:
            o, i = self._bewerte(n, erg, kunden, staende)
            self.rechnungen.append(o)
            self.intern[o["id"]] = i

    def beenden(self):
        """Sperrt neue Sendeläufe. Während eines Versands wird nicht beendet."""
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Gerade läuft ein Versand. Erst abwarten oder abbrechen.")
            if self.dialog_schloss.locked():
                raise Fehler(409, "Das Auswahlfenster für den Ordner ist noch offen. Bitte erst dort wählen oder abbrechen.")
            self.beendet = True

    def kunden_oeffnen(self):
        try:
            kundentabelle.vorlage_anlegen(self.kunden_pfad)
            if sys.platform.startswith("win"):
                os.startfile(self.kunden_pfad)  # noqa: fester Pfad, keine Eingabe von außen
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", self.kunden_pfad])
        except OSError as e:
            raise Fehler(500, "Kundentabelle ließ sich nicht öffnen (%s)" % (e.strerror or "Fehler"))

    # ----- Senden -----

    def senden_starten(self, ids, erneut, passwort, test):
        with self.schloss:
            if self.lauf["aktiv"]:
                raise Fehler(409, "Es läuft schon ein Versand.")
            if self.beendet:
                raise Fehler(409, "Das Programm wird gerade beendet.")
            if self.einst_fehler:
                raise Fehler(400, "Erst die Einstellungen in Ordnung bringen: " + self.einst_fehler[0])
            if not isinstance(passwort, str) or not passwort or len(passwort) > MAX_PASSWORT:
                raise Fehler(400, "Bitte das Mail-Passwort eintippen.")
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
                grund = self.protokoll.pruefe_schreibbar()
                if grund:
                    raise Fehler(409, grund)
            self.abbruch.clear()
            self.lauf = {"aktiv": True, "test": bool(test), "gesamt": len(ids), "erledigt": 0,
                         "ergebnisse": [], "fehler": "", "ende": ""}
            auftrag = [(i, self.intern[i]) for i in ids]
            ordner = self.ordner
        try:
            self._starte_faden(self._lauf, (auftrag, set(erneut), passwort, bool(test), text, ordner))
        except Exception:
            with self.schloss:
                self.lauf["aktiv"] = False
                self.lauf["fehler"] = "Der Versand ließ sich nicht starten."
                self.lauf["ende"] = jetzt()
            raise Fehler(500, "Der Versand ließ sich nicht starten. Bitte noch einmal versuchen.")

    def _starte_faden(self, ziel, argumente):
        threading.Thread(target=ziel, daemon=True, args=argumente).start()

    def _melde(self, name, status, meldung, empfaenger=""):
        with self.schloss:
            self.lauf["ergebnisse"].append({"datei": name, "status": status, "meldung": meldung,
                                           "empfaenger": empfaenger})
            self.lauf["erledigt"] += 1

    def _lauf(self, auftrag, erneut, passwort, test, text, ordner):
        e = self.einst
        sender = None
        schluss = ""
        try:
            sender = versand.Sender(e["server"], e["port"], e["sicherheit"], e["benutzer"], passwort)
            del passwort
            try:
                sender.verbinden()
            except (versand.AnmeldeFehler, versand.VerbindungsFehler) as ex:
                schluss = str(ex)
                return
            kunden, _ = (kundentabelle.lies_kunden(self.kunden_pfad) if not test else ({}, []))
            erste = True
            for kennung, r in auftrag:
                if not erste and e["pause"] > 0:
                    self.abbruch.wait(e["pause"])   # Abbrechen weckt die Pause sofort
                erste = False
                if self.abbruch.is_set():   # nach der Pause prüfen, nicht davor
                    schluss = "Abgebrochen. Der Rest wurde nicht gesendet."
                    break
                name, alt = r["name"], r["erg"]
                roh, grund = rechnung_lesen.datei_bytes(os.path.join(ordner, name))
                if roh is None:
                    self._melde(name, "ausgelassen", "Datei nicht mehr lesbar: %s" % grund)
                    continue
                if hashlib.sha256(roh).hexdigest() != alt["sha256"]:
                    self._melde(name, "ausgelassen", "Datei hat sich seit dem Einlesen geändert. Bitte neu einlesen.")
                    continue
                if test:
                    kunde = r["kunde"] or {"anrede": kundentabelle.STANDARD_ANREDE, "name": "", "nr": alt["kundennummer"]}
                    empfaenger, alle = [e["adresse"]], [e["adresse"]]
                else:
                    kunde = kunden.get(alt["kundennummer"])
                    if kunde != r["kunde"] or not kunde or not kunde["versand"]:
                        self._melde(name, "ausgelassen", "Kundentabelle hat sich geändert. Bitte neu einlesen.")
                        continue
                    empfaenger = list(kunde["mails"])
                    alle = empfaenger + ([e["adresse"]] if e["kopie"] and e["adresse"] not in empfaenger else [])
                    try:
                        stand, _z = self.protokoll.stand_von(alt["rechnungsnummer"], alt["datum"], alt["sha256"])
                    except RuntimeError as ex:
                        schluss = "%s Versand angehalten." % ex
                        break
                    if stand in versand.BLOCKIERT and kennung not in erneut:
                        self._melde(name, "ausgelassen", "steht im Protokoll schon als %s" % stand)
                        continue
                werte = versand.werte_fuer(alt, kunde, e["name"])
                betreff = versand.fuelle(text["betreff"], werte)
                if test:
                    betreff = "[TEST] " + betreff
                try:
                    msg = versand.mail_bauen(e["name"], e["adresse"], empfaenger, betreff,
                                             versand.fuelle(text["text"], werte), roh, name)
                except ValueError as ex:
                    self._melde(name, "ausgelassen", "Mail ließ sich nicht bauen: %s" % ex)
                    continue
                zeile = dict(rechnungsnummer=alt["rechnungsnummer"], rechnungsdatum=alt["datum"],
                             kundennummer=alt["kundennummer"], kundenname=kunde["name"],
                             empfaenger=", ".join(empfaenger), betrag=alt["betrag"], datei=name,
                             sha256=alt["sha256"])
                if not test:
                    try:
                        self.protokoll.schreibe(status="begonnen", meldung="", **zeile)
                    except OSError:
                        schluss = "Das Versandprotokoll lässt sich nicht schreiben. Versand angehalten, bevor %s rausging." % name
                        break
                status, meldung = sender.senden(msg, e["adresse"], alle, empfaenger)
                if not test:
                    try:
                        self.protokoll.schreibe(status=status, meldung=meldung, **zeile)
                    except OSError:
                        self._melde(name, "unklar", "Ausgang (%s) ließ sich nicht ins Protokoll schreiben" % status,
                                    ", ".join(empfaenger))
                        schluss = "Das Versandprotokoll lässt sich nicht schreiben. Versand angehalten."
                        break
                    if status == "gesendet":
                        meldung = self._archiviere(name, roh, alt["sha256"]) or meldung
                self._melde(name, status, meldung, ", ".join(empfaenger))
                if not sender.verbunden():
                    try:
                        sender.verbinden()
                    except (versand.AnmeldeFehler, versand.VerbindungsFehler) as ex:
                        schluss = "%s Der Rest wurde nicht gesendet." % ex
                        break
        except Exception as ex:  # nie still sterben: der Lauf muss sichtbar enden
            schluss = "Unerwarteter Fehler (%s). Versand angehalten." % type(ex).__name__
        finally:
            try:
                if sender is not None:
                    sender.schliessen()
            except Exception:
                pass
            with self.schloss:
                self.lauf["aktiv"] = False
                self.lauf["fehler"] = schluss
                self.lauf["ende"] = jetzt()
                try:
                    self._einlesen()
                except Fehler as ex:
                    self.lese_fehler = ex.text
                except Exception as ex:
                    self.lese_fehler = "Neu einlesen nach dem Versand ging nicht (%s)" % type(ex).__name__

    def _archiviere(self, name, roh, sha):
        """Kopie der gesendeten PDF ablegen. -> Hinweistext bei Problem, sonst ''."""
        try:
            ziel_ordner = os.path.join(self.daten, "archiv", datetime.date.today().strftime("%Y-%m"))
            os.makedirs(ziel_ordner, exist_ok=True)
            sauber = re.sub(r"[^A-Za-z0-9ÄÖÜäöüß._ -]", "_", name)[:120] or "rechnung.pdf"
            ziel = os.path.join(ziel_ordner, sauber)
            if os.path.exists(ziel):
                with open(ziel, "rb") as f:
                    if f.read() == roh:
                        return ""
                ziel = os.path.join(ziel_ordner, "%s_%s.pdf" % (sauber[:-4], sha[:8]))
            atomar_schreiben(ziel, roh)
            return ""
        except OSError:
            return "gesendet, aber die Archivkopie ließ sich nicht ablegen"

    def stand(self):
        with self.schloss:
            _, prot_fehler = self.protokoll.lies() if not self.lauf["aktiv"] else ([], None)
            e = self.einst
            return {
                "ordner": self.ordner, "eingelesen": self.eingelesen, "lese_fehler": self.lese_fehler,
                "rechnungen": self.rechnungen,
                "kunden": {"anzahl": self.kunden_anzahl, "probleme": self.kunden_probleme[:50],
                           "datei": os.path.basename(self.kunden_pfad)},
                "einstellungen": {"name": e["name"], "adresse": e["adresse"], "server": e["server"],
                                  "kopie": e["kopie"], "fehler": self.einst_fehler},
                "mailtext": dict(self.mailtext(), platzhalter=list(versand.PLATZHALTER)),
                "lauf": dict(self.lauf, ergebnisse=list(self.lauf["ergebnisse"])),
                "protokoll_fehler": prot_fehler or "",
                "version": VERSION, "datenordner": os.path.dirname(self.daten),
            }


def baue_handler(kern, token, port):
    erlaubt = ("%s:%d" % (HOST, port), "localhost:%d" % port)
    herkunft = tuple("http://" + h for h in erlaubt)
    token_b = token.encode("ascii")

    class Handler(http.server.BaseHTTPRequestHandler):
        server_version = KENNUNG
        sys_version = ""
        timeout = 15

        def log_message(self, fmt, *args):
            pass

        def _antwort(self, status, body, typ):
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

        def _json(self, status, obj):
            self._antwort(status, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                          "application/json; charset=utf-8")

        def _pruefe(self, api):
            host = self.headers.get("Host", "")
            if host not in erlaubt:
                raise Fehler(403, "falscher Host")
            o = self.headers.get("Origin")
            if o is not None and o != "http://" + host:
                raise Fehler(403, "fremde Herkunft")
            sfs = self.headers.get("Sec-Fetch-Site")
            if api:
                if sfs is not None and sfs != "same-origin":
                    raise Fehler(403, "fremde Herkunft")
                t = self.headers.get("X-RV-Token", "").encode("utf-8", "surrogateescape")
                if not secrets.compare_digest(t, token_b):
                    raise Fehler(403, "Token fehlt oder falsch. Seite neu laden.")
            elif sfs not in (None, "none", "same-origin"):
                raise Fehler(403, "fremde Herkunft")

        def _sicher(self, arbeit):
            try:
                arbeit()
            except Fehler as e:
                self._json(e.status, {"fehler": e.text})
            except OSError as e:
                self._json(507, {"fehler": "Platte: %s" % (e.strerror or type(e).__name__)[:160]})
            except Exception as e:
                self._json(500, {"fehler": "interner Fehler (%s)" % type(e).__name__})

        def do_GET(self):
            self._sicher(self._get)

        def do_HEAD(self):
            self._sicher(self._get)

        def do_POST(self):
            self._sicher(self._post)

        def _get(self):
            if self.path == "/":
                self._pruefe(False)
                with open(os.path.join(ORDNER, SEITE), "rb") as f:
                    html = f.read()
                if html.count(TOKEN_MARKE) != 1:
                    raise Fehler(500, "%s hat keine Token-Stelle" % SEITE)
                self._antwort(200, html.replace(
                    TOKEN_MARKE, b'<meta name="rv-token" content="' + token_b + b'">'), "text/html; charset=utf-8")
            elif self.path == "/api/stand":
                self._pruefe(True)
                self._json(200, kern.stand())
            else:
                raise Fehler(404, "nicht gefunden")

        def _koerper(self):
            if self.headers.get("Content-Type", "").split(";")[0].strip().lower() != "application/json":
                raise Fehler(415, "nur JSON")
            try:
                laenge = int(self.headers.get("Content-Length", ""))
            except ValueError:
                raise Fehler(411, "Länge fehlt")
            if not 0 <= laenge <= MAX_ANFRAGE:
                raise Fehler(413, "Anfrage zu groß")
            try:
                obj = json.loads(self.rfile.read(laenge).decode("utf-8")) if laenge else {}
            except (ValueError, UnicodeDecodeError):
                raise Fehler(400, "kein gültiges JSON")
            if not isinstance(obj, dict):
                raise Fehler(400, "kein gültiges JSON")
            return obj

        def _post(self):
            wege = ("/api/ordner-waehlen", "/api/einlesen", "/api/mailtext", "/api/kunden-oeffnen",
                    "/api/senden", "/api/abbrechen", "/api/beenden")
            if self.path not in wege:
                raise Fehler(404, "nicht gefunden")
            self._pruefe(True)
            obj = self._koerper()
            if self.path == "/api/ordner-waehlen":
                gewaehlt = kern.ordner_waehlen()
                self._json(200, {"ok": True, "gewaehlt": gewaehlt})
            elif self.path == "/api/einlesen":
                kern.einlesen()
                self._json(200, {"ok": True})
            elif self.path == "/api/mailtext":
                kern.mailtext_speichern(obj.get("betreff"), obj.get("text"))
                self._json(200, {"ok": True})
            elif self.path == "/api/kunden-oeffnen":
                kern.kunden_oeffnen()
                self._json(200, {"ok": True})
            elif self.path == "/api/senden":
                kern.senden_starten(obj.get("ids"), obj.get("erneut", []), obj.get("passwort"),
                                    obj.get("test") is True)
                self._json(200, {"ok": True})
            elif self.path == "/api/beenden":
                kern.beenden()
                try:
                    self._json(200, {"ok": True})
                finally:
                    # Auch wenn die Antwort nicht mehr rausgeht (Tab schon zu): herunterfahren, sonst
                    # bliebe ein gesperrter Dienst unsichtbar zurück. shutdown() wartet auf
                    # serve_forever, darf also nicht in diesem Anfrage-Faden laufen.
                    threading.Thread(target=self.server.shutdown, daemon=True).start()
            else:
                kern.abbruch.set()
                self._json(200, {"ok": True})

    return Handler


class Server(http.server.ThreadingHTTPServer):
    daemon_threads = True
    # Unter Windows darf sich kein zweites Programm auf denselben Port setzen (dort erlaubt
    # SO_REUSEADDR genau das). Auf Mac und Linux braucht es SO_REUSEADDR, sonst sperrt ein
    # gerade beendeter Lauf den Port noch kurz, und zwei Lauscher lässt es dort ohnehin nicht zu.
    allow_reuse_address = os.name != "nt"

    def server_bind(self):
        if os.name == "nt":
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def main(argv):
    try:
        basis = datenwurzel(ORDNER, lokaler_appdata_ordner(os.environ), os.name == "nt")
    except StartFehler as ex:
        meldung_zeigen(str(ex), fehler=True)
        return 6
    port, daten, browser = PORT, os.path.join(basis, "daten"), True
    einst, kunden_pfad, start_ordner = os.path.join(basis, "einstellungen.ini"), os.path.join(basis, "kunden.xlsx"), ""
    i = 1
    try:  # Schalter nur für den Prüfstand
        while i < len(argv):
            if argv[i] == "--port":
                port = int(argv[i + 1]); i += 2
            elif argv[i] == "--daten":
                daten = os.path.abspath(argv[i + 1]); i += 2
            elif argv[i] == "--einstellungen":
                einst = os.path.abspath(argv[i + 1]); i += 2
            elif argv[i] == "--kunden":
                kunden_pfad = os.path.abspath(argv[i + 1]); i += 2
            elif argv[i] == "--ordner":
                start_ordner = os.path.abspath(argv[i + 1]); i += 2
            elif argv[i] == "--kein-browser":
                browser = False; i += 1
            else:
                raise ValueError(argv[i])
    except (ValueError, IndexError):
        if OHNE_KONSOLE:
            ausgabe_ins_log(daten)
        meldung_zeigen("Unbekannte oder unvollständige Angabe beim Start.", fehler=True)
        return 1
    # Vor allem anderen, auch vor dem Log: während einer offenen Übernahme darf im Datenordner
    # nichts angelegt oder offen gehalten werden (das Setup verschiebt dort gleich Ordner).
    if os.path.exists(os.path.join(os.path.dirname(daten), UEBERNAHME_OFFEN)):
        meldung_zeigen("Die Übernahme aus der alten Fassung ist nicht abgeschlossen. Der Rechnungsversand startet "
                       "erst danach, damit keine Rechnung doppelt verschickt wird.\n\n"
                       "Bitte das Setup noch einmal ausführen und die Übernahme abschließen.", fehler=True)
        return 7
    log_gut = True
    if OHNE_KONSOLE:
        log_gut = ausgabe_ins_log(daten)
    print("Rechnungsversand %s (%s)" % (VERSION, time.strftime("%Y-%m-%d %H:%M:%S")))
    print("================")
    try:
        return _starten(port, daten, browser, einst, kunden_pfad, start_ordner)
    except Exception as ex:
        import traceback
        try:
            traceback.print_exc()
        except Exception:
            pass
        wo = ("Einzelheiten stehen in %s." % os.path.join(daten, "dienst.log") if log_gut
              else "Das Log unter %s ließ sich nicht schreiben. Fehler: %s" % (daten, type(ex).__name__))
        meldung_zeigen("Der Rechnungsversand konnte nicht starten. " + wo, fehler=True)
        return 5


PORT_VERSUCHE = 5


def seite_oeffnen(url):
    """Browser öffnen. Geht das nicht, liefe das Programm unsichtbar: dann die Adresse sichtbar nennen."""
    try:
        gut = webbrowser.open(url)
    except Exception:
        gut = False
    if not gut:
        meldung_zeigen("Der Browser ließ sich nicht öffnen. Der Rechnungsversand läuft trotzdem.\n\n"
                       "Bitte im Browser diese Adresse eingeben: %s" % url)
    return gut


def _starten(port, daten, browser, einst, kunden_pfad, start_ordner):
    if sys.version_info < (3, 9):
        meldung_zeigen("Python ist zu alt (mindestens 3.9 nötig).", fehler=True)
        return 1
    if IMPORT_FEHLER:
        meldung_zeigen("Das Programm ist unvollständig (%s). Bitte neu installieren." % IMPORT_FEHLER, fehler=True)
        return 4
    try:
        import pypdf, openpyxl  # noqa: F401
    except ImportError as e:
        meldung_zeigen("Der Ordner lib ist unvollständig (%s). Bitte das Programm neu installieren." % str(e)[:120],
                       fehler=True)
        return 4
    os.makedirs(daten, exist_ok=True)
    try:
        kundentabelle.vorlage_anlegen(kunden_pfad)
    except OSError:
        pass
    url = "http://%s:%d/" % (HOST, port)
    srv = None
    for versuch in range(PORT_VERSUCHE):
        try:
            # Erst den Port belegen: läuft das Programm schon, wird hier abgewiesen, bevor etwas gelesen wird.
            srv = Server((HOST, port), http.server.BaseHTTPRequestHandler)
            break
        except OSError:
            # Normalfall beim zweiten Klick auf die Verknüpfung: unser Programm läuft schon.
            # Aber nur dann die Seite öffnen, wenn dort wirklich ein Rechnungsversand antwortet.
            if ist_eigener_dienst(port):
                print("Das Programm läuft schon. Die Seite wird geöffnet.")
                if browser:
                    seite_oeffnen(url)
                return 2
            time.sleep(0.7)   # kurz nach dem Beenden gibt Windows den Port manchmal noch nicht frei
    if srv is None:
        meldung_zeigen("Der Rechnungsversand kann nicht starten: Die Adresse %s ist von einem anderen Programm "
                       "belegt.\n\nLäuft noch die alte Fassung (schwarzes Fenster „Rechnungen versenden“)? Dann "
                       "dieses Fenster schließen und noch einmal starten. Sonst hilft meistens ein Neustart des PCs."
                       % url, fehler=True)
        return 3
    mutex_halten()
    srv.RequestHandlerClass = baue_handler(Kern(daten, einst, kunden_pfad, start_ordner),
                                           secrets.token_urlsafe(32), port)
    print("Läuft. Adresse: %s   Daten: %s" % (url, daten))
    if not OHNE_KONSOLE:
        print("Dieses Fenster offen lassen, solange mit dem Programm gearbeitet wird.")
        print("Nicht hineinklicken. Zum Beenden: im Browser auf Programm beenden oder Fenster schließen.")
    sys.stdout.flush()
    if browser:
        seite_oeffnen(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
    print("Beendet.")
    sys.stdout.flush()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
