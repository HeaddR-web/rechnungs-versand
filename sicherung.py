"""Rechnungsversand, Teil 6: automatische doppelte Sicherung (nur lokale Version).

Alles wird an zwei Orten gesichert, ohne dass jemand daran denken muss:
- Ort 1: fester Ordner auf diesem PC, außerhalb des Datenordners. Wird von selbst angelegt.
- Ort 2: vom Benutzer gewählt. Ein normaler Ordner reicht (z. B. unter Dokumente oder in OneDrive);
         ein USB-Stick, eine zweite Festplatte oder ein Netzlaufwerk gehen auch.

Was dort liegt:
- Staende\\…zip   Kunden, Einstellungen, Mailtext, Versandprotokoll. Je Änderung ein neuer Stand.
                  Die letzten 60 bleiben, dazu der letzte jedes Monats.
- Archiv\\…pdf    Kopie jeder gesendeten Rechnung. Kommt nur dazu, wird nie gelöscht oder überschrieben.
- Monatssicherungen\\…zip   Je Kalendermonat eine eigene ZIP: der Stand (Kunden, Einstellungen, Mailtext,
                  Versandprotokoll) und alle in diesem Monat gesendeten Rechnungen. Wird nie gelöscht.
                  Die Datei des laufenden Monats wächst mit; ist der Monat vorbei, bleibt sie, wie sie ist.
Jede Kopie wird nach dem Schreiben zurückgelesen und verglichen.

Ein Ort gilt nur, wenn dort unsere Kennung liegt: Ein anderer USB-Stick mit demselben Laufwerks-
buchstaben wird nicht stillschweigend beschrieben. Fehlt der Ort, wird das angezeigt; beim nächsten
Mal wird alles nachgeholt. Eine gespeicherte Anmeldung (zugang.dat) wird nie mitgesichert.
"""
from __future__ import annotations

import datetime
import hashlib
import io
import json
import os
import re
import secrets
import threading
import zipfile
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from dienst import Kern

ORDNERNAME = "Rechnungsversand-Sicherung"
MARKE = "sicherung-kennung.txt"
KONFIG = "sicherung.json"
MAX_STAENDE = 60
TAKT = 600                # Sekunden zwischen zwei Prüfungen, ob sich etwas geändert hat
P_STAND = re.compile(r"^Rechnungsversand-Stand-(\d{4}-\d{2})-\d{2}_\d{6}\.zip$")
MONATE = "Monatssicherungen"
P_MONAT = re.compile(r"^\d{4}-\d{2}$")           # Unterordner des Archivs: Monat des Versands
NICHT = {"zugang.dat", "versand-laeuft.json", KONFIG}

ANLEITUNG = """SO STELLEN SIE ALLES WIEDER HER

Zum Beispiel nach einem Defekt oder auf einem neuen PC:

1. Rechnungsversand installieren, einmal starten und wieder schließen.
   Danach eine halbe Minute warten.
2. Den Ordner Dokumente\\Rechnungsversand öffnen. Das ist der Datenordner.
   (Im Programm: Einstellungen > Daten und Sicherung > Datenordner öffnen)
3. Hier im Ordner "Staende" die neueste ZIP-Datei mit Rechtsklick >
   "Alle extrahieren" in den Datenordner entpacken. Vorhandene Dateien ersetzen.
4. Hier den Inhalt von "Archiv" in den Ordner "archiv" im Datenordner kopieren.
   Gibt es den Ordner dort noch nicht, einen neuen Ordner "archiv" anlegen.
5. Rechnungsversand starten. Das Mail-Passwort wird nie gespeichert:
   Sie tippen es beim nächsten Versand wie gewohnt ein.
6. Unter Einstellungen > Daten und Sicherung den zweiten Sicherungsort
   neu auswählen.

WICHTIG: Immer die neueste ZIP-Datei nehmen. Ein alter Stand kennt die danach
gesendeten Rechnungen nicht, sie könnten dann doppelt rausgehen.

ZUSÄTZLICH: MONATSSICHERUNGEN
Im Ordner "Monatssicherungen" liegt für jeden Monat eine eigene ZIP-Datei.
Darin stecken der Stand (Kunden, Einstellungen, Mailtext, Versandprotokoll)
und alle Rechnungen, die in diesem Monat verschickt wurden. Diese Dateien
werden nie gelöscht. Sie sind die Reserve, falls "Staende" oder "Archiv"
einmal beschädigt sind: Stand aus der neuesten Monats-ZIP in den Datenordner
entpacken, die Ordner "archiv" aus allen Monats-ZIPs dazukopieren.
"""


def _nicht_lesbar(fehler: OSError) -> None:
    """Für os.walk: Ein nicht lesbarer Ordner ist ein Fehler der Sicherung und wird nicht still übersprungen."""
    raise fehler


class OrtFehler(Exception):
    """Text, der so in der Oberfläche steht."""


def _jetzt() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _normal(p: str) -> str:
    return os.path.normcase(os.path.abspath(p))


def _liegt_in(p: str, ordner: str) -> bool:
    try:
        return os.path.commonpath([_normal(p), _normal(ordner)]) == _normal(ordner)
    except ValueError:            # anderes Laufwerk
        return False


def gleiche_platte(a: str, b: str) -> bool:
    """Gleicher Laufwerksbuchstabe/Netzpfad? (OneDrive zählt als anderer Ort: Es liegt zusätzlich in der Cloud.)"""
    cloud = os.environ.get("OneDrive")
    if cloud and _liegt_in(b, cloud):
        return False
    return os.path.splitdrive(_normal(a))[0] == os.path.splitdrive(_normal(b))[0]


def _schreiben_geprueft(ziel: str, roh: bytes) -> None:
    """Schreiben, zurücklesen, vergleichen – erst dann gilt die Datei."""
    tmp = "%s.tmp-%s" % (ziel, secrets.token_hex(4))
    try:
        with open(tmp, "wb") as f:
            f.write(roh)
            f.flush()
            os.fsync(f.fileno())
        with open(tmp, "rb") as f:
            if f.read() != roh:
                raise OSError("Kopie stimmt nicht mit dem Original überein")
        os.replace(tmp, ziel)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


class Sicherung:
    def __init__(self, kern: Kern, ort1: str) -> None:
        self.kern, self.daten, self.wunsch1 = kern, os.path.abspath(kern.daten), os.path.abspath(ort1)
        self.konfig_pfad = os.path.join(self.daten, KONFIG)
        self.schloss = threading.RLock()        # Einstellungen und Status
        self.arbeit = threading.Lock()          # immer nur ein Sicherungslauf
        self.wecker = threading.Event()
        self.status: dict[str, dict[str, str]] = {"1": {}, "2": {}}
        try:
            with open(self.konfig_pfad, encoding="utf-8") as f:
                k = json.load(f)
        except (OSError, ValueError):
            k = {}
        k = k if isinstance(k, dict) else {}
        kennung = k.get("kennung")
        self.kennung = kennung if isinstance(kennung, str) and re.match(r"^[0-9a-f]{16}$", kennung) else secrets.token_hex(8)
        self.orte = {"1": "", "2": ""}
        for nr in ("1", "2"):
            p = k.get("ort" + nr)
            if isinstance(p, str) and os.path.isabs(p):
                self.orte[nr] = p
            s = k.get("status" + nr)
            if isinstance(s, dict):
                self.status[nr] = {x: str(s.get(x, "")) for x in ("zeit", "finger", "stand")}

    # ----- Einstellungen -----

    def _merken(self) -> None:
        with self.schloss:
            k = {"kennung": self.kennung, "ort1": self.orte["1"], "ort2": self.orte["2"],
                 "status1": self.status["1"], "status2": self.status["2"]}
            roh = json.dumps(k, ensure_ascii=False, indent=1).encode("utf-8")
            try:
                _schreiben_geprueft(self.konfig_pfad, roh)
            except OSError:
                pass

    def _marke(self, ordner: str) -> str:
        try:
            with open(os.path.join(ordner, MARKE), encoding="utf-8") as f:
                return f.read(200).split("\n")[0].strip()
        except (OSError, ValueError):
            return ""

    def _anlegen(self, eltern: str) -> str:
        """Sicherungsordner unter eltern anlegen (oder den eigenen wiederfinden). Fremde Sicherungen bleiben unberührt."""
        for name in (ORDNERNAME, "%s-%s" % (ORDNERNAME, self.kennung[:6])):
            ziel = os.path.join(eltern, name)
            if os.path.isdir(ziel) and os.listdir(ziel):
                if self._marke(ziel) == self.kennung:
                    return ziel
                continue
            os.makedirs(ziel, exist_ok=True)
            _schreiben_geprueft(os.path.join(ziel, MARKE), (self.kennung + "\n").encode("utf-8"))
            return ziel
        raise OSError("Ordner %s ist schon anders belegt" % ORDNERNAME)

    def ort2_setzen(self, gewaehlt: str) -> None:
        """Zweiten Sicherungsort festlegen und gleich dorthin sichern."""
        gewaehlt = os.path.abspath(gewaehlt)
        if not os.path.isdir(gewaehlt):
            raise OrtFehler("Der gewählte Ordner ist nicht erreichbar.")
        # Wer den Sicherungsordner selbst noch einmal auswählt, meint ihn (nicht einen Ordner darin).
        if os.path.basename(gewaehlt.rstrip("\\/")).startswith(ORDNERNAME) and self._marke(gewaehlt) == self.kennung:
            gewaehlt = os.path.dirname(gewaehlt.rstrip("\\/"))
        if _liegt_in(gewaehlt, self.daten):
            raise OrtFehler("Dieser Ordner liegt im Datenordner. Bitte einen anderen Ordner wählen.")
        ort1 = self.orte["1"] or os.path.join(self.wunsch1, ORDNERNAME)
        if _liegt_in(gewaehlt, ort1) or _normal(gewaehlt) == _normal(os.path.dirname(ort1)):
            raise OrtFehler("Dort liegt schon die erste Sicherung. Bitte einen anderen Ordner wählen.")
        try:
            ziel = self._anlegen(gewaehlt)
        except OSError as e:
            raise OrtFehler("In diesen Ordner lässt sich nicht schreiben (%s)." % (e.strerror or e)) from e
        with self.schloss:
            vorher = self.orte["2"], self.status["2"]
            self.orte["2"], self.status["2"] = ziel, {}
        self.sichern()
        with self.schloss:
            s = self.status["2"]
            if not s.get("zeit") or s.get("fehler"):      # keine vollständige Kopie: gilt nicht als eingerichtet
                self.orte["2"], self.status["2"] = vorher
                grund = s.get("fehler") or "Gerade läuft ein Versand. Bitte danach noch einmal auswählen."
            else:
                grund = ""
        self._merken()
        if grund:
            raise OrtFehler(grund)

    def info(self) -> list[dict[str, Any]]:
        """Für die Oberfläche."""
        with self.schloss:
            aus = []
            for nr in ("1", "2"):
                s = self.status[nr]
                aus.append({"nr": int(nr), "ort": self.orte[nr], "zeit": s.get("zeit", ""), "fehler": s.get("fehler", ""),
                            "gleiche_platte": bool(nr == "2" and self.orte[nr] and gleiche_platte(self.daten, self.orte[nr]))})
            return aus

    # ----- Sichern -----

    def _klein(self, im_lauf: bool = False) -> dict[str, bytes] | None:
        """Alle Dateien außer dem Archiv, auf einmal gelesen (unter dem Schloss des Programms: kein halber Stand).
        im_lauf: in der langen Pause eines Versands, da schreibt gerade niemand ins Protokoll."""
        aus = {}
        with self.kern.schloss:
            if self.kern.lauf["aktiv"] and not im_lauf:
                return None
            for wurzel, ordner, dateien in os.walk(self.daten, onerror=_nicht_lesbar):
                if _normal(wurzel) == _normal(self.daten):
                    ordner[:] = [o for o in ordner if o.lower() != "archiv"]
                for d in dateien:
                    if d.lower() in NICHT or ".tmp-" in d or d.endswith(".tmp") or d.startswith((".ordnerwahl-", "~$")):
                        continue
                    voll = os.path.join(wurzel, d)
                    with open(voll, "rb") as f:
                        aus[os.path.relpath(voll, self.daten)] = f.read()
        return aus

    def _archiv_abgleichen(self, ziel: str) -> None:
        quelle = os.path.join(self.daten, "archiv")
        if not os.path.isdir(quelle):
            return
        for wurzel, _o, dateien in os.walk(quelle, onerror=_nicht_lesbar):
            rel = os.path.relpath(wurzel, quelle)
            zo = os.path.join(ziel, "Archiv") if rel == "." else os.path.join(ziel, "Archiv", rel)
            for d in dateien:
                if ".tmp-" in d:
                    continue
                von, nach = os.path.join(wurzel, d), os.path.join(zo, d)
                if os.path.isfile(nach) and os.path.getsize(nach) == os.path.getsize(von):
                    continue
                with open(von, "rb") as f:
                    roh = f.read()
                if os.path.exists(nach):      # gleicher Name, anderer Inhalt: beides behalten
                    stamm, endung = os.path.splitext(d)
                    nach = os.path.join(zo, "%s_%s%s" % (stamm, hashlib.sha256(roh).hexdigest()[:8], endung))
                    if os.path.exists(nach):
                        continue
                os.makedirs(zo, exist_ok=True)
                _schreiben_geprueft(nach, roh)

    def _monate_abgleichen(self, ziel: str, klein: dict[str, bytes], finger: str) -> None:
        """Je Kalendermonat eine ZIP unter Monatssicherungen: Stand + die in diesem Monat gesendeten Rechnungen.
        Geschrieben wird nur, wenn etwas fehlt: Rechnungen des Monats, die in der ZIP noch nicht stehen, oder
        (nur im laufenden Monat) ein neuerer Stand. Gelöscht wird hier nie etwas."""
        quelle = os.path.join(self.daten, "archiv")
        heute = datetime.datetime.now().strftime("%Y-%m")
        monate = {heute}
        if os.path.isdir(quelle):
            monate.update(n for n in os.listdir(quelle) if P_MONAT.match(n) and os.path.isdir(os.path.join(quelle, n)))
        zo = os.path.join(ziel, MONATE)
        for monat in sorted(monate):
            rechnungen = {}                      # Name in der ZIP -> Pfad
            mo = os.path.join(quelle, monat)
            if os.path.isdir(mo):
                for wurzel, _o, dateien in os.walk(mo, onerror=_nicht_lesbar):
                    for d in dateien:
                        if ".tmp-" in d:
                            continue
                        voll = os.path.join(wurzel, d)
                        rechnungen["archiv/" + os.path.relpath(voll, quelle).replace("\\", "/")] = voll
            datei = os.path.join(zo, "Rechnungsversand-Monat-%s.zip" % monat)
            if os.path.isfile(datei):
                try:
                    with zipfile.ZipFile(datei) as z:
                        drin = {i.filename: i.file_size for i in z.infolist()}
                        marke = z.comment.decode("ascii", "replace")
                    vollstaendig = all(drin.get(n) == os.path.getsize(p) for n, p in rechnungen.items())
                    if vollstaendig and (monat != heute or marke == finger):
                        continue
                except (OSError, zipfile.BadZipFile):
                    pass                         # beschädigt: neu schreiben
            puffer = io.BytesIO()
            with zipfile.ZipFile(puffer, "w", zipfile.ZIP_DEFLATED) as z:
                for rel in sorted(klein):
                    z.writestr(rel.replace("\\", "/"), klein[rel])
                for n in sorted(rechnungen):
                    with open(rechnungen[n], "rb") as f:
                        z.writestr(n, f.read())
                z.comment = finger.encode("ascii")
            with zipfile.ZipFile(puffer) as z:
                if z.testzip() is not None:
                    raise OSError("die Monats-ZIP ist beschädigt")
            os.makedirs(zo, exist_ok=True)
            _schreiben_geprueft(datei, puffer.getvalue())

    @staticmethod
    def _aufraeumen(ordner: str) -> None:
        """Die letzten MAX_STAENDE behalten, davor je Monat den letzten."""
        monat = {n: m.group(1) for n in sorted(os.listdir(ordner)) if (m := P_STAND.match(n))}
        alt = list(monat)[:-MAX_STAENDE]
        monat_letzter = {m: n for n, m in monat.items()}      # sortiert, also gewinnt der jüngste
        for n in alt:
            if monat_letzter[monat[n]] != n:
                try:
                    os.remove(os.path.join(ordner, n))
                except OSError:
                    pass
        for n in os.listdir(ordner):          # Reste eines abgebrochenen Schreibvorgangs
            if n.startswith("Rechnungsversand-Stand-") and ".tmp-" in n:
                try:
                    os.remove(os.path.join(ordner, n))
                except OSError:
                    pass

    def _ein_ort(self, nr: str, klein: dict[str, bytes], finger: str) -> dict[str, Any]:
        if nr == "1" and not (self.orte["1"] and self._marke(self.orte["1"]) == self.kennung):
            self.orte["1"] = self._anlegen(self.wunsch1)
            self.status["1"] = {}
        ziel = self.orte[nr]
        if self._marke(ziel) != self.kennung:
            raise OrtFehler("Der Sicherungsort ist gerade nicht erreichbar. Gibt es den Ordner noch "
                           "(USB-Stick eingesteckt, Netzlaufwerk verbunden)?")
        so = os.path.join(ziel, "Staende")
        s = self.status[nr]
        if s.get("finger") != finger or not os.path.isfile(os.path.join(so, s.get("stand") or "?")):
            puffer = io.BytesIO()
            with zipfile.ZipFile(puffer, "w", zipfile.ZIP_DEFLATED) as z:
                for rel in sorted(klein):
                    z.writestr(rel.replace("\\", "/"), klein[rel])
            with zipfile.ZipFile(puffer) as z:      # erst prüfen, dann ablegen: kein kaputter Stand am Sicherungsort
                if z.testzip() is not None:
                    raise OSError("die ZIP-Datei ist beschädigt")
            os.makedirs(so, exist_ok=True)
            wann = datetime.datetime.now()
            while True:                             # nie einen vorhandenen Stand überschreiben (Uhr zurückgestellt)
                name = "Rechnungsversand-Stand-%s.zip" % wann.strftime("%Y-%m-%d_%H%M%S")
                if not os.path.exists(os.path.join(so, name)):
                    break
                wann += datetime.timedelta(seconds=1)
            _schreiben_geprueft(os.path.join(so, name), puffer.getvalue())
            # Sofort merken: Scheitert gleich das Archiv, entsteht nicht alle zehn Minuten derselbe Stand neu
            # (das würde mit der Zeit die älteren Stände verdrängen).
            with self.schloss:
                self.status[nr].update(finger=finger, stand=name)
            _schreiben_geprueft(os.path.join(ziel, "So stellen Sie alles wieder her.txt"),
                                ANLEITUNG.replace("\n", "\r\n").encode("utf-8-sig"))
            s = {"finger": finger, "stand": name}
            self._aufraeumen(so)
        self._archiv_abgleichen(ziel)
        self._monate_abgleichen(ziel, klein, finger)
        return {"finger": s["finger"], "stand": s["stand"], "zeit": _jetzt(), "fehler": ""}

    def sichern(self, im_lauf: bool = False) -> bool:
        """Beide Orte sichern. Wirft nie; Fehler stehen im Status. -> True, wenn beide Kopien aktuell sind."""
        with self.arbeit:
            try:
                klein = self._klein(im_lauf)
            except OSError as e:       # z. B. kunden.xlsx gerade in Excel gesperrt: beim nächsten Mal
                klein, grund = None, "Eine Datei ist gerade gesperrt (%s)." % (e.strerror or "Fehler")
                with self.schloss:
                    for nr in ("1", "2"):
                        if self.orte[nr]:
                            self.status[nr]["fehler"] = grund
                return False
            if klein is None:          # Versand läuft: danach wird ohnehin gesichert
                return False
            q = hashlib.sha256()
            for rel in sorted(klein):
                q.update(rel.encode("utf-8") + b"\0" + hashlib.sha256(klein[rel]).digest())
            finger = q.hexdigest()
            gut = True
            for nr in ("1", "2"):
                if nr == "2" and not self.orte["2"]:
                    gut = False
                    continue
                try:
                    neu = self._ein_ort(nr, klein, finger)
                    with self.schloss:
                        self.status[nr] = neu
                except OrtFehler as e:
                    gut = False
                    self.status[nr]["fehler"] = str(e)
                except Exception as e:  # noqa: BLE001 (nie abstürzen, sondern sichtbar machen)
                    gut = False
                    grund = getattr(e, "strerror", None) or str(e) or type(e).__name__
                    self.status[nr]["fehler"] = "Sichern ging nicht: %s" % grund[:160]
            self._merken()
            return gut

    # ----- im Hintergrund -----

    def anstossen(self) -> None:
        self.wecker.set()

    def starten(self) -> None:
        threading.Thread(target=self._schleife, daemon=True).start()

    def _schleife(self) -> None:
        while True:
            self.sichern()
            self.wecker.wait(TAKT)
            self.wecker.clear()

    def beim_beenden(self, hoechstens: float = 20) -> None:
        """Letzte Sicherung vor dem Programmende. Hängt ein Netzlaufwerk, wird nicht ewig gewartet."""
        t = threading.Thread(target=self.sichern, daemon=True)
        t.start()
        t.join(hoechstens)
