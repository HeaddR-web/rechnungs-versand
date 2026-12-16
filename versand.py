# -*- coding: utf-8 -*-
"""Rechnungsversand, Teil 3: Mail bauen, senden, Protokoll führen.

Drei Dinge, bewusst getrennt:
- Mailtext: Vorlage mit Platzhaltern in geschweiften Klammern. Unbekannte Platzhalter
  werden beim Speichern abgelehnt, damit nie "{rechnungsnumer}" beim Kunden ankommt.
- Sender: eine SMTP-Verbindung je Stapel. Ausgang je Mail ist einer von drei Werten:
    gesendet       der Server hat die Mail für alle Kundenadressen angenommen
    fehlgeschlagen der Server hat klar abgelehnt, es ging nichts raus
    unklar         Abbruch mittendrin oder nur ein Teil der Empfänger angenommen
  "unklar" wird nie von selbst noch einmal gesendet.
- Protokoll (versandprotokoll.csv): der EINE Ort, der sagt, was schon raus ist. Vor jedem
  Senden kommt eine Zeile "begonnen", danach die Zeile mit dem Ausgang. Steht nur
  "begonnen" da (Absturz, Strom weg), gilt die Rechnung als unklar.

Das Passwort wird nur an Sender übergeben, nie gespeichert, nie in Meldungen geschrieben.
"""
import csv
import datetime
import io
import os
import re
import smtplib
import socket
import ssl
from email.message import EmailMessage
from email.utils import formatdate, make_msgid

PLATZHALTER = ("anrede", "name", "kundennummer", "rechnungsnummer", "rechnungsdatum",
               "zeitraum", "betrag", "absender")
_KLAMMER = re.compile(r"\{([^{}]*)\}")
_STEUER = re.compile("[\\x00-\\x08\\x0b\\x0c\\x0e-\\x1f\\x7f\\u0085\\u2028\\u2029]")
MAX_BETREFF = 200
MAX_TEXT = 5000

VORSCHLAG_BETREFF = "Rechnung {rechnungsnummer} vom {rechnungsdatum}, {absender}"
VORSCHLAG_TEXT = (
    "{anrede},\n\n"
    "im Anhang erhalten Sie Ihre Rechnung Nr. {rechnungsnummer} vom {rechnungsdatum} "
    "für den Zeitraum {zeitraum}.\n\n"
    "Rechnungsbetrag: {betrag} EUR\n"
    "Kundennummer: {kundennummer}\n\n"
    "Bei Fragen zur Rechnung erreichen Sie uns unter dieser E-Mail-Adresse.\n\n"
    "Mit freundlichen Grüßen\n"
    "{absender}\n"
)

SPALTEN = ("zeit", "status", "rechnungsnummer", "rechnungsdatum", "kundennummer", "kundenname",
           "empfaenger", "betrag", "datei", "sha256", "meldung")
STATUS = ("begonnen", "gesendet", "fehlgeschlagen", "unklar")
BLOCKIERT = ("gesendet", "unklar")   # Ergebnis von stand_von, das ein neues Senden sperrt


# ---------- Mailtext ----------

def pruefe_vorlage(betreff, text):
    """-> Liste von Fehlern (leer = in Ordnung)."""
    fehler = []
    if not isinstance(betreff, str) or not isinstance(text, str):
        return ["Betreff und Text müssen Text sein"]
    if not betreff.strip():
        fehler.append("Betreff ist leer")
    if not text.strip():
        fehler.append("Text ist leer")
    if len(betreff) > MAX_BETREFF:
        fehler.append("Betreff ist länger als %d Zeichen" % MAX_BETREFF)
    if len(text) > MAX_TEXT:
        fehler.append("Text ist länger als %d Zeichen" % MAX_TEXT)
    if re.search("[\\r\\n]", betreff) or _STEUER.search(betreff):
        fehler.append("Betreff enthält einen Zeilenumbruch oder Steuerzeichen")
    if _STEUER.search(text):
        fehler.append("Text enthält Steuerzeichen")
    for teil in (betreff, text):
        for name in _KLAMMER.findall(teil):
            if name not in PLATZHALTER:
                fehler.append("unbekannter Platzhalter {%s}" % name[:30])
        rest = _KLAMMER.sub("", teil)
        if "{" in rest or "}" in rest:
            fehler.append("einzelne geschweifte Klammer ohne Gegenstück")
    return sorted(set(fehler))


def fuelle(vorlage, werte):
    """Ersetzt {platzhalter}. Eingesetzte Werte werden nicht noch einmal ersetzt."""
    return _KLAMMER.sub(lambda m: str(werte.get(m.group(1), m.group(0))), vorlage)


def werte_fuer(rechnung, kunde, absender_name):
    zeitraum = ("%s bis %s" % (rechnung["von"], rechnung["bis"])) if rechnung.get("von") else rechnung["datum"]
    return {
        "anrede": kunde["anrede"], "name": kunde["name"], "kundennummer": rechnung["kundennummer"],
        "rechnungsnummer": rechnung["rechnungsnummer_anzeige"], "rechnungsdatum": rechnung["datum"],
        "zeitraum": zeitraum, "betrag": rechnung["betrag"], "absender": absender_name,
    }


def mail_bauen(absender_name, absender_adresse, empfaenger, betreff, text, pdf_bytes, pdf_name):
    for wert in [absender_name, absender_adresse, betreff, pdf_name] + list(empfaenger):
        if re.search("[\\r\\n]", wert) or _STEUER.search(wert):
            raise ValueError("Zeilenumbruch in einem Kopffeld der Mail")
    if not empfaenger:
        raise ValueError("kein Empfänger")
    msg = EmailMessage()
    msg["From"] = '"%s" <%s>' % (absender_name.replace("\\", "").replace('"', ""), absender_adresse)
    msg["To"] = ", ".join(empfaenger)
    msg["Subject"] = betreff
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=absender_adresse.rsplit("@", 1)[-1])
    msg.set_content(text)
    msg.add_attachment(pdf_bytes, maintype="application", subtype="pdf", filename=pdf_name)
    return msg


# ---------- Sender ----------

class AnmeldeFehler(Exception):
    pass


class VerbindungsFehler(Exception):
    pass


LOKAL = ("127.0.0.1", "localhost")


class Sender:
    """Eine SMTP-Verbindung. server/port/sicherheit kommen aus einstellungen.ini."""

    def __init__(self, server, port, sicherheit, benutzer, passwort, zeitlimit=30):
        if sicherheit not in ("starttls", "ssl", "keine"):
            raise VerbindungsFehler("einstellungen.ini: sicherheit muss starttls oder ssl sein")
        if sicherheit == "keine" and server not in LOKAL:
            raise VerbindungsFehler("unverschlüsselt ist nur für Tests auf diesem PC erlaubt")
        self.server, self.port, self.sicherheit = server, int(port), sicherheit
        self.benutzer, self._passwort, self.zeitlimit = benutzer, passwort, zeitlimit
        self._smtp = None

    def verbinden(self):
        self.schliessen()
        try:
            if self.sicherheit == "ssl":
                s = smtplib.SMTP_SSL(self.server, self.port, timeout=self.zeitlimit,
                                     context=ssl.create_default_context())
            else:
                s = smtplib.SMTP(self.server, self.port, timeout=self.zeitlimit)
                s.ehlo()
                if self.sicherheit == "starttls":
                    s.starttls(context=ssl.create_default_context())
                    s.ehlo()
        except (OSError, smtplib.SMTPException) as e:
            raise VerbindungsFehler("Mailserver %s nicht erreichbar (%s)" % (self.server, type(e).__name__))
        try:
            s.login(self.benutzer, self._passwort)
        except smtplib.SMTPAuthenticationError as e:
            _still(s.close)
            raise AnmeldeFehler("Anmeldung abgelehnt (Code %s). Passwort prüfen, und ob in web.de "
                                "unter Einstellungen, POP3/IMAP Abruf, der Zugriff erlaubt ist (schaltet sich nach langer Pause ab)." % e.smtp_code)
        except (OSError, smtplib.SMTPException) as e:
            _still(s.close)
            raise VerbindungsFehler("Anmeldung nicht möglich (%s)" % type(e).__name__)
        self._smtp = s

    def senden(self, msg, absender_adresse, alle_empfaenger, kunden_empfaenger=None):
        """-> (status, meldung). Wirft nie.

        kunden_empfaenger: die Adressen, auf die es ankommt (ohne die Kopie an uns selbst).
        Nimmt der Server keine davon an, ist die Rechnung nicht beim Kunden: "fehlgeschlagen".
        """
        if self._smtp is None:
            return "fehlgeschlagen", "keine Verbindung zum Mailserver"
        try:
            abgelehnt = self._smtp.send_message(msg, from_addr=absender_adresse, to_addrs=list(alle_empfaenger))
        except smtplib.SMTPRecipientsRefused as e:
            return "fehlgeschlagen", "alle Empfänger abgelehnt: " + _kurz(", ".join(sorted(e.recipients)))
        except smtplib.SMTPSenderRefused as e:
            return "fehlgeschlagen", "Absender abgelehnt (Code %s)" % e.smtp_code
        except smtplib.SMTPDataError as e:
            return "fehlgeschlagen", "Server hat die Mail abgelehnt (Code %s)" % e.smtp_code
        except (smtplib.SMTPServerDisconnected, socket.timeout, ssl.SSLError, OSError) as e:
            self._smtp = None
            return "unklar", "Verbindung beim Senden abgebrochen (%s)" % type(e).__name__
        except smtplib.SMTPException as e:
            self._smtp = None
            return "unklar", "unerwartete Antwort des Servers (%s)" % type(e).__name__
        if abgelehnt:
            liste = _kurz(", ".join(sorted(abgelehnt)))
            kunden = list(kunden_empfaenger) if kunden_empfaenger is not None else list(alle_empfaenger)
            if all(k in abgelehnt for k in kunden):
                return "fehlgeschlagen", "Adresse des Kunden abgelehnt: " + liste
            if any(k in abgelehnt for k in kunden):
                return "unklar", "nur ein Teil angenommen, abgelehnt: " + liste
            return "gesendet", "beim Kunden angekommen, nur die Kopie wurde abgelehnt: " + liste
        return "gesendet", ""

    def verbunden(self):
        return self._smtp is not None

    def schliessen(self):
        if self._smtp is not None:
            _still(self._smtp.quit)
            self._smtp = None
        return None


def _still(f):
    try:
        f()
    except Exception:
        pass


def _kurz(text, n=200):
    return text if len(text) <= n else text[:n] + " ..."


# ---------- Protokoll ----------

def _zelle(wert):
    """Schutz gegen Formeln, wenn das Protokoll in Excel geöffnet wird."""
    t = _STEUER.sub(" ", str(wert)).replace("\n", " ").replace("\r", " ")
    return "'" + t if t[:1] in ("=", "+", "-", "@", "\t") else t


def schluessel(rechnungsnummer, datum):
    return "%s|%s" % (rechnungsnummer, datum)


class Protokoll:
    def __init__(self, pfad):
        self.pfad = pfad

    def pruefe_schreibbar(self):
        """-> None oder Fehlertext. Legt die Datei mit Kopfzeile an, wenn sie fehlt."""
        try:
            if not os.path.exists(self.pfad):
                with open(self.pfad, "x", encoding="utf-8-sig", newline="") as f:
                    csv.writer(f, delimiter=";").writerow(SPALTEN)
                    f.flush()
                    os.fsync(f.fileno())
                return None
            _, fehler = self.lies()
            if fehler:
                return fehler
            with open(self.pfad, "a", encoding="utf-8", newline="") as f:
                f.flush()
                os.fsync(f.fileno())
        except PermissionError:
            return "Das Versandprotokoll ist gesperrt. Bitte in Excel schließen."
        except OSError as e:
            return "Das Versandprotokoll lässt sich nicht schreiben (%s)" % (e.strerror or type(e).__name__)
        return None

    def schreibe(self, **felder):
        """Hängt eine Zeile an. Wirft OSError, wenn es nicht geht."""
        felder.setdefault("zeit", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        puffer = io.StringIO()
        csv.writer(puffer, delimiter=";", lineterminator="\r\n").writerow(
            [_zelle(felder.get(s, "")) for s in SPALTEN])
        with open(self.pfad, "a", encoding="utf-8", newline="") as f:
            f.write(puffer.getvalue())
            f.flush()
            os.fsync(f.fileno())

    def lies(self):
        """-> (zeilen, fehler). Zeilen als dicts in Dateireihenfolge."""
        if not os.path.exists(self.pfad):
            return [], None
        try:
            with open(self.pfad, "r", encoding="utf-8-sig", newline="") as f:
                roh = list(csv.reader(f, delimiter=";"))
        except PermissionError:
            return [], "Das Versandprotokoll ist gesperrt. Bitte in Excel schließen."
        except (OSError, UnicodeDecodeError, csv.Error) as e:
            return [], "Das Versandprotokoll ist nicht lesbar (%s)" % type(e).__name__
        if not roh:
            return [], ("Das Versandprotokoll ist leer (beschädigt?). Wurde noch nie etwas gesendet, "
                        "die Datei versandprotokoll.csv löschen. Sonst aus einer Sicherung zurückholen.")
        if tuple(roh[0]) != SPALTEN:
            return [], "Das Versandprotokoll hat eine fremde Kopfzeile (von Hand geändert?)"
        zeilen = []
        for nr, z in enumerate(roh[1:], 2):
            if not z:
                continue
            if len(z) != len(SPALTEN):
                return [], "Das Versandprotokoll ist in Zeile %d beschädigt" % nr
            zeile = {s: w.lstrip("'") if s in ("rechnungsnummer", "sha256", "status") else w
                     for s, w in zip(SPALTEN, z)}
            if zeile["status"] not in STATUS:
                return [], "Das Versandprotokoll hat in Zeile %d einen unbekannten Status" % nr
            zeilen.append(zeile)
        return zeilen, None

    def staende(self):
        """-> ({schluessel: [zeilen]}, {sha256: [zeilen]}, fehler), Zeilen in Dateireihenfolge."""
        zeilen, fehler = self.lies()
        nach_nr, nach_sha = {}, {}
        for z in zeilen:
            nach_nr.setdefault(schluessel(z["rechnungsnummer"], z["rechnungsdatum"]), []).append(z)
            if z["sha256"]:
                nach_sha.setdefault(z["sha256"], []).append(z)
        return nach_nr, nach_sha, fehler

    def stand_von(self, rechnungsnummer, datum, sha256, staende=None):
        """-> (status, zeile) aus dem Protokoll; status "" heißt: noch nie angefasst.

        Regel: Ging die Rechnung irgendwann einmal raus, bleibt sie "gesendet", auch wenn ein
        späterer Versuch scheitert. Sonst "unklar", wenn je ein Versuch unklar endete oder
        je ein "begonnen" ohne Ausgang blieb. Sonst der Ausgang der letzten Zeile.
        Wirft RuntimeError, wenn das Protokoll nicht lesbar ist (dann darf nichts raus).
        """
        nach_nr, nach_sha, fehler = staende if staende is not None else self.staende()
        if fehler:
            raise RuntimeError(fehler)
        gruppen = [g for g in (nach_nr.get(schluessel(rechnungsnummer, datum)), nach_sha.get(sha256)) if g]
        if not gruppen:
            return "", None
        for g in gruppen:
            for z in reversed(g):
                if z["status"] == "gesendet":
                    return "gesendet", z
        for g in gruppen:
            # Ein "begonnen" ohne Ausgang direkt danach ist ein abgerissener Versuch. Der bleibt
            # unklar, auch wenn ein späterer Versuch sauber scheitert.
            for i, z in enumerate(g):
                if z["status"] == "begonnen" and (i + 1 == len(g) or g[i + 1]["status"] == "begonnen"):
                    return "unklar", z
            for z in reversed(g):
                if z["status"] == "unklar":
                    return "unklar", z
        return gruppen[0][-1]["status"], gruppen[0][-1]
