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
from __future__ import annotations

import base64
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
from typing import Any, Callable, Optional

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

def pruefe_vorlage(betreff: object, text: object) -> list[str]:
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


def fuelle(vorlage: str, werte: dict[str, str]) -> str:
    """Ersetzt {platzhalter}. Eingesetzte Werte werden nicht noch einmal ersetzt."""
    return _KLAMMER.sub(lambda m: str(werte.get(m.group(1), m.group(0))), vorlage)


def werte_fuer(rechnung: dict[str, Any], kunde: dict[str, Any], absender_name: str) -> dict[str, str]:
    zeitraum = ("%s bis %s" % (rechnung["von"], rechnung["bis"])) if rechnung.get("von") else rechnung["datum"]
    return {
        "anrede": kunde["anrede"], "name": kunde["name"], "kundennummer": rechnung["kundennummer"],
        "rechnungsnummer": rechnung["rechnungsnummer_anzeige"], "rechnungsdatum": rechnung["datum"],
        "zeitraum": zeitraum, "betrag": rechnung["betrag"], "absender": absender_name,
    }


def mail_bauen(absender_name: str, absender_adresse: str, empfaenger: list[str], betreff: str, text: str,
               pdf_bytes: bytes, pdf_name: str) -> EmailMessage:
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
    # quoted-printable: Umlaute gehen als reines ASCII über die Leitung (kein undeklariertes 8bit)
    msg.set_content(text, cte="quoted-printable")
    msg.add_attachment(pdf_bytes, maintype="application", subtype="pdf", filename=pdf_name)
    return msg


# ---------- Sender ----------

class AnmeldeFehler(Exception):
    pass


class VerbindungsFehler(Exception):
    pass


LOKAL = ("127.0.0.1", "localhost")

# Viele Anbieter nehmen je Verbindung nur eine begrenzte Zahl Mails an (WEB.DE/GMX: 20, danach
# „451 Mails per session limit exceeded“). Deshalb vorsorglich nach so vielen Mails neu verbinden.
MAX_JE_VERBINDUNG = 10


class Sender:
    """Eine SMTP-Verbindung. server/port/sicherheit kommen aus einstellungen.ini."""

    def __init__(self, server: str, port: int, sicherheit: str, benutzer: str, passwort: str | None,
                 zeitlimit: int = 30, oauth_token: str | None = None) -> None:
        """passwort ODER oauth_token (Zugriffs-Token für SMTP XOAUTH2)."""
        if sicherheit not in ("starttls", "ssl", "keine"):
            raise VerbindungsFehler("einstellungen.ini: sicherheit muss starttls oder ssl sein")
        if sicherheit == "keine" and server not in LOKAL:
            raise VerbindungsFehler("unverschlüsselt ist nur für Tests auf diesem PC erlaubt")
        self.server, self.port, self.sicherheit = server, int(port), sicherheit
        self.benutzer, self._passwort, self.zeitlimit = benutzer, passwort or "", zeitlimit
        self._oauth = oauth_token
        self._smtp: smtplib.SMTP | None = None
        self.gebremst = False     # Anbieter hat vorübergehend abgelehnt (4xx): Lauf anhalten, später weiter
        self._in_sitzung = 0      # über die aktuelle Verbindung angenommene Mails
        self._vorlaeufig = False  # letzte Ablehnung war vorübergehend (4xx)

    def _anmelden_oauth(self, s: smtplib.SMTP) -> None:
        roh = ("user=%s\x01auth=Bearer %s\x01\x01" % (self.benutzer, self._oauth)).encode("utf-8")
        code, antwort = s.docmd("AUTH", "XOAUTH2 " + base64.b64encode(roh).decode("ascii"))
        if code == 334:      # Server schickt Fehlerdetails, will eine leere Zeile als Abschluss
            code, antwort = s.docmd("")
        if code != 235:
            _still(s.close)
            raise AnmeldeFehler("Anmeldung abgelehnt (Code %s). Bitte unter Einstellungen neu anmelden." % code)

    def _oeffnen(self) -> smtplib.SMTP:
        """Verbindung aufbauen (TLS), noch ohne Anmeldung. Schließt bei Fehlern alles wieder."""
        s: smtplib.SMTP | None = None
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
            return s
        except (OSError, smtplib.SMTPException) as e:
            if s is not None:
                _still(s.close)
            raise VerbindungsFehler("Mailserver %s nicht erreichbar (%s). Bitte Internetverbindung prüfen; "
                                    "sonst Server/Port unter Einstellungen kontrollieren." % (self.server, type(e).__name__)) from e

    def verbinden(self) -> None:
        self.schliessen()
        self._in_sitzung = 0
        if self._oauth:
            s = self._oeffnen()
            try:
                self._anmelden_oauth(s)
            except (OSError, smtplib.SMTPException) as e:
                _still(s.close)
                raise VerbindungsFehler("Anmeldung nicht möglich (%s)" % type(e).__name__) from e
            self._smtp = s
            return
        # Beim Kopieren aus Webseiten rutschen oft unsichtbare Zeichen mit (geschützte/schmale
        # Leerzeichen, Zero-Width-Zeichen, Zeilenumbruch) – die immer entfernen. Normale Leerzeichen
        # am Rand bleiben zuerst stehen (können zum Passwort gehören); lehnt der Server ab, wird
        # einmal ohne sie versucht. Google-App-Passwörter bestehen nur aus 16 Buchstaben.
        passwort = re.sub(r"^[\t\r\n\u00a0\u200b-\u200f\u2060\ufeff]+|[\t\r\n\u00a0\u200b-\u200f\u2060\ufeff]+$", "", self._passwort)
        if self.server == "smtp.gmail.com":
            passwort = re.sub(r"[^A-Za-z0-9]", "", passwort)
        versuche = [passwort] + ([passwort.strip(" ")] if passwort.strip(" ") != passwort and passwort.strip(" ") else [])
        for i, p in enumerate(versuche):
            try:
                self._smtp = self._anmelden(p)
                return
            except AnmeldeFehler:
                if i == len(versuche) - 1:
                    raise

    def _anmelden(self, passwort: str) -> smtplib.SMTP:
        s = self._oeffnen()
        try:
            # Nur EIN Verfahren versuchen: smtplib.login probiert nach einer Ablehnung weitere,
            # und Gmail legt dann auf – die echte Ablehnung ginge verloren.
            # AUTH PLAIN selbst gebaut, damit Passwörter mit Umlauten (UTF-8, RFC 4616) gehen.
            verfahren = (s.esmtp_features.get("auth") or "").upper().split()
            if "PLAIN" in verfahren:
                roh = ("\0%s\0%s" % (self.benutzer, passwort)).encode("utf-8")
                code, antwort = s.docmd("AUTH", "PLAIN " + base64.b64encode(roh).decode("ascii"))
                if code != 235:
                    raise smtplib.SMTPAuthenticationError(code, antwort)
            else:
                s.login(self.benutzer, passwort)
        except UnicodeError:
            _still(s.close)
            raise AnmeldeFehler("Das Passwort enthält Zeichen, die der Mailserver nicht annimmt. Bitte von Hand eintippen.") from None
        except smtplib.SMTPServerDisconnected:
            _still(s.close)
            raise AnmeldeFehler("Anmeldung abgelehnt (Server hat die Verbindung beendet). Passwort prüfen."
                                + (" Gmail braucht ein App-Passwort." if self.server == "smtp.gmail.com" else "")) from None
        except smtplib.SMTPAuthenticationError as e:
            _still(s.close)
            if self.server in ("smtp.web.de", "mail.gmx.net"):
                n = "WEB.DE" if self.server == "smtp.web.de" else "GMX"
                hilfe = ("Häufigste Ursachen bei %s: 1) Unter E-Mail → Einstellungen → „POP3/IMAP Abruf“ ist der Zugriff "
                         "nicht erlaubt (%s schaltet ihn nach längerer Nichtnutzung wieder aus). 2) Die Zwei-Faktor-Anmeldung "
                         "ist an – dann braucht es ein eigenes Passwort für E-Mail-Programme aus den %s-Sicherheitseinstellungen."
                         % (n, n, n))
            elif self.server == "smtp.gmail.com":
                hilfe = ("Gmail nimmt nur ein App-Passwort (16 Zeichen, myaccount.google.com/apppasswords), "
                         "nicht das normale Google-Passwort. Und: Absender-Adresse muss genau das Google-Konto sein.")
            else:
                hilfe = "Manche Anbieter verlangen ein eigenes App-Passwort."
            raise AnmeldeFehler("Anmeldung abgelehnt (Code %s). Passwort prüfen. %s" % (e.smtp_code, hilfe)) from e
        except (OSError, smtplib.SMTPException) as e:
            _still(s.close)
            raise VerbindungsFehler("Anmeldung nicht möglich (%s)" % type(e).__name__) from e
        return s

    def senden(self, msg: EmailMessage, absender_adresse: str, alle_empfaenger: list[str],
               kunden_empfaenger: list[str] | None = None) -> tuple[str, str]:
        """-> (status, meldung). Wirft nie.

        kunden_empfaenger: die Adressen, auf die es ankommt (ohne die Kopie an uns selbst).
        Nimmt der Server keine davon an, ist die Rechnung nicht beim Kunden: "fehlgeschlagen".
        """
        if self._smtp is None:
            return "fehlgeschlagen", "keine Verbindung zum Mailserver"
        if self._in_sitzung >= MAX_JE_VERBINDUNG:
            # Vorsorglich neu verbinden, bevor der Anbieter die Grenze je Verbindung zieht.
            fehler = self._neu_verbinden()
            if fehler:
                return "fehlgeschlagen", "Neue Verbindung zum Mailserver nicht möglich: %s" % fehler
        status, meldung = self._einmal(msg, absender_adresse, alle_empfaenger, kunden_empfaenger)
        if self._vorlaeufig and self._in_sitzung > 0:
            # Vorübergehend abgelehnt, obwohl diese Verbindung schon Mails angenommen hat: fast immer die
            # Grenze je Verbindung (WEB.DE: „Mails per session limit exceeded“). Der Server hat diese Mail
            # NICHT angenommen (4xx), also gefahrlos einmal über eine frische Verbindung wiederholen.
            if self._neu_verbinden():
                return status, meldung      # Verbindung ist zu; der Lauf meldet den Grund beim nächsten Verbinden
            status, meldung = self._einmal(msg, absender_adresse, alle_empfaenger, kunden_empfaenger)
        if self._vorlaeufig:
            self.gebremst = True            # auch die frische Verbindung lehnt ab: der Anbieter bremst wirklich
        return status, meldung

    def _neu_verbinden(self) -> str | None:
        """-> Fehlertext oder None."""
        try:
            self.verbinden()
            return None
        except (AnmeldeFehler, VerbindungsFehler) as e:
            self._smtp = None
            return str(e)

    def _einmal(self, msg: EmailMessage, absender_adresse: str, alle_empfaenger: list[str],
                kunden_empfaenger: list[str] | None) -> tuple[str, str]:
        self._vorlaeufig = False
        status, meldung = self._senden(msg, absender_adresse, alle_empfaenger, kunden_empfaenger)
        # Hat der Server die Verbindung von sich aus beendet (z. B. 421), merken – sonst hielte die
        # nächste Mail die tote Verbindung für lebendig und würde fälschlich als "unklar" gesperrt.
        if self._smtp is not None and getattr(self._smtp, "sock", None) is None:
            self._smtp = None
        if status == "gesendet" or (status == "unklar" and self._smtp is not None):
            self._in_sitzung += 1
        return status, meldung

    def _senden(self, msg: EmailMessage, absender_adresse: str, alle_empfaenger: list[str],
                kunden_empfaenger: list[str] | None) -> tuple[str, str]:
        assert self._smtp is not None      # sende() verbindet vorher
        try:
            abgelehnt = self._smtp.send_message(msg, from_addr=absender_adresse, to_addrs=list(alle_empfaenger))
        except smtplib.SMTPRecipientsRefused as e:
            codes = [c for c, _ in e.recipients.values()] if isinstance(e.recipients, dict) else []
            if codes and all(400 <= c < 500 for c in codes):
                self._vorlaeufig = True
                return "fehlgeschlagen", "Mailanbieter lehnt vorübergehend ab (Code %s): %s" % (codes[0], _serverText(e.recipients))
            return "fehlgeschlagen", "alle Empfänger abgelehnt: " + _kurz(", ".join(sorted(e.recipients)))
        except smtplib.SMTPSenderRefused as e:
            if 400 <= e.smtp_code < 500:
                self._vorlaeufig = True
                return "fehlgeschlagen", "Mailanbieter lehnt vorübergehend ab (Code %s): %s" % (e.smtp_code, _antwort(e.smtp_error))
            return "fehlgeschlagen", ("Absender abgelehnt (Code %s): %s. Die Absender-Adresse muss genau die Adresse "
                                      "des Postfachs sein." % (e.smtp_code, _antwort(e.smtp_error)))
        except smtplib.SMTPDataError as e:
            if 400 <= e.smtp_code < 500:
                self._vorlaeufig = True
                return "fehlgeschlagen", "Mailanbieter lehnt vorübergehend ab (Code %s): %s" % (e.smtp_code, _antwort(e.smtp_error))
            return "fehlgeschlagen", "Server hat die Mail abgelehnt (Code %s): %s" % (e.smtp_code, _antwort(e.smtp_error))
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
            return "gesendet", "vom Mailserver angenommen, nur die Kopie wurde abgelehnt: " + liste
        return "gesendet", ""

    def verbunden(self) -> bool:
        return self._smtp is not None

    def schliessen(self) -> None:
        if self._smtp is not None:
            _still(self._smtp.quit)
            self._smtp = None
        return None


def _still(f: Callable[[], Any]) -> None:
    try:
        f()
    except Exception:  # noqa: BLE001, S110 (Aufräumen darf den eigentlichen Fehler nicht verdecken)
        pass


class GmailSender:
    """Versand über die Gmail-Schnittstelle (users.messages.send) mit Berechtigung gmail.send.
    Gleiche Methoden wie Sender. Gesendete Mails landen bei Gmail automatisch unter „Gesendet“."""

    API = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"

    def __init__(self, konto: str, token: str, zeitlimit: int = 60, api: str | None = None) -> None:
        self.benutzer, self._token, self.zeitlimit = konto, token, zeitlimit
        self.api = api or self.API
        self.gebremst = False
        self.server = "gmail-api"

    def verbinden(self) -> None:
        if not self._token:
            raise AnmeldeFehler("Keine Google-Anmeldung. Bitte unter Einstellungen neu anmelden.")

    def verbunden(self) -> bool:
        return True

    def schliessen(self) -> None:
        return None

    def senden(self, msg: EmailMessage, absender_adresse: str, alle_empfaenger: list[str],
               kunden_empfaenger: list[str] | None = None) -> tuple[str, str]:
        import json
        import urllib.error
        import urllib.request
        sichtbar = {a.strip().lower() for a in (msg.get("To") or "").split(",")}
        verdeckt = [a for a in alle_empfaenger if a.lower() not in sichtbar]
        m = msg
        if verdeckt:
            import copy
            m = copy.deepcopy(msg)
            m["Bcc"] = ", ".join(verdeckt)
        roh = base64.urlsafe_b64encode(m.as_bytes()).decode("ascii")
        anfrage = urllib.request.Request(self.api, data=json.dumps({"raw": roh}).encode("ascii"), method="POST",
                                         headers={"Authorization": "Bearer " + self._token, "Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(anfrage, timeout=self.zeitlimit) as r:
                r.read(64 * 1024)
            return "gesendet", ""
        except urllib.error.HTTPError as e:
            try:
                grund = json.loads(e.read(64 * 1024).decode("utf-8")).get("error", {}).get("message", "")
            except Exception:  # noqa: BLE001 (fremde Antwort, der Statuscode reicht als Grund)
                grund = ""
            grund = _antwort(grund or str(e.code))
            if e.code in (401, 403):
                self.gebremst = True
                return "fehlgeschlagen", "Google lehnt den Zugang ab (%s): %s. Bitte unter Einstellungen neu anmelden." % (e.code, grund)
            if e.code == 429:
                self.gebremst = True
                return "fehlgeschlagen", "Google bremst gerade (zu viele Mails): %s" % grund
            if e.code >= 500:
                return "unklar", "Google-Fehler %s beim Senden: %s" % (e.code, grund)
            return "fehlgeschlagen", "Google hat die Mail abgelehnt (%s): %s" % (e.code, grund)
        except urllib.error.URLError as e:
            if isinstance(getattr(e, "reason", None), ConnectionRefusedError):
                return "fehlgeschlagen", "Google nicht erreichbar. Internetverbindung prüfen."
            return "unklar", "Verbindung beim Senden abgebrochen (%s)" % type(getattr(e, "reason", e)).__name__
        except (socket.timeout, OSError) as e:
            return "unklar", "Verbindung beim Senden abgebrochen (%s)" % type(e).__name__


def _kurz(text: str, n: int = 200) -> str:
    return text if len(text) <= n else text[:n] + " ..."


def _antwort(roh: bytes | str) -> str:
    """Server-Antwort lesbar und harmlos machen (kein Steuerzeichen, gekürzt)."""
    t = roh.decode("utf-8", "replace") if isinstance(roh, bytes) else str(roh or "")
    return _kurz(re.sub(r"[\x00-\x1f\x7f]+", " ", t).strip(), 160) or "ohne Begründung"


def _serverText(empfaenger: dict[str, Any]) -> str:
    try:
        return _antwort(next(iter(empfaenger.values()))[1])
    except (StopIteration, IndexError, TypeError, AttributeError):
        return "ohne Begründung"


# ---------- Protokoll ----------

def _zelle(wert: object) -> str:
    """Schutz gegen Formeln, wenn das Protokoll in Excel geöffnet wird."""
    t = _STEUER.sub(" ", str(wert)).replace("\n", " ").replace("\r", " ")
    return "'" + t if t[:1] in ("=", "+", "-", "@", "\t") else t


def schluessel(rechnungsnummer: str, datum: str) -> str:
    return "%s|%s" % (rechnungsnummer, datum)


# Versandstände: nach Rechnungsnummer, nach Prüfsumme der PDF, Fehlertext (oder None)
Staende = tuple[dict[str, list[dict[str, str]]], dict[str, list[dict[str, str]]], Optional[str]]


class Protokoll:
    def __init__(self, pfad: str) -> None:
        self.pfad = pfad

    def pruefe_schreibbar(self) -> str | None:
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

    def schreibe(self, **felder: Any) -> None:
        """Hängt eine Zeile an. Wirft OSError, wenn es nicht geht."""
        felder.setdefault("zeit", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        puffer = io.StringIO()
        csv.writer(puffer, delimiter=";", lineterminator="\r\n").writerow(
            [_zelle(felder.get(s, "")) for s in SPALTEN])
        with open(self.pfad, "a", encoding="utf-8", newline="") as f:
            f.write(puffer.getvalue())
            f.flush()
            os.fsync(f.fileno())

    def lies(self) -> tuple[list[dict[str, str]], str | None]:
        """-> (zeilen, fehler). Zeilen als dicts in Dateireihenfolge."""
        if not os.path.exists(self.pfad):
            return [], None
        try:
            with open(self.pfad, encoding="utf-8-sig", newline="") as f:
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

    def staende(self) -> Staende:
        """-> ({schluessel: [zeilen]}, {sha256: [zeilen]}, fehler), Zeilen in Dateireihenfolge."""
        zeilen, fehler = self.lies()
        nach_nr: dict[str, list[dict[str, str]]] = {}
        nach_sha: dict[str, list[dict[str, str]]] = {}
        for z in zeilen:
            nach_nr.setdefault(schluessel(z["rechnungsnummer"], z["rechnungsdatum"]), []).append(z)
            if z["sha256"]:
                nach_sha.setdefault(z["sha256"], []).append(z)
        return nach_nr, nach_sha, fehler

    def stand_von(self, rechnungsnummer: str, datum: str, sha256: str,
                  staende: Staende | None = None) -> tuple[str, dict[str, str] | None]:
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
