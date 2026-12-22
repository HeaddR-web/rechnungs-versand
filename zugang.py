"""Rechnungsversand, Teil 5: Zugang zum Postfach.

Das Mail-Passwort wird nicht gespeichert (seit 1.11.3): Es wird bei jedem Versand eingetippt.
Die Art "passwort" kennt der Tresor nur noch, um ein Passwort aus einer älteren Version zu
erkennen – der Dienst löscht es beim Start.
- "google" / "microsoft": Anmeldung im Browser (OAuth 2.0, Authorization Code + PKCE, Rückruf
               nur an 127.0.0.1). Gespeichert wird nur der Refresh-Token, verschlüsselt mit Windows
               DPAPI (an dieses Windows-Benutzerkonto gebunden; auf einem anderen PC/Benutzer nicht lesbar).
               Beim Senden wird daraus ein kurzlebiger Zugriffs-Token (SMTP XOAUTH2).

Nie im Klartext auf die Platte, nie in Meldungen, nie an die Oberfläche.
Die OAuth-Client-IDs kommen aus anmeldung.json neben dem Programm (vom Hersteller eingetragen).
Fehlen sie, sind die Knöpfe ausgegraut.
"""
from __future__ import annotations

import base64
import hashlib
import http.server
import json
import os
import secrets
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Any, Callable

ANBIETER: dict[str, dict[str, Any]] = {
    "google": {
        "name": "Google",
        "auth": "https://accounts.google.com/o/oauth2/v2/auth",
        "token": "https://oauth2.googleapis.com/token",
        # Nur Senden (gmail.send): das Programm kann keine Mails lesen. Versand über die Gmail-Schnittstelle,
        # nicht SMTP (SMTP bräuchte den Vollzugriff https://mail.google.com/ mit teurer Google-Sicherheitsprüfung).
        "scope": "https://www.googleapis.com/auth/gmail.send openid email",
        "smtp": ("smtp.gmail.com", 587, "starttls"),
        "extra": {"access_type": "offline", "prompt": "consent"},
    },
    "microsoft": {
        "name": "Microsoft",
        "auth": "https://login.microsoftonline.com/common/oauth2/v2.0/authorize",
        "token": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "scope": "https://outlook.office.com/SMTP.Send offline_access openid email",
        "smtp": ("smtp-mail.outlook.com", 587, "starttls"),
        "extra": {"prompt": "select_account"},
    },
}
MAX_ANTWORT = 256 * 1024


class ZugangsFehler(Exception):
    pass


# ---------- Windows DPAPI ----------

def _dpapi(daten: bytes, schuetzen: bool) -> bytes:
    if os.name != "nt":
        raise ZugangsFehler("Sicheres Speichern geht nur unter Windows.")
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    puffer = ctypes.create_string_buffer(daten, len(daten))
    ein = BLOB(len(daten), ctypes.cast(puffer, ctypes.POINTER(ctypes.c_char)))
    aus = BLOB()
    zusatz_roh = b"Rechnungsversand/zugang/v1"
    zusatz_puffer = ctypes.create_string_buffer(zusatz_roh, len(zusatz_roh))
    zusatz = BLOB(len(zusatz_roh), ctypes.cast(zusatz_puffer, ctypes.POINTER(ctypes.c_char)))
    f = ctypes.windll.crypt32.CryptProtectData if schuetzen else ctypes.windll.crypt32.CryptUnprotectData  # type: ignore[attr-defined]  # gibt es nur unter Windows
    CRYPTPROTECT_UI_FORBIDDEN = 0x1
    if schuetzen:
        ok = f(ctypes.byref(ein), "Rechnungsversand", ctypes.byref(zusatz), None, None, CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(aus))
    else:
        ok = f(ctypes.byref(ein), None, ctypes.byref(zusatz), None, None, CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(aus))
    if not ok:
        raise ZugangsFehler("Gespeicherte Anmeldung ist auf diesem PC/Benutzer nicht lesbar.")
    try:
        return ctypes.string_at(aus.pbData, aus.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(aus.pbData)  # type: ignore[attr-defined]  # gibt es nur unter Windows


class Tresor:
    """Eine Datei, DPAPI-verschlüsselt. Inhalt: {"art", "konto", "geheim"}."""

    def __init__(self, pfad: str) -> None:
        self.pfad = pfad

    def lies(self) -> dict[str, Any] | None:
        try:
            with open(self.pfad, "rb") as f:
                roh = f.read(64 * 1024)
        except FileNotFoundError:
            return None
        except OSError:
            return None
        try:
            d = json.loads(_dpapi(roh, False).decode("utf-8"))
        except (ZugangsFehler, ValueError, UnicodeDecodeError):
            return None
        if not isinstance(d, dict) or d.get("art") not in ("passwort", "google", "microsoft") or not isinstance(d.get("geheim"), str):
            return None
        return d

    def schreibe(self, art: str, konto: str, geheim: str, bindung: list[Any] | None = None) -> None:
        """bindung: Mailserver/Port/Benutzer, für die das Geheimnis gilt. Wird beim Benutzen verglichen,
        damit ein gemerktes Passwort nie an einen anderen (z. B. nachträglich eingetragenen) Server geht."""
        roh = _dpapi(json.dumps({"art": art, "konto": konto, "geheim": geheim, "bindung": bindung}).encode("utf-8"), True)
        tmp = "%s.tmp-%s" % (self.pfad, secrets.token_hex(4))
        with open(tmp, "wb") as f:
            f.write(roh)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, self.pfad)

    def loeschen(self) -> None:
        try:
            os.remove(self.pfad)
        except FileNotFoundError:
            pass

    def info(self) -> dict[str, str]:
        """Für die Oberfläche: nur Art und Konto, nie das Geheimnis."""
        d = self.lies()
        return {"art": d["art"], "konto": d.get("konto", "")} if d else {"art": "", "konto": ""}


# ---------- OAuth ----------

def lade_konfig(ordner: str) -> dict[str, Any]:
    """anmeldung.json: {"google": {"client_id": "...", "client_secret": "..."}, "microsoft": {"client_id": "..."}}"""
    try:
        with open(os.path.join(ordner, "anmeldung.json"), encoding="utf-8") as f:
            k = json.load(f)
        return k if isinstance(k, dict) else {}
    except (OSError, ValueError):
        return {}


def eingerichtet(konfig: dict[str, Any], anbieter: str) -> bool:
    return bool((konfig.get(anbieter) or {}).get("client_id"))


def _post(url: str, felder: dict[str, str]) -> dict[str, Any]:
    daten = urllib.parse.urlencode(felder).encode("ascii")
    anfrage = urllib.request.Request(url, data=daten, method="POST",
                                     headers={"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"})
    try:
        with urllib.request.urlopen(anfrage, timeout=30) as r:
            return json.loads(r.read(MAX_ANTWORT).decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            d = json.loads(e.read(MAX_ANTWORT).decode("utf-8"))
            grund = d.get("error_description") or d.get("error") or str(e.code)
        except Exception:  # noqa: BLE001 (fremde Antwort, der Statuscode reicht als Grund)
            grund = str(e.code)
        raise ZugangsFehler("Anmeldung abgelehnt: %s" % str(grund)[:200]) from e
    except (urllib.error.URLError, OSError, ValueError) as e:
        raise ZugangsFehler("Anmeldeserver nicht erreichbar (%s)" % type(e).__name__) from e


def _konto_aus_id_token(id_token: str) -> str:
    """E-Mail-Adresse aus dem ID-Token. Signatur muss nicht geprüft werden: der Token kommt direkt
    per TLS vom Token-Endpunkt des Anbieters (nicht über den Browser)."""
    try:
        teil = id_token.split(".")[1]
        d = json.loads(base64.urlsafe_b64decode(teil + "=" * (-len(teil) % 4)))
        return (d.get("email") or d.get("preferred_username") or "").strip()
    except (IndexError, ValueError, AttributeError):    # kein lesbares Token: Adresse bleibt leer
        return ""


class Anmeldung:
    """Ein laufender Browser-Login. Zustand: wartet | fertig | fehler."""

    def __init__(self, anbieter: str, konfig: dict[str, Any], browser_oeffnen: Callable[[str], Any]) -> None:
        if anbieter not in ANBIETER:
            raise ZugangsFehler("Unbekannter Anbieter.")
        if not eingerichtet(konfig, anbieter):
            raise ZugangsFehler("Die Anmeldung mit %s ist in dieser Version nicht eingerichtet." % ANBIETER[anbieter]["name"])
        self.anbieter, self.cfg = anbieter, konfig[anbieter]
        self.zustand, self.fehler = "wartet", ""
        self.ergebnis: dict[str, Any] | None = None
        self.status_lock = threading.Lock()
        self._browser = browser_oeffnen
        self._ende = time.time() + 300
        self._code: str | None = None
        self._code_fehler: str | None = None

    def starten(self) -> None:
        a = ANBIETER[self.anbieter]
        verifier = secrets.token_urlsafe(64)
        challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode("ascii")).digest()).rstrip(b"=").decode("ascii")
        state = secrets.token_urlsafe(24)
        srv = http.server.HTTPServer(("127.0.0.1", 0), self._handler(state))
        srv.timeout = 1
        redirect = "http://127.0.0.1:%d/" % srv.server_address[1]
        parameter = {"client_id": self.cfg["client_id"], "response_type": "code", "redirect_uri": redirect,
                     "scope": a["scope"], "state": state, "code_challenge": challenge, "code_challenge_method": "S256"}
        parameter.update(a["extra"])
        url = a["auth"] + "?" + urllib.parse.urlencode(parameter)
        threading.Thread(target=self._warten, args=(srv, verifier, redirect), daemon=True).start()
        self._browser(url)

    def _handler(self, state: str) -> type[http.server.BaseHTTPRequestHandler]:
        anmeldung = self

        class H(http.server.BaseHTTPRequestHandler):
            def log_message(self, *a: object) -> None:
                pass

            def do_GET(self) -> None:
                q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
                if "code" not in q and "error" not in q:
                    self.send_response(404)
                    self.end_headers()
                    return
                ok = q.get("state", [""])[0] == state and "code" in q
                if ok:
                    anmeldung._code = q["code"][0]
                else:
                    anmeldung._code_fehler = q.get("error_description", q.get("error", ["Anmeldung abgebrochen"]))[0][:200]
                text = ("<h2>Anmeldung erfolgreich.</h2><p>Sie können dieses Browserfenster schließen und zum Rechnungsversand zurückkehren.</p>"
                        if ok else "<h2>Anmeldung nicht erfolgreich.</h2><p>Bitte im Rechnungsversand erneut versuchen.</p>")
                roh = ("<!doctype html><meta charset=utf-8><title>Rechnungsversand</title>"
                       "<body style='font-family:Segoe UI,sans-serif;padding:40px'>%s</body>" % text).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(roh)))
                self.end_headers()
                self.wfile.write(roh)
        return H

    def _setze(self, zustand: str, fehler: str = "", ergebnis: dict[str, Any] | None = None) -> None:
        with self.status_lock:
            self.zustand, self.fehler, self.ergebnis = zustand, fehler, ergebnis

    def _warten(self, srv: http.server.HTTPServer, verifier: str, redirect: str) -> None:
        try:
            while self._code is None and self._code_fehler is None and time.time() < self._ende:
                srv.handle_request()
        finally:
            srv.server_close()
        if self._code is None:
            self._setze("fehler", self._code_fehler or "Zeit abgelaufen. Bitte erneut auf „Anmelden“ klicken.")
            return
        try:
            felder = {"client_id": self.cfg["client_id"], "grant_type": "authorization_code", "code": self._code,
                      "redirect_uri": redirect, "code_verifier": verifier}
            if self.cfg.get("client_secret"):
                felder["client_secret"] = self.cfg["client_secret"]
            t = _post(ANBIETER[self.anbieter]["token"], felder)
            refresh, konto = t.get("refresh_token"), _konto_aus_id_token(t.get("id_token", ""))
            if not refresh:
                raise ZugangsFehler("Der Anbieter hat keinen dauerhaften Zugang erteilt.")
            if not konto:
                raise ZugangsFehler("E-Mail-Adresse des Kontos unbekannt.")
            self._setze("fertig", ergebnis={"konto": konto, "refresh": refresh})
        except ZugangsFehler as e:
            self._setze("fehler", str(e))
        except Exception as e:  # noqa: BLE001 (Hintergrundfaden, der Fehler landet in der Anzeige)
            self._setze("fehler", "Anmeldung fehlgeschlagen (%s)" % type(e).__name__)

    def stand(self) -> dict[str, Any]:
        with self.status_lock:
            return {"anbieter": self.anbieter, "zustand": self.zustand, "fehler": self.fehler}


def zugriffs_token(anbieter: str, konfig: dict[str, Any], refresh: str) -> tuple[str, str]:
    """Refresh-Token -> (Zugriffs-Token, ggf. neuer Refresh-Token)."""
    cfg = konfig.get(anbieter) or {}
    felder = {"client_id": cfg.get("client_id", ""), "grant_type": "refresh_token", "refresh_token": refresh}
    if anbieter == "microsoft":
        felder["scope"] = ANBIETER["microsoft"]["scope"]
    if cfg.get("client_secret"):
        felder["client_secret"] = cfg["client_secret"]
    t = _post(ANBIETER[anbieter]["token"], felder)
    if not t.get("access_token"):
        raise ZugangsFehler("Kein Zugriffs-Token erhalten. Bitte neu anmelden.")
    return t["access_token"], t.get("refresh_token") or refresh


def xoauth2(konto: str, token: str) -> str:
    return base64.b64encode(("user=%s\x01auth=Bearer %s\x01\x01" % (konto, token)).encode("utf-8")).decode("ascii")
