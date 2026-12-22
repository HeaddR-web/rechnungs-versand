"""Rechnungsversand, Teil 4: E-Rechnung (ZUGFeRD / Factur-X).

Zwei Wege, damit JEDE Rechnung als E-Rechnung rausgeht:
1. Die PDF bringt schon eine E-Rechnung mit (z. B. von der Kasse): prüfen gegen das offizielle
   Schema (XSD), alle Geschäftsregeln (Schematron) und gegen die PDF selbst (Nummer, Datum,
   Kunde, Summen, Steuer, Zahlungsart).
2. Die PDF hat keine: aus den gelesenen Positionen eine E-Rechnung nach EN 16931 bauen,
   prüfen (XSD + Schematron) und beim Senden in die PDF einbetten (Factur-X 1.0 / ZUGFeRD 2.x,
   Profil EN 16931).

Die Geschäftsregeln (BR-…) prüft die offizielle Factur-X-Schematron aus dem Paket factur-x
(enthält alle Regeln der EN 16931). Sie ist XSLT 2.0 und läuft mit Saxon (Paket saxonche).
Fehlt Saxon, gilt die Prüfung als nicht bestanden – es geht nichts ungeprüft raus.

Grundsatz wie überall: Was nicht stimmt, wird gemeldet, nichts wird geschätzt.
"""
from __future__ import annotations

import datetime
import os
import queue
import re
import threading
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any

NS = {
    "rsm": "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100",
    "ram": "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100",
    "udt": "urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100",
    "qdt": "urn:un:unece:uncefact:data:standard:QualifiedDataType:100",
}
PROFIL_NAMEN = {"minimum": "MINIMUM", "basicwl": "BASIC WL", "basic": "BASIC", "en16931": "EN 16931",
                "extended": "EXTENDED", "xrechnung": "XRECHNUNG"}
# MINIMUM und BASIC WL sind in Deutschland keine vollwertigen E-Rechnungen (fehlende Positionen).
PROFILE_GUELTIG = ("basic", "en16931", "extended", "xrechnung")
ZAHLUNGSARTEN = {"10": "bar", "30": "Überweisung", "42": "Zahlung auf Bankkonto", "48": "Karte",
                 "49": "Lastschrift", "57": "Dauerauftrag", "58": "SEPA-Überweisung", "59": "SEPA-Lastschrift",
                 "1": "nicht festgelegt", "ZZZ": "vereinbart"}
CENT = Decimal("0.01")
MAX_XML = 3 * 1024 * 1024         # eine echte E-Rechnung hat meist < 1 MB (die der Kasse: 140 KB)
P_UST_ID = re.compile(r"^[A-Z]{2}[A-Z0-9]{2,13}$")


# Steuergruppen: (Kategorie, Satz) -> Netto- und Steuerbetrag
Gruppen = dict[tuple[str, Decimal], dict[str, Decimal]]


class XmlAbgelehnt(ValueError):
    pass


# ---------- Geschäftsregeln (Schematron) ----------

class _SaxonArbeiter(threading.Thread):
    """Saxon läuft in genau EINEM eigenen Faden, der den Prozessor selbst anlegt und nie abgibt.
    Die Web-Version bedient jede Anfrage in einem anderen Faden; Saxon (GraalVM) verträgt es nicht
    auf jeder Plattform, wenn fremde Fäden denselben Prozessor benutzen. So ist es überall gleich."""

    def __init__(self) -> None:
        super().__init__(daemon=True, name="saxon")
        self.auftraege: queue.Queue[Any] = queue.Queue()

    def run(self) -> None:
        proz, exe = None, {}
        while True:
            datei, text, antwort = self.auftraege.get()
            try:
                if proz is None:
                    from saxonche import PySaxonProcessor
                    proz = PySaxonProcessor(license=False)
                if datei not in exe:
                    exe[datei] = proz.new_xslt30_processor().compile_stylesheet(stylesheet_file=datei)
                antwort.put((exe[datei].transform_to_string(xdm_node=proz.parse_xml(xml_text=text)), None))
            except Exception as e:  # noqa: BLE001 (auch ImportError: der Aufrufer meldet es verständlich)
                antwort.put((None, e))


_SAXON: dict[str, Any] = {"arbeiter": None, "fehler": ""}
_SAXON_SCHLOSS = threading.Lock()
SAXON_ZEITLIMIT = 120                 # Sekunden je Prüfung; danach gilt sie als nicht bestanden


def _saxon_transform(datei: str, text: str) -> str:
    """Schematron-Stylesheet auf die XML anwenden -> Prüfbericht (SVRL) als Text. Wirft bei Fehlern."""
    with _SAXON_SCHLOSS:
        if _SAXON["arbeiter"] is None or not _SAXON["arbeiter"].is_alive():
            _SAXON["arbeiter"] = _SaxonArbeiter()
            _SAXON["arbeiter"].start()
        arbeiter = _SAXON["arbeiter"]
    antwort: queue.Queue[Any] = queue.Queue(maxsize=1)
    arbeiter.auftraege.put((datei, text, antwort))
    try:
        ergebnis, fehler = antwort.get(timeout=SAXON_ZEITLIMIT)
    except queue.Empty:
        raise TimeoutError("Regelprüfung antwortet nicht") from None
    if fehler is not None:
        raise fehler
    return ergebnis


def _schematron_datei(level: str) -> str:
    try:
        from facturx import facturx as fx
        rel = fx.FACTURX_LEVEL2schematron.get(level)
    except (ImportError, AttributeError):
        return ""
    return os.path.join(os.path.dirname(fx.__file__), "xsd_and_schematron", rel) if rel else ""


def pruefe_regeln(xml: bytes | str, level: str = "en16931") -> tuple[list[str], list[str]]:
    """Alle Geschäftsregeln des Profils (für EN 16931: alle BR-Regeln der Norm) prüfen.
    -> (fehler, warnungen). Jede verletzte Regel ist ein Fehler; Regeln, die die Norm selbst
    nur als Warnung führt, kommen als Warnung zurück."""
    from lxml import etree
    datei = _schematron_datei(level)
    if not datei or not os.path.isfile(datei):
        return ["für das Profil %s gibt es keine Regelprüfung" % PROFIL_NAMEN.get(level, level)], []
    try:
        text = xml.decode("utf-8") if isinstance(xml, (bytes, bytearray)) else xml
        svrl = _saxon_transform(datei, text)
    except ImportError as e:
        _SAXON["fehler"] = "saxonche fehlt (%s)" % str(e)[:200]
        return ["Regelprüfung nicht möglich: das Prüfprogramm (saxonche) fehlt. Bitte installieren."], []
    except Exception as e:  # noqa: BLE001 (ohne Regelprüfung gilt die E-Rechnung als fehlerhaft)
        _SAXON["fehler"] = "%s: %s" % (type(e).__name__, str(e)[:300])      # Einzelheiten nur fürs Betriebsprotokoll
        return ["Regelprüfung nicht möglich (%s)" % type(e).__name__], []
    if not svrl:
        return ["Regelprüfung lieferte kein Ergebnis"], []
    try:
        baum = etree.fromstring(svrl.encode("utf-8"), etree.XMLParser(resolve_entities=False, no_network=True))
    except etree.XMLSyntaxError:
        return ["Regelprüfung lieferte kein lesbares Ergebnis"], []
    ns = {"svrl": "http://purl.oclc.org/dsdl/svrl"}
    if not baum.xpath("//svrl:fired-rule", namespaces=ns):
        return ["Regelprüfung hat keine Regel angewendet (falsches Format?)"], []
    fehler: list[str] = []
    warnungen: list[str] = []
    for fa in baum.xpath("//svrl:failed-assert", namespaces=ns):
        text = " ".join((fa.findtext("svrl:text", namespaces=ns) or "").split())
        m = re.match(r"^\[([A-Z0-9-]+)\]\s*-?\s*(.*)$", text)
        regel, text = (m.group(1), m.group(2)) if m else ((fa.get("id") or "?"), text)
        eintrag = "Regel %s: %s" % (regel, REGEL_KLARTEXT.get(regel, text)[:300])
        nur_info = (fa.get("flag") or "").lower() == "warning" or regel in NUR_INFO
        (warnungen if nur_info else fehler).append(eintrag)
    return fehler, warnungen


_SELBSTTEST_XML = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<rsm:CrossIndustryInvoice xmlns:rsm="%(rsm)s" xmlns:ram="%(ram)s" xmlns:udt="%(udt)s">'
    '<rsm:ExchangedDocumentContext><ram:GuidelineSpecifiedDocumentContextParameter>'
    '<ram:ID>urn:cen.eu:en16931:2017</ram:ID></ram:GuidelineSpecifiedDocumentContextParameter>'
    '</rsm:ExchangedDocumentContext>'
    '<rsm:ExchangedDocument><ram:ID>SELBSTTEST</ram:ID><ram:TypeCode>380</ram:TypeCode></rsm:ExchangedDocument>'
    '<rsm:SupplyChainTradeTransaction/></rsm:CrossIndustryInvoice>'
) % NS


def selbsttest() -> str:
    """Arbeitet die Regelprüfung auf diesem Rechner? -> '' wenn ja, sonst der Grund (fürs Betriebsprotokoll).
    Prüft eine absichtlich unvollständige Rechnung: Saxon muss laufen UND Regelverstöße melden."""
    _SAXON["fehler"] = ""
    fehler, _w = pruefe_regeln(_SELBSTTEST_XML)
    technisch = [f for f in fehler if not f.startswith("Regel ")]
    if technisch:
        return "%s%s" % (technisch[0], (" – " + _SAXON["fehler"]) if _SAXON["fehler"] else "")
    if not fehler:
        return "Regelprüfung meldet bei einer unvollständigen Rechnung keinen Verstoß"
    return ""


# Regeln, die auf Wunsch des Betreibers nur als Info gemeldet werden und den Versand NICHT sperren.
# BR-CO-26 (USt-IdNr. bzw. Kennung des Verkäufers fehlt): Die Kasse liefert ihre E-Rechnung ohne USt-IdNr.
# Die E-Rechnung entspricht dann formal nicht ganz der Norm; manche Buchhaltungsprogramme melden das.
NUR_INFO = {"BR-CO-26"}


# Häufige Regeln mit Klartext und Lösung; alle anderen kommen im (englischen) Wortlaut der Norm.
REGEL_KLARTEXT = {
    "BR-CO-26": "Info: In der E-Rechnung fehlt die USt-IdNr. des Verkäufers (die Steuernummer allein reicht der Norm "
                "nicht). Die Rechnung kann trotzdem gesendet werden; manche Buchhaltungsprogramme weisen darauf hin. "
                "Abhilfe: „Fehlerhafte E-Rechnung der Kasse ersetzen“ einschalten (dann mit USt-IdNr. aus den Einstellungen).",
    "BR-61": "Bei Zahlung per Überweisung muss die IBAN des Verkäufers in der E-Rechnung stehen.",
    "BR-S-08": "Netto-Summe je Steuersatz passt nicht zu den Positionen.",
}


def sicher_parsen(xml: bytes) -> Any:
    """XML aus fremder Quelle (USB-Stick) sicher lesen: keine DTD, keine Entitäten, kein Netz,
    Größengrenze. Lehnt alles mit DOCTYPE/ENTITY ab – eine E-Rechnung braucht das nie."""
    from lxml import etree
    if not isinstance(xml, (bytes, bytearray)) or len(xml) > MAX_XML:
        raise XmlAbgelehnt("eingebettete E-Rechnung ist zu groß oder kein XML")
    kopf = bytes(xml[:4096]).lower()
    if b"<!doctype" in bytes(xml).lower() or b"<!entity" in kopf:
        raise XmlAbgelehnt("eingebettete E-Rechnung enthält eine DTD (aus Sicherheitsgründen abgelehnt)")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, dtd_validation=False,
                             huge_tree=False, remove_comments=True, remove_pis=True)
    try:
        return etree.fromstring(bytes(xml), parser)
    except etree.XMLSyntaxError:
        raise XmlAbgelehnt("eingebettete E-Rechnung ist kein lesbares XML") from None


def _r2(x: Decimal) -> Decimal:
    return Decimal(x).quantize(CENT, rounding=ROUND_HALF_UP)


def _dez(text: object) -> Decimal | None:
    try:
        return Decimal(str(text).strip())
    except InvalidOperation:
        return None


def _datum_102(ttmmjjjj: str) -> str:
    t, m, j = ttmmjjjj.split(".")
    return "%s%s%s" % (j, m, t)


def _nummer_gleich(a: str | None, b: str | None) -> bool:
    a, b = (a or "").strip(), (b or "").strip()
    if a.isdigit() and b.isdigit():
        return int(a) == int(b)
    return a == b


# ---------- 1. vorhandene E-Rechnung prüfen ----------

def pruefe_vorhandene(xml: bytes, erg: dict[str, Any]) -> tuple[list[str], list[str], str]:
    """-> (fehler, hinweise, profil). Fehler = diese E-Rechnung taugt nicht; Hinweise = sollte man wissen."""
    import facturx
    from lxml import etree
    fehler: list[str] = []
    hinweise: list[str] = []
    try:
        baum = sicher_parsen(xml)
    except XmlAbgelehnt as e:
        return [str(e)], [], ""
    xml = etree.tostring(baum)   # ab hier nur noch die bereinigte Fassung weitergeben
    try:
        flavor = facturx.get_flavor(baum)
        level = facturx.get_level(baum) if flavor == "factur-x" else ""
    except Exception:  # noqa: BLE001 (unbekanntes Format wird unten gemeldet)
        flavor, level = "", ""
    profil = PROFIL_NAMEN.get(level, level.upper() or flavor)
    if flavor != "factur-x":
        return ["eingebettete E-Rechnung hat ein unbekanntes Format (%s)" % (flavor or "?")], [], profil
    if level not in PROFILE_GUELTIG:
        fehler.append("eingebettete E-Rechnung hat das Profil %s – das reicht in Deutschland nicht "
                      "(nötig: BASIC, EN 16931 oder EXTENDED)" % profil)
    try:
        facturx.xml_check_xsd(xml, flavor="factur-x", level=level)
    except Exception as e:  # noqa: BLE001 (jeder Schemafehler sperrt)
        fehler.append("eingebettete E-Rechnung verstößt gegen das offizielle Schema (%s)" % str(e)[:120])
        return fehler, hinweise, profil
    if level in PROFILE_GUELTIG:
        f_regeln, w_regeln = pruefe_regeln(xml, level)
        fehler.extend("eingebettete E-Rechnung: " + f for f in f_regeln)
        hinweise.extend(w_regeln)

    def text(pfad: str) -> str:
        r = baum.xpath(pfad, namespaces=NS)
        return r[0].strip() if r and isinstance(r[0], str) else (r[0].text.strip() if r and r[0].text else "")

    nr = text("/rsm:CrossIndustryInvoice/rsm:ExchangedDocument/ram:ID")
    datum = text("/rsm:CrossIndustryInvoice/rsm:ExchangedDocument/ram:IssueDateTime/udt:DateTimeString")
    s = "/rsm:CrossIndustryInvoice/rsm:SupplyChainTradeTransaction/"
    zahl = _dez(text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:DuePayableAmount"))
    brutto = _dez(text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:GrandTotalAmount"))
    netto = _dez(text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxBasisTotalAmount"))
    zeilen = _dez(text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:LineTotalAmount"))
    steuer = _dez(text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxTotalAmount"))
    kaeufer_ref = text(s + "ram:ApplicableHeaderTradeAgreement/ram:BuyerReference")
    kaeufer_id = text(s + "ram:ApplicableHeaderTradeAgreement/ram:BuyerTradeParty/ram:ID")
    zahlart = text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementPaymentMeans/ram:TypeCode")
    zahltext = text(s + "ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradePaymentTerms/ram:Description")

    if not _nummer_gleich(nr, erg.get("rechnungsnummer")):
        fehler.append("Rechnungsnummer in der E-Rechnung (%s) ≠ PDF (%s)" % (nr, erg.get("rechnungsnummer_anzeige")))
    if erg.get("datum") and datum != _datum_102(erg["datum"]):
        fehler.append("Rechnungsdatum in der E-Rechnung ≠ PDF")
    pdf_betrag = _dez(erg.get("betrag", "").replace(".", "").replace(",", ".")) if erg.get("betrag") else None
    if pdf_betrag is None or zahl != pdf_betrag:
        fehler.append("Zahlbetrag in der E-Rechnung (%s) ≠ PDF (%s)" % (zahl, erg.get("betrag")))
    if brutto is None or netto is None or steuer is None or zeilen is None or netto + steuer != brutto:
        fehler.append("Summen in der E-Rechnung gehen nicht auf")
    # Der Zahlbetrag allein reicht nicht: mit einer "Anzahlung" ließe er sich passend machen, obwohl die
    # Rechnungssumme eine andere ist. Die PDFs der Kasse kennen keine Anzahlung: Rechnungssumme = Zahlbetrag.
    if brutto is not None and pdf_betrag is not None and brutto != pdf_betrag:
        fehler.append("Rechnungssumme in der E-Rechnung (%s) ≠ PDF (%s)" % (brutto, erg.get("betrag")))
    summe_pos = sum((_dez(x.text) or 0 for x in baum.xpath(
        s + "ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedLineTradeSettlement/"
            "ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount", namespaces=NS)), Decimal(0))
    if zeilen is not None and summe_pos != zeilen:
        fehler.append("Positionen der E-Rechnung ergeben %s, Summe sagt %s" % (summe_pos, zeilen))
    kd = erg.get("kundennummer", "")
    if kd and not (_nummer_gleich(kaeufer_ref, kd) or _nummer_gleich(kaeufer_id, kd)):
        hinweise.append("Kundennummer steht nicht in der E-Rechnung")
    # Steuer je Satz gegen die Rechnungsseite der PDF
    d = erg.get("details") or {}
    if erg.get("format") == "kasse" and not d.get("mwst"):
        # Ohne gelesene Steueraufteilung gäbe es keinen Vergleich – dann nicht blind durchwinken.
        fehler.append("Steueraufteilung der PDF nicht lesbar – die E-Rechnung der Kasse lässt sich nicht gegen die PDF prüfen")
    if d.get("mwst"):
        im_xml: dict[Decimal | None, list[Any]] = {}       # je Satz aufsummiert: mehrere Blöcke mit demselben Satz dürfen sich nicht überdecken
        for t in baum.xpath(s + "ram:ApplicableHeaderTradeSettlement/ram:ApplicableTradeTax", namespaces=NS):
            satz = _dez(t.findtext("ram:RateApplicablePercent", namespaces=NS))
            if satz is None and (t.findtext("ram:CategoryCode", namespaces=NS) or "").strip() == "O":
                satz = Decimal(0)      # "nicht steuerbar" hat keinen Satz, entspricht 0 % auf der PDF
            x = im_xml.setdefault(satz, [Decimal(0), Decimal(0), True])
            n_x, st_x = _dez(t.findtext("ram:BasisAmount", namespaces=NS)), _dez(t.findtext("ram:CalculatedAmount", namespaces=NS))
            if n_x is None or st_x is None:
                x[2] = False
            else:
                x[0] += n_x
                x[1] += st_x
        je_satz: dict[Decimal, list[Decimal]] = {}      # mehrere Steuertypen der Kasse mit demselben Satz (z. B. 0 %) zusammen
        for m in d["mwst"].values():
            summe = je_satz.setdefault(m["satz"], [Decimal(0), Decimal(0)])
            summe[0] += m.get("netto") or 0
            summe[1] += m.get("steuer") or 0
        for satz, (n, st) in je_satz.items():
            gelesen = im_xml.get(satz)
            if not gelesen or not gelesen[2] or gelesen[0] != n or gelesen[1] != st:
                fehler.append("Steuer %s %% in der E-Rechnung passt nicht zur PDF" % satz)
        for satz in im_xml:
            if satz not in je_satz:    # ein Steuerblock, den die PDF gar nicht kennt
                fehler.append("E-Rechnung nennt Steuer %s %%, die auf der PDF nicht steht" % ("?" if satz is None else satz))
    # Zahlungsart gegen den Text der PDF
    v = (d.get("verkaeufer") or {})
    if v.get("lastschrift") and zahlart != "59":
        hinweise.append("Fehler der Kasse: Die PDF sagt SEPA-Lastschrift, die E-Rechnung sagt „%s“%s. "
                        "Bitte beim Kassenhersteller korrigieren lassen."
                        % (ZAHLUNGSARTEN.get(zahlart, zahlart or "keine Angabe"),
                           (" („%s“)" % zahltext) if zahltext else ""))
    return fehler, hinweise, profil


# ---------- 2. E-Rechnung selbst erzeugen (EN 16931) ----------

def _positionsnetto(positionen: list[dict[str, Any]], mwst: dict[str, dict[str, Any]],
                    raten: dict[str, Decimal]) -> list[Decimal]:
    """Bruttobeträge der Kasse -> Nettobeträge je Position, die je Steuersatz exakt die Nettosumme
    der Rechnungsseite ergeben (Rundungscents werden auf die größten Positionen verteilt)."""
    ergebnis: list[Any] = [None] * len(positionen)
    for typ, m in mwst.items():
        idx = [i for i, p in enumerate(positionen) if p["typ"] == typ]
        faktor = 1 + raten[typ] / 100
        netto = {i: _r2(positionen[i]["betrag"] / faktor) for i in idx}
        rest = int((m["netto"] - sum(netto.values(), Decimal(0))) / CENT)
        if abs(rest) > len(idx):
            raise ValueError("Rundung je Position passt nicht zur Steueraufteilung (Typ %s)" % typ)
        schritt = CENT if rest > 0 else -CENT
        for i in sorted(idx, key=lambda i: -abs(positionen[i]["betrag"]))[:abs(rest)]:
            netto[i] += schritt
        for i in idx:
            ergebnis[i] = netto[i]
    return ergebnis


def _menge_text(menge: Decimal) -> str:
    """Menge als xs:decimal: 10 -> "10" (nicht "1E+1"), 2.500 -> "2.5"."""
    if menge == menge.to_integral():
        return str(int(menge))
    return format(menge.normalize(), "f")


def _sub(eltern: Any, tag: str, text: object = None, **attr: str) -> Any:
    from lxml import etree
    ns, name = tag.split(":")
    el = etree.SubElement(eltern, "{%s}%s" % (NS[ns], name), **attr)
    if text is not None:
        el.text = str(text)
    return el


def _datum(eltern: Any, tag: str, ttmmjjjj: str) -> None:
    _sub(_sub(eltern, tag), "udt:DateTimeString", _datum_102(ttmmjjjj), format="102")


def _betrag(x: Decimal) -> str:
    return "%.2f" % x


def _vorab_fehler(erg: dict[str, Any], null_grund: str, null_kategorie: str, handelsregister: str) -> list[str]:
    """Was schon vor dem Bauen gegen eine E-Rechnung spricht. Leere Liste = nichts."""
    d = erg.get("details")
    if not d:
        return ["keine Einzelpositionen lesbar – E-Rechnung kann nicht erzeugt werden"]
    if erg.get("erechnung_fehler"):
        return list(erg["erechnung_fehler"])
    null_typen = _null_typen(d)
    if null_typen and not null_grund:
        namen = sorted({p["bezeichnung"] for p in d["positionen"] if p["typ"] in null_typen})
        return ["Positionen mit 0 %% Steuer (%s): Für die E-Rechnung fehlt der Befreiungsgrund. Bitte unter "
                "Einstellungen → E-Rechnung eintragen (mit dem Steuerberater abklären)." % ", ".join(namen)[:120]]
    if null_typen and null_kategorie == "O":
        # Norm (BR-O-11 bis 14): Eine Rechnung mit "nicht steuerbar" darf keine anderen Steuerarten enthalten.
        if any(d["raten"].get(t) != 0 for t in d["mwst"]):
            return ["Die Rechnung enthält 0 %-Positionen (z. B. Lotto) UND normal besteuerte Waren. Als „nicht "
                    "steuerbar“ erlaubt die Norm das nur auf getrennten Rechnungen. Diese Rechnung bitte in der Kasse "
                    "getrennt abrechnen oder unter „Optionen…“ ohne E-Rechnung senden. Ob stattdessen „steuerfrei“ "
                    "zutrifft, ist eine steuerliche Frage – bitte nur nach Rücksprache mit dem Steuerberater umstellen."]
        if not handelsregister:
            return ["Für „nicht steuerbar“ braucht die E-Rechnung die Handelsregisternummer der Station "
                    "(Einstellungen → E-Rechnung), weil dann keine USt-IdNr. drinstehen darf (Regeln BR-O-02, BR-CO-26)."]
    if erg.get("betrag", "").startswith("-"):
        return ["Gutschrift (negativer Betrag): als E-Rechnung bitte eine Gutschrift aus der Kasse verwenden"]
    return []


def _null_typen(d: dict[str, Any]) -> list[str]:
    return [t for t in d["mwst"] if d["raten"].get(t) == 0]


def _kategorie(d: dict[str, Any], typ: str, null_kategorie: str) -> str:
    return null_kategorie if d["raten"].get(typ) == 0 else "S"


def _baue_kopf(wurzel: Any, erg: dict[str, Any]) -> None:
    ctx = _sub(wurzel, "rsm:ExchangedDocumentContext")
    _sub(_sub(ctx, "ram:GuidelineSpecifiedDocumentContextParameter"), "ram:ID", "urn:cen.eu:en16931:2017")
    doc = _sub(wurzel, "rsm:ExchangedDocument")
    _sub(doc, "ram:ID", erg["rechnungsnummer_anzeige"])
    _sub(doc, "ram:TypeCode", "380")
    _datum(doc, "ram:IssueDateTime", erg["datum"])
    _sub(_sub(doc, "ram:IncludedNote"), "ram:Content",
         "Art, Menge und Zeitpunkt der Leistung laut Lieferschein-Positionen (Beleg-Nr. je Position).")


def _leistungstag(tag: str, ende: str) -> str:
    """Positionen tragen nur Tag.Monat. Jahr: bis zum Ende des Leistungszeitraums dieses Jahr, danach das
    Vorjahr. ende (TT.MM.JJJJ) ist ohne Zeitraum das Rechnungsdatum (keine Leistung in der Zukunft).
    ValueError, wenn es den Tag nicht gibt."""
    t, monat = int(tag[:2]), int(tag[3:5])
    jahr = int(ende[-4:]) - (0 if monat <= int(ende[3:5]) else 1)
    text = "%02d.%02d.%d" % (t, monat, jahr)
    datetime.datetime.strptime(text, "%d.%m.%Y")
    return text


def _baue_position(tx: Any, nr: int, p: dict[str, Any], netto: Decimal, tag: str, kategorie: str,
                   satz: Decimal) -> None:
    li = _sub(tx, "ram:IncludedSupplyChainTradeLineItem")
    dok = _sub(li, "ram:AssociatedDocumentLineDocument")
    _sub(dok, "ram:LineID", nr)
    _sub(_sub(dok, "ram:IncludedNote"), "ram:Content", "Beleg %s" % p["beleg"])
    prod = _sub(li, "ram:SpecifiedTradeProduct")
    if p["artnr"]:
        _sub(prod, "ram:SellerAssignedID", p["artnr"])
    _sub(prod, "ram:Name", p["bezeichnung"])
    menge = p["menge"]
    preis = (netto / menge).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP) if menge else Decimal(0)
    # Preise sind nie negativ (BR-27): Rücknahme/Rabatt = negative Menge mit positivem Preis
    menge_xml = abs(menge) if netto >= 0 else -abs(menge)
    vereinb = _sub(li, "ram:SpecifiedLineTradeAgreement")
    _sub(_sub(vereinb, "ram:NetPriceProductTradePrice"), "ram:ChargeAmount", "%.4f" % abs(preis))
    _sub(_sub(li, "ram:SpecifiedLineTradeDelivery"), "ram:BilledQuantity", _menge_text(menge_xml), unitCode="C62")
    abr = _sub(li, "ram:SpecifiedLineTradeSettlement")
    st = _sub(abr, "ram:ApplicableTradeTax")
    _sub(st, "ram:TypeCode", "VAT")
    _sub(st, "ram:CategoryCode", kategorie)
    if kategorie != "O":       # "nicht steuerbar" hat keinen Steuersatz (BR-O-05)
        _sub(st, "ram:RateApplicablePercent", "%.2f" % satz)
    per = _sub(abr, "ram:BillingSpecifiedPeriod")
    _datum(per, "ram:StartDateTime", tag)
    _datum(per, "ram:EndDateTime", tag)
    _sub(_sub(abr, "ram:SpecifiedTradeSettlementLineMonetarySummation"), "ram:LineTotalAmount", _betrag(netto))


def _ust_id_waehlen(eingestellt: str, gedruckt: str, hinweise: list[str]) -> str:
    """Die Einstellung der Station gilt: Auf der Rechnung könnte auch die USt-IdNr. des Kunden stehen."""
    ust = (eingestellt or "").strip().upper().replace(" ", "")
    if not P_UST_ID.match(ust):
        ust = gedruckt or ""
    elif gedruckt and gedruckt != ust:
        hinweise.append("USt-IdNr. auf der Rechnung (%s) ist anders als in den Einstellungen (%s)" % (gedruckt, ust))
    return ust if P_UST_ID.match(ust) else ""


def _baue_verkaeufer(ver: Any, v: dict[str, Any], absender_mail: str, ust: str, handelsregister: str) -> None:
    vk = _sub(ver, "ram:SellerTradeParty")
    _sub(vk, "ram:Name", v["name"])
    if handelsregister:      # BT-30 (Reihenfolge laut Schema: nach dem Namen, vor der Anschrift)
        _sub(_sub(vk, "ram:SpecifiedLegalOrganization"), "ram:ID", handelsregister)
    adr = _sub(vk, "ram:PostalTradeAddress")
    _sub(adr, "ram:PostcodeCode", v["plz"])
    if v["strasse"]:
        _sub(adr, "ram:LineOne", v["strasse"])
    _sub(adr, "ram:CityName", v["ort"])
    _sub(adr, "ram:CountryID", "DE")
    if v.get("email") or absender_mail:
        _sub(vk, "ram:URIUniversalCommunication").append(_uri(v.get("email") or absender_mail))
    if ust:
        _sub(_sub(vk, "ram:SpecifiedTaxRegistration"), "ram:ID", ust, schemeID="VA")
    if v.get("steuernummer"):
        _sub(_sub(vk, "ram:SpecifiedTaxRegistration"), "ram:ID", v["steuernummer"], schemeID="FC")


def _baue_kaeufer(ver: Any, k: dict[str, Any], kunde: dict[str, Any], kundennummer: str) -> None:
    kf = _sub(ver, "ram:BuyerTradeParty")
    _sub(kf, "ram:ID", kundennummer)
    _sub(kf, "ram:Name", kunde.get("name") or k["name"] or ("Kunde %s" % kundennummer))
    adr = _sub(kf, "ram:PostalTradeAddress")
    if k["plz"]:
        _sub(adr, "ram:PostcodeCode", k["plz"])
    if k["strasse"]:
        _sub(adr, "ram:LineOne", k["strasse"])
    if k["ort"]:
        _sub(adr, "ram:CityName", k["ort"])
    _sub(adr, "ram:CountryID", "DE")
    mails = kunde.get("mails") or []
    if mails:
        _sub(kf, "ram:URIUniversalCommunication").append(_uri(mails[0]))


def _baue_zahlungsweg(abr: Any, v: dict[str, Any], hinweise: list[str]) -> None:
    zm = _sub(abr, "ram:SpecifiedTradeSettlementPaymentMeans")
    if v["lastschrift"]:
        _sub(zm, "ram:TypeCode", "59")
        _sub(zm, "ram:Information", "SEPA-Lastschrift")
        if v.get("kunde_iban"):      # belastetes Konto des Kunden (BT-91), wenn es auf der Rechnung steht
            _sub(_sub(zm, "ram:PayerPartyDebtorFinancialAccount"), "ram:IBANID", v["kunde_iban"])
    elif v["iban"]:
        _sub(zm, "ram:TypeCode", "58")
        _sub(zm, "ram:Information", "SEPA-Überweisung")
        _sub(_sub(zm, "ram:PayeePartyCreditorFinancialAccount"), "ram:IBANID", v["iban"])
        if v["bic"]:
            _sub(_sub(zm, "ram:PayeeSpecifiedCreditorFinancialInstitution"), "ram:BICID", v["bic"])
    else:
        # Ausnahme: keine Lastschrift und keine IBAN auf der Rechnung (z. B. bar/vor Ort bezahlt,
        # Verrechnung). Überweisung ohne IBAN verbietet die Norm (BR-61) -> Zahlungsart offen lassen.
        _sub(zm, "ram:TypeCode", "1")
        _sub(zm, "ram:Information", "Zahlungsweg laut Rechnung")
        hinweise.append("keine IBAN auf der Rechnung: Zahlungsart in der E-Rechnung „nicht festgelegt“")


def _steuergruppen(d: dict[str, Any], null_kategorie: str) -> Gruppen:
    """Je Kategorie und Satz eine Zeile (mehrere 0 %-Typen der Kasse ergeben EINE Zeile "E", BR-E-01)."""
    gruppen: Gruppen = {}
    for typ in sorted(d["mwst"], key=lambda t: -d["mwst"][t]["satz"]):
        m = d["mwst"][typ]
        g = gruppen.setdefault((_kategorie(d, typ, null_kategorie), m["satz"]),
                               {"netto": Decimal(0), "steuer": Decimal(0)})
        g["netto"] += m["netto"]
        g["steuer"] += m["steuer"]
    return gruppen


def _baue_steuerzeilen(abr: Any, gruppen: Gruppen, null_grund: str) -> None:
    for (kat, satz), m in gruppen.items():
        st = _sub(abr, "ram:ApplicableTradeTax")
        _sub(st, "ram:CalculatedAmount", _betrag(m["steuer"]))
        _sub(st, "ram:TypeCode", "VAT")
        if kat in ("E", "O"):
            _sub(st, "ram:ExemptionReason", null_grund)
        _sub(st, "ram:BasisAmount", _betrag(m["netto"]))
        _sub(st, "ram:CategoryCode", kat)
        if kat != "O":
            _sub(st, "ram:RateApplicablePercent", "%.2f" % satz)


def _baue_bedingungen(abr: Any, erg: dict[str, Any], v: dict[str, Any]) -> None:
    bed = _sub(abr, "ram:SpecifiedTradePaymentTerms")
    _sub(bed, "ram:Description", v["zahlungstext"] or
         ("Zahlbar per SEPA-Lastschrift." if v["lastschrift"] else "Zahlbar ohne Abzug."))
    abbuchung = erg.get("abbuchung") or {}
    if abbuchung.get("datum"):         # Fälligkeit = angekündigter Abbuchungstag (BT-9)
        _datum(bed, "ram:DueDateDateTime", abbuchung["datum"])
    if v["lastschrift"]:
        # Mandat: ausdrücklich gedruckte Mandats-ID; sonst gilt laut Kasse "Mandatsreferenznr. = Kundennr."
        _sub(bed, "ram:DirectDebitMandateID", v.get("mandat") or erg["kundennummer"])


def _baue_summen(abr: Any, positionen_netto: Decimal, netto: Decimal, steuer: Decimal) -> None:
    s = _sub(abr, "ram:SpecifiedTradeSettlementHeaderMonetarySummation")
    _sub(s, "ram:LineTotalAmount", _betrag(positionen_netto))
    _sub(s, "ram:TaxBasisTotalAmount", _betrag(netto))
    _sub(s, "ram:TaxTotalAmount", _betrag(steuer), currencyID="EUR")
    _sub(s, "ram:GrandTotalAmount", _betrag(netto + steuer))
    _sub(s, "ram:DuePayableAmount", _betrag(netto + steuer))


def _schlusspruefung(xml: bytes, zahlbetrag: str, positionen_netto: Decimal, netto: Decimal, brutto: Decimal,
                     hinweise: list[str]) -> list[str]:
    """Erst die Summen, dann das Schema, zuletzt (nur wenn beides stimmt) die Geschäftsregeln der Norm."""
    import facturx
    fehler = []
    if positionen_netto != netto:
        fehler.append("Positionen (netto) ≠ Steuerbasis")
    if not zahlbetrag or _dez(zahlbetrag.replace(".", "").replace(",", ".")) != brutto:
        fehler.append("Gesamtbetrag der E-Rechnung (%s) ≠ Zahlbetrag der PDF (%s)" % (brutto, zahlbetrag))
    try:
        facturx.xml_check_xsd(xml, flavor="factur-x", level="en16931")
    except Exception as e:  # noqa: BLE001 (jeder Schemafehler sperrt)
        fehler.append("erzeugte E-Rechnung verstößt gegen das Schema (%s)" % str(e)[:160])
    if not fehler:
        f_regeln, w_regeln = pruefe_regeln(xml, "en16931")
        fehler.extend(f_regeln)
        hinweise.extend(w_regeln)
    return fehler


def erzeuge(erg: dict[str, Any], kunde: dict[str, Any] | None, absender_mail: str = "", ust_id: str = "",
            hinweise: list[str] | None = None, null_grund: str = "", null_kategorie: str = "E",
            handelsregister: str = "") -> tuple[bytes | None, list[str]]:
    """-> (xml_bytes, fehler). Baut die E-Rechnung aus den gelesenen Details der Kassen-PDF.
    ust_id: USt-IdNr. der Station aus den Einstellungen (wenn sie nicht auf der Rechnung steht).
    hinweise: Liste, an die Hinweise angehängt werden (z. B. Warnungen der Regelprüfung).
    null_grund / null_kategorie: wie Positionen mit 0 % Steuer (z. B. Lotto) ausgewiesen werden:
    "E" steuerfrei oder "O" nicht steuerbar (durchlaufender Posten), jeweils mit diesem Grund;
    ohne Grund keine E-Rechnung.
    handelsregister: Handelsregisternummer (BT-30); Pflicht bei "O", weil dann keine USt-IdNr. erlaubt ist."""
    from lxml import etree
    hinweise = hinweise if hinweise is not None else []
    null_grund = (null_grund or "").strip()
    null_kategorie = null_kategorie if null_kategorie in ("E", "O") else "E"
    handelsregister = (handelsregister or "").strip()
    fehler = _vorab_fehler(erg, null_grund, null_kategorie, handelsregister)
    if fehler:
        return None, fehler
    d = erg["details"]
    try:
        netto = _positionsnetto(d["positionen"], d["mwst"], d["raten"])
    except (ValueError, KeyError) as e:
        return None, [str(e)]
    v, von, bis = d["verkaeufer"], erg.get("von"), erg.get("bis")
    nicht_steuerbar = bool(_null_typen(d)) and null_kategorie == "O"

    wurzel = etree.Element("{%s}CrossIndustryInvoice" % NS["rsm"], nsmap=NS)
    _baue_kopf(wurzel, erg)
    tx = _sub(wurzel, "rsm:SupplyChainTradeTransaction")
    for nr, (p, p_netto) in enumerate(zip(d["positionen"], netto), 1):
        try:
            tag = _leistungstag(p["tag"], bis or erg["datum"])
        except ValueError:
            return None, ["Leistungsdatum %s einer Position ist ungültig" % p["tag"]]
        _baue_position(tx, nr, p, p_netto, tag, _kategorie(d, p["typ"], null_kategorie), d["raten"][p["typ"]])

    ver = _sub(tx, "ram:ApplicableHeaderTradeAgreement")
    _sub(ver, "ram:BuyerReference", erg["kundennummer"])
    ust = _ust_id_waehlen(ust_id, v.get("ust_id"), hinweise)
    # Bei "nicht steuerbar" ist die USt-IdNr. verboten (BR-O-02)
    _baue_verkaeufer(ver, v, absender_mail, "" if nicht_steuerbar else ust, handelsregister)
    _baue_kaeufer(ver, d["kaeufer"], kunde or {}, erg["kundennummer"])

    lief = _sub(tx, "ram:ApplicableHeaderTradeDelivery")
    if bis:
        _datum(_sub(lief, "ram:ActualDeliverySupplyChainEvent"), "ram:OccurrenceDateTime", bis)

    abr = _sub(tx, "ram:ApplicableHeaderTradeSettlement")
    if v["lastschrift"]:
        _sub(abr, "ram:CreditorReferenceID", v["glaeubiger_id"])
    _sub(abr, "ram:PaymentReference", "Rechnung %s, Kunde %s" % (erg["rechnungsnummer_anzeige"], erg["kundennummer"]))
    _sub(abr, "ram:InvoiceCurrencyCode", "EUR")
    _baue_zahlungsweg(abr, v, hinweise)
    gruppen = _steuergruppen(d, null_kategorie)
    _baue_steuerzeilen(abr, gruppen, null_grund)
    if "E" in {kat for kat, _satz in gruppen}:
        hinweise.append("enthält steuerfreie Positionen (0 %%), ausgewiesen mit Befreiungsgrund „%s“" % null_grund)
    if nicht_steuerbar:
        hinweise.append("als „nicht steuerbar“ ausgewiesen (durchlaufender Posten): „%s“, ohne USt-IdNr., "
                        "mit Handelsregister %s" % (null_grund, handelsregister))
    if von and bis:
        per = _sub(abr, "ram:BillingSpecifiedPeriod")
        _datum(per, "ram:StartDateTime", von)
        _datum(per, "ram:EndDateTime", bis)
    _baue_bedingungen(abr, erg, v)
    positionen_netto = sum(netto, Decimal(0))
    summe_netto = sum((g["netto"] for g in gruppen.values()), Decimal(0))
    summe_steuer = sum((g["steuer"] for g in gruppen.values()), Decimal(0))
    _baue_summen(abr, positionen_netto, summe_netto, summe_steuer)

    xml = etree.tostring(wurzel, xml_declaration=True, encoding="UTF-8", pretty_print=True)
    fehler = _schlusspruefung(xml, erg.get("betrag", ""), positionen_netto, summe_netto, summe_netto + summe_steuer,
                              hinweise)
    return (None if fehler else xml), fehler


def kanonisch(xml: bytes) -> bytes | None:
    """XML in kanonischer Form (C14N), um zwei Fassungen inhaltlich zu vergleichen."""
    from lxml import etree
    try:
        return etree.tostring(sicher_parsen(bytes(xml)), method="c14n")
    except (XmlAbgelehnt, ValueError, TypeError):
        return None


def zusammenfassung(xml: bytes) -> dict[str, Any] | None:
    """Die wichtigsten Angaben einer E-Rechnung zum Ansehen (Vorschau). -> dict oder None."""
    try:
        baum = sicher_parsen(bytes(xml))
    except XmlAbgelehnt:
        return None

    def t(knoten: Any, pfad: str) -> str:
        r = knoten.xpath(pfad, namespaces=NS)
        return (r[0].text or "").strip() if r and r[0].text else ""

    def datum(text: str) -> str:
        return "%s.%s.%s" % (text[6:8], text[4:6], text[0:4]) if re.match(r"^\d{8}$", text or "") else text

    w = "/rsm:CrossIndustryInvoice/"
    tx = w + "rsm:SupplyChainTradeTransaction/"
    ver, abr = tx + "ram:ApplicableHeaderTradeAgreement/", tx + "ram:ApplicableHeaderTradeSettlement/"
    summen = abr + "ram:SpecifiedTradeSettlementHeaderMonetarySummation/"
    steuer_ids = baum.xpath(ver + "ram:SellerTradeParty/ram:SpecifiedTaxRegistration/ram:ID", namespaces=NS)
    zahlart = t(baum, abr + "ram:SpecifiedTradeSettlementPaymentMeans/ram:TypeCode")
    return {
        "nummer": t(baum, w + "rsm:ExchangedDocument/ram:ID"),
        "datum": datum(t(baum, w + "rsm:ExchangedDocument/ram:IssueDateTime/udt:DateTimeString")),
        "verkaeufer": t(baum, ver + "ram:SellerTradeParty/ram:Name"),
        "verkaeufer_steuer": ["%s %s" % ("USt-IdNr." if x.get("schemeID") == "VA" else "Steuernummer", (x.text or "").strip())
                              for x in steuer_ids],
        "kaeufer": t(baum, ver + "ram:BuyerTradeParty/ram:Name"),
        "kaeufer_nr": t(baum, ver + "ram:BuyerTradeParty/ram:ID") or t(baum, ver + "ram:BuyerReference"),
        "zahlungsart": ZAHLUNGSARTEN.get(zahlart, zahlart or "keine Angabe"),
        "iban": t(baum, abr + "ram:SpecifiedTradeSettlementPaymentMeans/ram:PayeePartyCreditorFinancialAccount/ram:IBANID"),
        "mandat": t(baum, abr + "ram:SpecifiedTradePaymentTerms/ram:DirectDebitMandateID"),
        "kunde_iban": t(baum, abr + "ram:SpecifiedTradeSettlementPaymentMeans/ram:PayerPartyDebtorFinancialAccount/ram:IBANID"),
        "faellig": datum(t(baum, abr + "ram:SpecifiedTradePaymentTerms/ram:DueDateDateTime/udt:DateTimeString")),
        "glaeubiger_id": t(baum, abr + "ram:CreditorReferenceID"),
        "zahlungsbedingung": t(baum, abr + "ram:SpecifiedTradePaymentTerms/ram:Description"),
        "zeitraum": " bis ".join(filter(None, (datum(t(baum, abr + "ram:BillingSpecifiedPeriod/ram:StartDateTime/udt:DateTimeString")),
                                               datum(t(baum, abr + "ram:BillingSpecifiedPeriod/ram:EndDateTime/udt:DateTimeString"))))),
        "positionen": [{"name": t(li, "ram:SpecifiedTradeProduct/ram:Name"),
                        "menge": t(li, "ram:SpecifiedLineTradeDelivery/ram:BilledQuantity"),
                        "preis": t(li, "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:ChargeAmount"),
                        "netto": t(li, "ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount"),
                        "satz": t(li, "ram:SpecifiedLineTradeSettlement/ram:ApplicableTradeTax/ram:RateApplicablePercent")}
                       for li in baum.xpath(tx + "ram:IncludedSupplyChainTradeLineItem", namespaces=NS)[:500]],
        "steuer": [{"satz": t(x, "ram:RateApplicablePercent"), "netto": t(x, "ram:BasisAmount"), "steuer": t(x, "ram:CalculatedAmount"),
                    "kategorie": t(x, "ram:CategoryCode"), "grund": t(x, "ram:ExemptionReason")}
                   for x in baum.xpath(abr + "ram:ApplicableTradeTax", namespaces=NS)],
        "netto": t(baum, summen + "ram:TaxBasisTotalAmount"),
        "steuer_summe": t(baum, summen + "ram:TaxTotalAmount"),
        "brutto": t(baum, summen + "ram:GrandTotalAmount"),
        "zahlbetrag": t(baum, summen + "ram:DuePayableAmount"),
    }


def _uri(adresse: str) -> Any:
    from lxml import etree
    el = etree.Element("{%s}URIID" % NS["ram"], schemeID="EM")
    el.text = adresse
    return el


def einbetten(pdf_bytes: bytes, xml: bytes, titel: str = "") -> bytes:
    """E-Rechnung in die PDF einbetten (Factur-X, Dateiname factur-x.xml). -> neue PDF-Bytes."""
    import facturx
    return facturx.generate_from_binary(
        pdf_bytes, xml, flavor="factur-x", level="en16931", check_xsd=True, lang="de-DE",
        pdf_metadata={"author": "", "keywords": "Factur-X, ZUGFeRD, E-Rechnung", "title": titel or "Rechnung",
                      "subject": titel or "Rechnung"})


def ohne_anhaenge(pdf_bytes: bytes) -> bytes:
    """PDF ohne eingebettete Dateien (um eine fehlerhafte E-Rechnung zu ersetzen)."""
    import io

    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import StreamObject
    w = PdfWriter(clone_from=PdfReader(io.BytesIO(pdf_bytes)))
    wurzel = w._root_object
    for schluessel in ("/AF",):
        if schluessel in wurzel:
            del wurzel[schluessel]
    namen = wurzel.get("/Names")
    if namen is not None:
        namen = namen.get_object()
        if "/EmbeddedFiles" in namen:
            del namen["/EmbeddedFiles"]
    # Nur den Verweis zu löschen reicht nicht: die alte XML bliebe als verwaistes Objekt in der Datei und wäre
    # mit einem Werkzeug wieder herauszuholen. Deshalb den Inhalt jeder eingebetteten Datei leeren.
    for obj in list(w._objects):
        try:
            if isinstance(obj, StreamObject) and obj.get("/Type") == "/EmbeddedFile":
                obj.set_data(b"")
                for schluessel in ("/Params", "/Subtype"):
                    if schluessel in obj:
                        del obj[schluessel]
        except Exception:  # noqa: BLE001 (lieber gar nicht als mit alter XML senden)
            raise ValueError("eingebettete Datei ließ sich nicht entfernen") from None
    puffer = io.BytesIO()
    w.write(puffer)
    aus = puffer.getvalue()
    if lies_eingebettet(aus):
        raise ValueError("eingebettete E-Rechnung ließ sich nicht entfernen")
    return aus


def lies_eingebettet(pdf_bytes: bytes) -> bytes | None:
    """-> XML-Bytes der eingebetteten E-Rechnung oder None."""
    import io

    from pypdf import PdfReader
    try:
        anh = PdfReader(io.BytesIO(pdf_bytes)).attachments
    except Exception:  # noqa: BLE001 (unlesbar heißt keine E-Rechnung gefunden)
        return None
    for gesucht in ("factur-x.xml", "zugferd-invoice.xml", "xrechnung.xml"):
        for name in anh:
            if name.lower() == gesucht and anh[name]:      # wie beim Einlesen: Groß-/Kleinschreibung egal
                x = anh[name][0]
                return x if len(x) <= MAX_XML else None
    return None
