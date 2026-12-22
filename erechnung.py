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
import datetime
import os
import queue
import re
import threading
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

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


class XmlAbgelehnt(ValueError):
    pass


# ---------- Geschäftsregeln (Schematron) ----------

class _SaxonArbeiter(threading.Thread):
    """Saxon läuft in genau EINEM eigenen Faden, der den Prozessor selbst anlegt und nie abgibt.
    Die Web-Version bedient jede Anfrage in einem anderen Faden; Saxon (GraalVM) verträgt es nicht
    auf jeder Plattform, wenn fremde Fäden denselben Prozessor benutzen. So ist es überall gleich."""

    def __init__(self):
        super().__init__(daemon=True, name="saxon")
        self.auftraege = queue.Queue()

    def run(self):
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


_SAXON = {"arbeiter": None, "fehler": ""}
_SAXON_SCHLOSS = threading.Lock()
SAXON_ZEITLIMIT = 120                 # Sekunden je Prüfung; danach gilt sie als nicht bestanden


def _saxon_transform(datei, text):
    """Schematron-Stylesheet auf die XML anwenden -> Prüfbericht (SVRL) als Text. Wirft bei Fehlern."""
    with _SAXON_SCHLOSS:
        if _SAXON["arbeiter"] is None or not _SAXON["arbeiter"].is_alive():
            _SAXON["arbeiter"] = _SaxonArbeiter()
            _SAXON["arbeiter"].start()
        arbeiter = _SAXON["arbeiter"]
    antwort = queue.Queue(maxsize=1)
    arbeiter.auftraege.put((datei, text, antwort))
    try:
        ergebnis, fehler = antwort.get(timeout=SAXON_ZEITLIMIT)
    except queue.Empty:
        raise TimeoutError("Regelprüfung antwortet nicht") from None
    if fehler is not None:
        raise fehler
    return ergebnis


def _schematron_datei(level):
    try:
        from facturx import facturx as fx
        rel = fx.FACTURX_LEVEL2schematron.get(level)
    except (ImportError, AttributeError):
        return ""
    return os.path.join(os.path.dirname(fx.__file__), "xsd_and_schematron", rel) if rel else ""


def pruefe_regeln(xml, level="en16931"):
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
    fehler, warnungen = [], []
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


def selbsttest():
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


def sicher_parsen(xml):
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


def _r2(x):
    return Decimal(x).quantize(CENT, rounding=ROUND_HALF_UP)


def _dez(text):
    try:
        return Decimal(str(text).strip())
    except InvalidOperation:
        return None


def _datum_102(ttmmjjjj):
    t, m, j = ttmmjjjj.split(".")
    return "%s%s%s" % (j, m, t)


def _nummer_gleich(a, b):
    a, b = (a or "").strip(), (b or "").strip()
    if a.isdigit() and b.isdigit():
        return int(a) == int(b)
    return a == b


# ---------- 1. vorhandene E-Rechnung prüfen ----------

def pruefe_vorhandene(xml, erg):
    """-> (fehler, hinweise, profil). Fehler = diese E-Rechnung taugt nicht; Hinweise = sollte man wissen."""
    import facturx
    from lxml import etree
    fehler, hinweise = [], []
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

    def text(pfad):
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
    if None in (brutto, netto, steuer, zeilen) or netto + steuer != brutto:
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
        im_xml = {}       # je Satz aufsummiert: mehrere Blöcke mit demselben Satz dürfen sich nicht überdecken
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
        je_satz = {}      # mehrere Steuertypen der Kasse mit demselben Satz (z. B. 0 %) zusammen
        for m in d["mwst"].values():
            s = je_satz.setdefault(m["satz"], [Decimal(0), Decimal(0)])
            s[0] += m.get("netto") or 0
            s[1] += m.get("steuer") or 0
        for satz, (n, st) in je_satz.items():
            x = im_xml.get(satz)
            if not x or not x[2] or x[0] != n or x[1] != st:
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

def _positionsnetto(positionen, mwst, raten):
    """Bruttobeträge der Kasse -> Nettobeträge je Position, die je Steuersatz exakt die Nettosumme
    der Rechnungsseite ergeben (Rundungscents werden auf die größten Positionen verteilt)."""
    ergebnis = [None] * len(positionen)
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


def _menge_text(menge):
    """Menge als xs:decimal: 10 -> "10" (nicht "1E+1"), 2.500 -> "2.5"."""
    if menge == menge.to_integral():
        return str(int(menge))
    return format(menge.normalize(), "f")


def erzeuge(erg, kunde, absender_mail="", ust_id="", hinweise=None, null_grund="", null_kategorie="E",
            handelsregister=""):
    """-> (xml_bytes, fehler). Baut die E-Rechnung aus den gelesenen Details der Kassen-PDF.
    ust_id: USt-IdNr. der Station aus den Einstellungen (wenn sie nicht auf der Rechnung steht).
    hinweise: Liste, an die Hinweise angehängt werden (z. B. Warnungen der Regelprüfung).
    null_grund / null_kategorie: wie Positionen mit 0 % Steuer (z. B. Lotto) ausgewiesen werden:
    "E" steuerfrei oder "O" nicht steuerbar (durchlaufender Posten), jeweils mit diesem Grund;
    ohne Grund keine E-Rechnung.
    handelsregister: Handelsregisternummer (BT-30); Pflicht bei "O", weil dann keine USt-IdNr. erlaubt ist."""
    hinweise = hinweise if hinweise is not None else []
    null_grund = (null_grund or "").strip()
    null_kategorie = null_kategorie if null_kategorie in ("E", "O") else "E"
    handelsregister = (handelsregister or "").strip()
    import facturx
    from lxml import etree
    d = erg.get("details")
    if not d:
        return None, ["keine Einzelpositionen lesbar – E-Rechnung kann nicht erzeugt werden"]
    if erg.get("erechnung_fehler"):
        return None, list(erg["erechnung_fehler"])
    null_typen = sorted(t for t in d["mwst"] if d["raten"].get(t) == 0)
    if null_typen and not null_grund:
        namen = sorted({p["bezeichnung"] for p in d["positionen"] if p["typ"] in null_typen})
        return None, ["Positionen mit 0 %% Steuer (%s): Für die E-Rechnung fehlt der Befreiungsgrund. Bitte unter "
                      "Einstellungen → E-Rechnung eintragen (mit dem Steuerberater abklären)."
                      % ", ".join(namen)[:120]]

    def kategorie(typ):
        return null_kategorie if d["raten"].get(typ) == 0 else "S"

    nicht_steuerbar = bool(null_typen) and null_kategorie == "O"
    if nicht_steuerbar:
        # Norm (BR-O-11 bis 14): Eine Rechnung mit "nicht steuerbar" darf keine anderen Steuerarten enthalten.
        if any(d["raten"].get(t) != 0 for t in d["mwst"]):
            return None, ["Die Rechnung enthält 0 %-Positionen (z. B. Lotto) UND normal besteuerte Waren. Als „nicht "
                          "steuerbar“ erlaubt die Norm das nur auf getrennten Rechnungen. Diese Rechnung bitte in der Kasse "
                          "getrennt abrechnen oder unter „Optionen…“ ohne E-Rechnung senden. Ob stattdessen „steuerfrei“ "
                          "zutrifft, ist eine steuerliche Frage – bitte nur nach Rücksprache mit dem Steuerberater umstellen."]
        if not handelsregister:
            return None, ["Für „nicht steuerbar“ braucht die E-Rechnung die Handelsregisternummer der Station "
                          "(Einstellungen → E-Rechnung), weil dann keine USt-IdNr. drinstehen darf (Regeln BR-O-02, BR-CO-26)."]
    if erg.get("betrag", "").startswith("-"):
        return None, ["Gutschrift (negativer Betrag): als E-Rechnung bitte eine Gutschrift aus der Kasse verwenden"]
    try:
        netto = _positionsnetto(d["positionen"], d["mwst"], d["raten"])
    except (ValueError, KeyError) as e:
        return None, [str(e)]
    v, k = d["verkaeufer"], d["kaeufer"]
    von, bis = erg.get("von"), erg.get("bis")

    def sub(eltern, tag, text=None, **attr):
        ns, name = tag.split(":")
        el = etree.SubElement(eltern, "{%s}%s" % (NS[ns], name), **attr)
        if text is not None:
            el.text = str(text)
        return el

    def datum(eltern, tag, ttmmjjjj):
        dt = sub(eltern, tag)
        sub(dt, "udt:DateTimeString", _datum_102(ttmmjjjj), format="102")

    def betrag(x):
        return "%.2f" % x

    wurzel = etree.Element("{%s}CrossIndustryInvoice" % NS["rsm"], nsmap=NS)
    ctx = sub(wurzel, "rsm:ExchangedDocumentContext")
    sub(sub(ctx, "ram:GuidelineSpecifiedDocumentContextParameter"), "ram:ID", "urn:cen.eu:en16931:2017")
    doc = sub(wurzel, "rsm:ExchangedDocument")
    sub(doc, "ram:ID", erg["rechnungsnummer_anzeige"])
    sub(doc, "ram:TypeCode", "380")
    datum(doc, "ram:IssueDateTime", erg["datum"])
    notiz = sub(doc, "ram:IncludedNote")
    sub(notiz, "ram:Content", "Art, Menge und Zeitpunkt der Leistung laut Lieferschein-Positionen (Beleg-Nr. je Position).")
    tx = sub(wurzel, "rsm:SupplyChainTradeTransaction")

    # Positionen tragen nur Tag.Monat. Jahr: bis zum Ende des Leistungszeitraums dieses Jahr, danach
    # das Vorjahr. Ohne Zeitraum gilt der Monat der Rechnung als Ende (keine Leistung in der Zukunft).
    jahr_bis = int(bis[-4:]) if bis else int(erg["datum"][-4:])
    monat_bis = int(bis[3:5]) if bis else int(erg["datum"][3:5])
    for n, (p, np_) in enumerate(zip(d["positionen"], netto), 1):
        li = sub(tx, "ram:IncludedSupplyChainTradeLineItem")
        dok = sub(li, "ram:AssociatedDocumentLineDocument")
        sub(dok, "ram:LineID", n)
        sub(sub(dok, "ram:IncludedNote"), "ram:Content", "Beleg %s" % p["beleg"])
        prod = sub(li, "ram:SpecifiedTradeProduct")
        if p["artnr"]:
            sub(prod, "ram:SellerAssignedID", p["artnr"])
        sub(prod, "ram:Name", p["bezeichnung"])
        menge = p["menge"]
        preis = (np_ / menge).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP) if menge else Decimal(0)
        # Preise sind nie negativ (BR-27): Rücknahme/Rabatt = negative Menge mit positivem Preis
        menge_xml = abs(menge) if np_ >= 0 else -abs(menge)
        vereinb = sub(li, "ram:SpecifiedLineTradeAgreement")
        sub(sub(vereinb, "ram:NetPriceProductTradePrice"), "ram:ChargeAmount", "%.4f" % abs(preis))
        sub(sub(li, "ram:SpecifiedLineTradeDelivery"), "ram:BilledQuantity", _menge_text(menge_xml), unitCode="C62")
        abr = sub(li, "ram:SpecifiedLineTradeSettlement")
        st = sub(abr, "ram:ApplicableTradeTax")
        sub(st, "ram:TypeCode", "VAT")
        sub(st, "ram:CategoryCode", kategorie(p["typ"]))
        if kategorie(p["typ"]) != "O":       # "nicht steuerbar" hat keinen Steuersatz (BR-O-05)
            sub(st, "ram:RateApplicablePercent", "%.2f" % d["raten"][p["typ"]])
        tag, mon = int(p["tag"][:2]), int(p["tag"][3:5])
        jahr = jahr_bis if mon <= monat_bis else jahr_bis - 1
        tag_txt = "%02d.%02d.%d" % (tag, mon, jahr)
        try:
            datetime.datetime.strptime(tag_txt, "%d.%m.%Y")
        except ValueError:
            return None, ["Leistungsdatum %s einer Position ist ungültig" % p["tag"]]
        per = sub(abr, "ram:BillingSpecifiedPeriod")
        datum(per, "ram:StartDateTime", tag_txt)
        datum(per, "ram:EndDateTime", tag_txt)
        sub(sub(abr, "ram:SpecifiedTradeSettlementLineMonetarySummation"), "ram:LineTotalAmount", betrag(np_))

    ver = sub(tx, "ram:ApplicableHeaderTradeAgreement")
    sub(ver, "ram:BuyerReference", erg["kundennummer"])
    vk = sub(ver, "ram:SellerTradeParty")
    sub(vk, "ram:Name", v["name"])
    if handelsregister:      # BT-30 (Reihenfolge laut Schema: nach dem Namen, vor der Anschrift)
        sub(sub(vk, "ram:SpecifiedLegalOrganization"), "ram:ID", handelsregister)
    adr = sub(vk, "ram:PostalTradeAddress")
    sub(adr, "ram:PostcodeCode", v["plz"])
    if v["strasse"]:
        sub(adr, "ram:LineOne", v["strasse"])
    sub(adr, "ram:CityName", v["ort"])
    sub(adr, "ram:CountryID", "DE")
    if v.get("email") or absender_mail:
        sub(vk, "ram:URIUniversalCommunication").append(_uri(v.get("email") or absender_mail))
    # Die Einstellung der Station gilt: Auf der Rechnung könnte auch die USt-IdNr. des Kunden stehen.
    ust = (ust_id or "").strip().upper().replace(" ", "")
    if not P_UST_ID.match(ust):
        ust = v.get("ust_id") or ""
    elif v.get("ust_id") and v["ust_id"] != ust:
        hinweise.append("USt-IdNr. auf der Rechnung (%s) ist anders als in den Einstellungen (%s)" % (v["ust_id"], ust))
    if ust and P_UST_ID.match(ust) and not nicht_steuerbar:     # bei "nicht steuerbar" verboten (BR-O-02)
        sub(sub(vk, "ram:SpecifiedTaxRegistration"), "ram:ID", ust, schemeID="VA")
    if v.get("steuernummer"):
        sub(sub(vk, "ram:SpecifiedTaxRegistration"), "ram:ID", v["steuernummer"], schemeID="FC")
    kf = sub(ver, "ram:BuyerTradeParty")
    sub(kf, "ram:ID", erg["kundennummer"])
    sub(kf, "ram:Name", (kunde or {}).get("name") or k["name"] or ("Kunde %s" % erg["kundennummer"]))
    adr = sub(kf, "ram:PostalTradeAddress")
    if k["plz"]:
        sub(adr, "ram:PostcodeCode", k["plz"])
    if k["strasse"]:
        sub(adr, "ram:LineOne", k["strasse"])
    if k["ort"]:
        sub(adr, "ram:CityName", k["ort"])
    sub(adr, "ram:CountryID", "DE")
    mails = (kunde or {}).get("mails") or []
    if mails:
        sub(kf, "ram:URIUniversalCommunication").append(_uri(mails[0]))

    lief = sub(tx, "ram:ApplicableHeaderTradeDelivery")
    if bis:
        ev = sub(lief, "ram:ActualDeliverySupplyChainEvent")
        datum(ev, "ram:OccurrenceDateTime", bis)

    abr = sub(tx, "ram:ApplicableHeaderTradeSettlement")
    if v["lastschrift"]:
        sub(abr, "ram:CreditorReferenceID", v["glaeubiger_id"])
    sub(abr, "ram:PaymentReference", "Rechnung %s, Kunde %s" % (erg["rechnungsnummer_anzeige"], erg["kundennummer"]))
    sub(abr, "ram:InvoiceCurrencyCode", "EUR")
    zm = sub(abr, "ram:SpecifiedTradeSettlementPaymentMeans")
    if v["lastschrift"]:
        sub(zm, "ram:TypeCode", "59")
        sub(zm, "ram:Information", "SEPA-Lastschrift")
        if v.get("kunde_iban"):      # belastetes Konto des Kunden (BT-91), wenn es auf der Rechnung steht
            sub(sub(zm, "ram:PayerPartyDebtorFinancialAccount"), "ram:IBANID", v["kunde_iban"])
    elif v["iban"]:
        sub(zm, "ram:TypeCode", "58")
        sub(zm, "ram:Information", "SEPA-Überweisung")
        sub(sub(zm, "ram:PayeePartyCreditorFinancialAccount"), "ram:IBANID", v["iban"])
        if v["bic"]:
            sub(sub(zm, "ram:PayeeSpecifiedCreditorFinancialInstitution"), "ram:BICID", v["bic"])
    else:
        # Ausnahme: keine Lastschrift und keine IBAN auf der Rechnung (z. B. bar/vor Ort bezahlt,
        # Verrechnung). Überweisung ohne IBAN verbietet die Norm (BR-61) -> Zahlungsart offen lassen.
        sub(zm, "ram:TypeCode", "1")
        sub(zm, "ram:Information", "Zahlungsweg laut Rechnung")
        hinweise.append("keine IBAN auf der Rechnung: Zahlungsart in der E-Rechnung „nicht festgelegt“")
    summe_netto = summe_steuer = Decimal(0)
    # Steueraufteilung je Kategorie und Satz (mehrere 0 %-Typen der Kasse ergeben EINE Zeile "E", BR-E-01)
    gruppen = {}
    for typ in sorted(d["mwst"], key=lambda t: -d["mwst"][t]["satz"]):
        m = d["mwst"][typ]
        g = gruppen.setdefault((kategorie(typ), m["satz"]), {"netto": Decimal(0), "steuer": Decimal(0)})
        g["netto"] += m["netto"]
        g["steuer"] += m["steuer"]
    for (kat, satz), m in gruppen.items():
        st = sub(abr, "ram:ApplicableTradeTax")
        sub(st, "ram:CalculatedAmount", betrag(m["steuer"]))
        sub(st, "ram:TypeCode", "VAT")
        if kat in ("E", "O"):
            sub(st, "ram:ExemptionReason", null_grund)
        sub(st, "ram:BasisAmount", betrag(m["netto"]))
        sub(st, "ram:CategoryCode", kat)
        if kat != "O":
            sub(st, "ram:RateApplicablePercent", "%.2f" % satz)
        summe_netto += m["netto"]
        summe_steuer += m["steuer"]
    if "E" in {k for k, _s in gruppen}:
        hinweise.append("enthält steuerfreie Positionen (0 %%), ausgewiesen mit Befreiungsgrund „%s“" % null_grund)
    if nicht_steuerbar:
        hinweise.append("als „nicht steuerbar“ ausgewiesen (durchlaufender Posten): „%s“, ohne USt-IdNr., "
                        "mit Handelsregister %s" % (null_grund, handelsregister))
    if von and bis:
        per = sub(abr, "ram:BillingSpecifiedPeriod")
        datum(per, "ram:StartDateTime", von)
        datum(per, "ram:EndDateTime", bis)
    bed = sub(abr, "ram:SpecifiedTradePaymentTerms")
    sub(bed, "ram:Description", v["zahlungstext"] or ("Zahlbar per SEPA-Lastschrift." if v["lastschrift"] else "Zahlbar ohne Abzug."))
    abbuchung = erg.get("abbuchung") or {}
    if abbuchung.get("datum"):         # Fälligkeit = angekündigter Abbuchungstag (BT-9)
        datum(bed, "ram:DueDateDateTime", abbuchung["datum"])
    if v["lastschrift"]:
        # Mandat: ausdrücklich gedruckte Mandats-ID; sonst gilt laut Kasse "Mandatsreferenznr. = Kundennr."
        sub(bed, "ram:DirectDebitMandateID", v.get("mandat") or erg["kundennummer"])
    brutto = summe_netto + summe_steuer
    s = sub(abr, "ram:SpecifiedTradeSettlementHeaderMonetarySummation")
    sub(s, "ram:LineTotalAmount", betrag(sum(netto, Decimal(0))))
    sub(s, "ram:TaxBasisTotalAmount", betrag(summe_netto))
    sub(s, "ram:TaxTotalAmount", betrag(summe_steuer), currencyID="EUR")
    sub(s, "ram:GrandTotalAmount", betrag(brutto))
    sub(s, "ram:DuePayableAmount", betrag(brutto))

    xml = etree.tostring(wurzel, xml_declaration=True, encoding="UTF-8", pretty_print=True)
    fehler = []
    if sum(netto, Decimal(0)) != summe_netto:
        fehler.append("Positionen (netto) ≠ Steuerbasis")
    zahl = erg.get("betrag", "")
    if not zahl or _dez(zahl.replace(".", "").replace(",", ".")) != brutto:
        fehler.append("Gesamtbetrag der E-Rechnung (%s) ≠ Zahlbetrag der PDF (%s)" % (brutto, zahl))
    try:
        facturx.xml_check_xsd(xml, flavor="factur-x", level="en16931")
    except Exception as e:  # noqa: BLE001 (jeder Schemafehler sperrt)
        fehler.append("erzeugte E-Rechnung verstößt gegen das Schema (%s)" % str(e)[:160])
    if not fehler:
        f_regeln, w_regeln = pruefe_regeln(xml, "en16931")
        fehler.extend(f_regeln)
        hinweise.extend(w_regeln)
    return (None if fehler else xml), fehler


def kanonisch(xml):
    """XML in kanonischer Form (C14N), um zwei Fassungen inhaltlich zu vergleichen."""
    from lxml import etree
    try:
        return etree.tostring(sicher_parsen(bytes(xml)), method="c14n")
    except (XmlAbgelehnt, ValueError, TypeError):
        return None


def zusammenfassung(xml):
    """Die wichtigsten Angaben einer E-Rechnung zum Ansehen (Vorschau). -> dict oder None."""
    try:
        baum = sicher_parsen(bytes(xml))
    except XmlAbgelehnt:
        return None

    def t(knoten, pfad):
        r = knoten.xpath(pfad, namespaces=NS)
        return (r[0].text or "").strip() if r and r[0].text else ""

    def datum(text):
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


def _uri(adresse):
    from lxml import etree
    el = etree.Element("{%s}URIID" % NS["ram"], schemeID="EM")
    el.text = adresse
    return el


def einbetten(pdf_bytes, xml, titel=""):
    """E-Rechnung in die PDF einbetten (Factur-X, Dateiname factur-x.xml). -> neue PDF-Bytes."""
    import facturx
    return facturx.generate_from_binary(
        pdf_bytes, xml, flavor="factur-x", level="en16931", check_xsd=True, lang="de-DE",
        pdf_metadata={"author": "", "keywords": "Factur-X, ZUGFeRD, E-Rechnung", "title": titel or "Rechnung",
                      "subject": titel or "Rechnung"})


def ohne_anhaenge(pdf_bytes):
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


def lies_eingebettet(pdf_bytes):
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
