"""Erzeugt Demo-Rechnungen im Layout der Kasse (Lieferschein-Seite + Rechnungsseite), ohne E-Rechnung.
Fiktive Bankdaten (Muster-IBAN, Muster-Gläubiger-ID), damit nichts Echtes in Demos landet."""
from decimal import ROUND_HALF_UP, Decimal

FIRMA = "Tankstelle Muster GmbH"
SATZ = {"A": Decimal("19"), "B": Decimal("7"), "C": Decimal("0"), "D": Decimal("0")}


def _pdf(pfad, seiten):
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>", None]
    kids = []
    font_nr = 3 + 2 * len(seiten)
    for nr, stuecke in enumerate(seiten):
        inhalt = []
        # Spaltenweise schreiben (wie die Kasse): stehen zwei Stücke derselben Zeile direkt
        # hintereinander, fasst der PDF-Leser sie zusammen und verliert die Position.
        for x, y, t, groesse in sorted(stuecke, key=lambda s: (s[0], -s[1])):
            t = t.encode("cp1252").decode("latin-1").replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            inhalt.append("BT /F1 %s Tf 1 0 0 1 %s %s Tm (%s) Tj ET" % (groesse, x, y, t))
        strom = "\n".join(inhalt).encode("latin-1")
        seite_nr = 3 + 2 * nr
        kids.append("%d 0 R" % seite_nr)
        objs.append(("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 %d 0 R >> >> /Contents %d 0 R >>"
                     % (font_nr, seite_nr + 1)).encode())
        objs.append(b"<< /Length %d >>\nstream\n" % len(strom) + strom + b"\nendstream")
    objs[1] = ("<< /Type /Pages /Kids [%s] /Count %d >>" % (" ".join(kids), len(seiten))).encode()
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    out, offs = b"%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        offs.append(len(out))
        out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1) + b"".join(b"%010d 00000 n \n" % o for o in offs)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, xref)
    open(pfad, "wb").write(out)


def _de(x, stellen=2):
    s = ("{:,.%df}" % stellen).format(x)
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _kopf(s, nr, datum, kd, adresse, titel):
    s += [(214, 765, FIRMA, 12), (57, 693, "Tankstelle Musterstraße 1 12345 Musterstadt", 7)]
    for i, z in enumerate(adresse):
        s.append((57, 666 - 14 * i, z, 10))
    s += [(330, 666, "Rechnungsnummer:", 10), (533, 666, nr, 10), (330, 652, "Datum:", 10), (516, 652, datum, 10),
          (330, 638, "Blatt:", 10), (561, 638, "1", 10), (330, 612, "F I R M E N N U M M E R", 10), (550, 612, kd, 10),
          (330, 600, "(Bitte bei Zahlungen stets Kunden- und Rechnungs-Nr. angeben)", 7), (50, 557, titel, 9)]


def _kopf_neu(s, nr, datum, kd, adresse, titel):
    """Kopf der neueren Kassen-Ausgabe: Anschriftfeld höher (Anrede, Name, … ), Ort auf Höhe der Nummern,
    Beschriftungen mit Leerzeichen vor dem Doppelpunkt, Absenderzeile in zwei kleinen Zeilen."""
    s += [(247, 757, FIRMA, 12), (66, 681, FIRMA, 8), (66, 671, "Musterstraße 1 12345 Musterstadt", 8),
          (66, 652, "Firma", 10)]
    *oben, strasse, ort = adresse
    for i, z in enumerate(oben):
        s.append((66, 639 - 14 * i, z, 10))
    s += [(66, 611, strasse, 10), (66, 597, ort, 10),
          (339, 603, "Rechnungsnummer :", 10), (542, 601, nr, 10), (339, 589, "Rechnungsdatum :", 10), (525, 589, datum, 10),
          (339, 575, "Seite :", 10), (570, 575, "1", 10), (339, 561, "F I R M E N N U M M E R", 10), (553, 561, kd, 10),
          (339, 547, "UID Nr:", 10), (339, 535, "(Bitte bei Zahlungen stets Kunden- und Rechnungs-Nr. angeben)", 8),
          (51, 474, titel, 10)]


def _fuss(s):
    s += [(42, 205, "LEGENDE:", 7), (92, 205, "M= MWST Typ  (A= 19,00%, B= 7,00%, C= 0,00%, D= 0,00%, E= 0,00%, F= 0,00%) , EK=Ereigniskode, S=Station", 7)]


def rechnung_neu(pfad, nr, datum, von, bis, kd, adresse, posten, mandat=None, kunden_iban="DE02100100100006820101"):
    """Rechnung im Aufbau der neueren Kassen-Ausgabe (gesehen 12/2026): Einzel-Lastschrift mit „EUR“ und
    „von ihrem Konto“, „vom … bis …“, „MwSt. A 19,00%“, „R E C H N U N G S B E T R A G   :“ und zwei Steuernummern
    in der Fußzeile („StNr. >“ Station, „StNr. #“ Ölgesellschaft). Nur Shop-Artikel, ohne Rabatt."""
    s1 = []
    _kopf_neu(s1, nr, datum, kd, adresse, "L I E F E R S C H E I N")
    kopf = [(51, "Beleg"), (83, "KFZ/FZ-Nr."), (138, "Datum"), (173, "Zeit"), (209, "km-Stand"), (256, "Art-Nr."),
            (283, "Bezeichnung"), (384, "Preis"), (413, "Menge"), (465, "Betrag EUR"), (510, "M"), (520, "EK"), (534, "S"),
            (543, "BD"), (561, "R"), (568, "SP")]
    s1 += [(x, 443, t, 7) for x, t in kopf]
    y, brutto = 392, {}
    for beleg, tag, artnr, bez, preis, menge, typ in posten:
        betrag = (Decimal(preis) * menge).quantize(Decimal("0.01"), ROUND_HALF_UP)
        brutto[typ] = brutto.get(typ, Decimal(0)) + betrag
        s1 += [(51, y, beleg, 7), (138, y, tag, 7), (173, y, "12:00", 7), (275, y, artnr, 7), (283, y, bez, 7),
               (382, y, _de(Decimal(preis), 3), 7), (417, y, str(menge), 7), (487, y, _de(betrag), 7), (511, y, typ, 7),
               (522, y, "0", 7), (544, y, "14", 7), (561, y, "F", 7), (567, y, ">", 7)]
        y -= 12
        if y < 130:
            raise ValueError("zu viele Positionen für eine Lieferschein-Seite")
    s1 += [(51, 114, "LEGENDE :", 7), (101, 114, "M = MwSt. Typ  (A= 19,00%, B= 7,00%, C= 0,00%, D= 0,00%, E= 0,00%, "
                                                   "F= 0,00%) , EK = Ereigniscode, S = Station", 7)]
    gesamt = sum(brutto.values(), Decimal(0))
    s2 = []
    _kopf_neu(s2, nr, datum, kd, adresse, "R E C H N U N G -")
    s2 += [(145, 474, "Für Lieferungen gemäß dem(n) Lieferschein(en)", 9), (51, 458, "vom %s bis %s" % (von, bis), 9),
           (520, 423, "Betrag EUR", 9), (51, 403, "Gesamtsumme Shop", 9), (545, 403, _de(gesamt), 9),
           (51, 388, "Gesamtsumme Waren / Dienstleistungen   :", 9), (545, 388, _de(gesamt), 9),
           (51, 356, "R E C H N U N G S B E T R A G   :", 9), (545, 356, _de(gesamt), 9)]
    y = 337
    for typ in sorted(brutto):
        g = brutto[typ]
        n = (g / (1 + SATZ[typ] / 100)).quantize(Decimal("0.01"), ROUND_HALF_UP)
        satz = "MwSt. %s %s%%" % (typ, _de(SATZ[typ]))
        for label, wert in (("Gesamtsumme Verkauf ohne", n), ("Gesamtsumme", g - n), ("Gesamtsumme Verkauf incl.", g)):
            s2 += [(51, y, label, 9), (195, y, satz, 9), (545, y, _de(wert), 9)]
            y -= 14
    s2 += [(51, y - 10, "Den Rechnungsbetrag %s EUR werden wir am %s von ihrem Konto" % (_de(gesamt), "02.12.2026"), 7),
           (51, y - 22, "IBAN: %s BIC: MUSTDEFFXXX abbuchen." % kunden_iban, 7),
           (51, y - 34, "Mandats-ID %s vom 01.01.2020 ." % (mandat or kd), 7),
           (51, 74, "Tankstelle", 7), (181, 74, "Telefon", 7), (291, 74, "Bankverbindung", 7),
           (436, 74, "Steuernummer der Ölgesellschaft", 7),
           (51, 62, "Muster GmbH", 7), (181, 62, "01234/5678", 7), (291, 62, "Bank: Musterbank (DEMO)", 7),
           (436, 62, "StNr. # : UID:DE999999998", 7),
           (51, 50, "Musterstraße 1", 7), (181, 50, "Fax", 7), (291, 50, "BIC: MUSTDEFFXXX", 7),
           (436, 50, "UCI - Nr.: DE98ZZZ09999999999", 7),
           (51, 38, "12345 Musterstadt", 7), (291, 38, "IBAN: DE02120300000000202051", 7),
           (51, 26, "StNr. > : 111 222 33333", 7)]
    _pdf(pfad, [s1, s2])
    return gesamt


def rechnung(pfad, nr, datum, von, bis, kd, adresse, posten, kraftstoff=False, abweichung=Decimal(0),
             einzel_lastschrift=None, kategorie=None):
    """posten: [(beleg, tag, artnr, bezeichnung, preis, menge, typ)]
    abweichung: wird auf die gedruckten Summen der Rechnungsseite aufgeschlagen (Testfall „Summe passt nicht“).
    einzel_lastschrift: (mandat, kunden-iban, abbuchungstag[, betrag]) – Rechnung wie bei Einzel-Lastschrift der
    Kasse: ohne Zeile „ZU ZAHLENDER BETRAG“, dafür „Den Rechnungsbetrag … werden wir am … abbuchen“.
    kategorie: Beschriftung der Summenzeile (Vorgabe „Gesamtsumme Shop“)."""
    s1 = []
    _kopf(s1, nr, datum, kd, adresse, "L I E F E R S C H E I N")
    kopf = [(43, "Beleg"), (74, "KFZ/FZ-Nr."), (129, "Datum"), (164, "Zeit"), (200, "km-Stand"), (251, "Artnr."),
            (274, "Bezeichnung"), (375, "Preis"), (404, "Menge"), (456, "Betrag EUR"), (501, "M"), (511, "EK"), (525, "S"), (534, "BD")]
    s1 += [(x, 528, t, 7) for x, t in kopf]
    y = 477
    brutto = {}
    for beleg, tag, artnr, bez, preis, menge, typ in posten:
        betrag = (Decimal(preis) * menge).quantize(Decimal("0.01"), ROUND_HALF_UP)
        brutto[typ] = brutto.get(typ, Decimal(0)) + betrag
        s1 += [(43, y, beleg, 7), (129, y, tag, 7), (253, y, artnr, 7), (274, y, bez, 7), (373, y, _de(Decimal(preis), 3), 7),
               (424, y, str(menge), 7), (483, y, _de(betrag), 7), (502, y, typ, 7), (511, y, "35", 7), (535, y, "05", 7), (558, y, "+", 7)]
        y -= 11
        if y < 225:
            raise ValueError("zu viele Positionen für eine Lieferschein-Seite")
    _fuss(s1)
    if abweichung:
        letzter = sorted(brutto)[-1]
        brutto[letzter] += abweichung
    gesamt = sum(brutto.values(), Decimal(0))
    s2 = []
    _kopf(s2, nr, datum, kd, adresse, "R E C H N U N G -")
    s2 += [(136, 559, "Für Lieferungen gemäß dem(n) Lieferschein(en)", 9), (50, 543, "von %s bis %s" % (von, bis), 9),
           (511, 508, "Betrag EUR", 9)]
    s2 += [(42, 488, "Gesamtsumme Kraftstoff" if kraftstoff else (kategorie or "Gesamtsumme Shop"), 9), (536, 488, _de(gesamt), 9),
           (42, 445, "Gesamtsumme Waren / Dienstleistungen", 9), (536, 445, _de(gesamt), 9),
           (42, 427, "R E C H N U N G S B E T R A G", 9), (536, 427, _de(gesamt), 9)]
    y = 408
    for typ in sorted(brutto):
        g = brutto[typ]
        n = (g / (1 + SATZ[typ] / 100)).quantize(Decimal("0.01"), ROUND_HALF_UP)
        satz = "MwSt %s %s%%" % (typ, _de(SATZ[typ]))
        for label, wert in (("Gesamtsumme Verkauf ohne", n), ("Gesamtsumme", g - n), ("Gesamtsumme Verkauf incl.", g)):
            s2 += [(42, y, label, 9), (186, y, satz, 9), (536, y, _de(wert), 9)]
            y -= 14
    if einzel_lastschrift:
        mandat, iban, tag = einzel_lastschrift[:3]
        abbuchen = einzel_lastschrift[3] if len(einzel_lastschrift) > 3 else gesamt
        s2 += [(42, 300, "Den Rechnungsbetrag %s werden wir am %s von Ihrem Konto" % (_de(abbuchen), tag), 7),
               (42, 288, "IBAN: %s BIC: MUSTDEFFXXX abbuchen." % iban, 7),
               (42, 276, "Mandats-ID %s vom 01.01.2020 ." % mandat, 7)]
    else:
        s2 += [(42, 316, "Z U    Z A H L E N D E R    B E T R A G", 9), (536, 316, _de(gesamt), 9)]
    s2 += [(42, 173, "Ihre Rechnungen ziehen wir per SEPA-Lastschrift zum 1. u. 15 jeden Monats ein.", 7),
           (42, 161, "Mandatsreferenznr. = Kundennr.", 7),
           (42, 125, "Verkauf von Kraft- und Schmierstoffen erfolgt im Namen und für Rechnung der Muster Mineralöl GmbH", 7),
           (42, 74, "Tankstelle", 7), (172, 74, "Telefon", 7), (302, 74, "Bankverbindung", 7), (442, 74, "BIC:", 7),
           (42, 64, "Muster GmbH", 7), (302, 64, "Bank: Musterbank (DEMO)", 7), (442, 64, "MUSTDEFFXXX", 7),
           (42, 50, "Musterstraße 1", 7), (172, 50, "Fax", 7), (442, 50, "IBAN:", 7),
           (42, 40, "12345 Musterstadt", 7), (172, 40, "station@beispiel.de", 7), (442, 40, "DE02120300000000202051", 7),
           (42, 26, "Steuer-Nr. Station: 111/222/33333    Steuernummer der Ölgesellschaft: 99/999/99999", 7),
           (442, 26, "UCI - Nr.: DE98ZZZ09999999999", 7)]
    _fuss(s2)
    _pdf(pfad, [s1, s2])
    return gesamt
