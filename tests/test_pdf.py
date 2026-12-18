"""Erzeugt einfache Test-Rechnungen (Text-PDF, Helvetica) ohne Zusatzpakete."""
import os, sys

def pdf(pfad, zeilen):
    inhalt = ["BT /F1 10 Tf"]
    y = 800
    for z in zeilen:
        if z is None:
            y -= 14; continue
        x = 50
        if isinstance(z, tuple):
            x, z = z
        t = z.encode("cp1252").decode("latin-1").replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        inhalt.append("1 0 0 1 %d %d Tm (%s) Tj" % (x, y, t))
        y -= 14
    inhalt.append("ET")
    strom = "\n".join(inhalt).encode("latin-1")
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>",
            b"<< /Length %d >>\nstream\n" % len(strom) + strom + b"\nendstream",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"]
    out = b"%PDF-1.4\n"
    offs = []
    for i, o in enumerate(objs, 1):
        offs.append(len(out))
        out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
    for o in offs:
        out += b"%010d 00000 n \n" % o
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, xref)
    open(pfad, "wb").write(out)

