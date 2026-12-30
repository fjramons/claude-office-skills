#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["reportlab>=4,<5", "pillow>=10", "pypdf>=4,<6"]
# ///
"""make_pdf_inputs.py CASE DEST - synthetic input files of the pdf eval cases.

Everything is invented and deterministic (fixed seeds, invariant PDFs): no real people. The
personal identifiers are well formed (DNI letter and IBAN check digits are valid) so that
checksum-aware tools find them.
"""
import random
import sys
from pathlib import Path

DNI_LETTERS = "TRWAGMYFPDXBNJZSQVHLCKE"


def dni(n):
    return f"{n:08d}{DNI_LETTERS[n % 23]}"


def iban_es(bban):
    num = "".join(str(int(c, 36)) for c in bban + "ES00")
    check = 98 - int(num) % 97
    raw = f"ES{check:02d}{bban}"
    return " ".join(raw[i:i + 4] for i in range(0, len(raw), 4))


def canvas_for(path, title="", author=""):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(path), pagesize=A4, invariant=1)
    c.setTitle(title); c.setAuthor(author); c.setCreator("make_pdf_inputs")
    return c


def claim_file(dest):
    """A two-page insurance claim full of the client's personal data, plus data to keep."""
    name, upper = "Lucía Fernández Ortega", "FERNÁNDEZ ORTEGA, LUCÍA"
    doc_id, phone, mail = dni(48213657), "655 214 387", "lucia.fernandez@example.org"
    iban = iban_es("20770024003102575766")
    c = canvas_for(dest / "expediente-reclamacion.pdf", "Expediente SIN-2026-00417 - " + name, name)
    y = 800
    def line(t, size=10, bold=False, dy=16):
        nonlocal y
        c.setFont("Helvetica-Bold" if bold else "Helvetica", size); c.drawString(60, y, t); y -= dy
    line("Expediente de reclamación nº SIN-2026-00417", 14, True, 26)
    line("Fecha de apertura: 14/10/2026        Ramo: Hogar        Póliza: HG-7781203", dy=24)
    line("1. Datos del asegurado", 12, True, 20)
    for t in (f"Nombre: {name}", f"DNI: {doc_id}", f"Teléfono: {phone}", f"Correo electrónico: {mail}",
              "Domicilio del riesgo: Calle Ficticia 12, 3º B, 28000 Madrid",
              f"Cuenta para el abono (IBAN): {iban}"):
        line(t)
    y -= 10
    line("2. Descripción del siniestro", 12, True, 20)
    for t in ("Rotura de una tubería en la cocina el 12/10/2026 con daños en el suelo y en el",
              "techo de la vivienda inferior. El perito asignado, Javier Martín Soler (perito colegiado",
              "nº 3391), visitó la vivienda el 16/10/2026."):
        line(t)
    y -= 10
    line("3. Valoración", 12, True, 20)
    for t in ("Daños propios: 2.340,00 EUR", "Daños a terceros: 1.180,50 EUR", "Franquicia: 150,00 EUR",
              "Importe total a indemnizar: 3.370,50 EUR"):
        line(t)
    c.showPage()
    y = 800
    line("4. Comunicaciones", 12, True, 22)
    for t in (f"17/10/2026 - Llamada al asegurado ({phone}): confirma la visita del perito.",
              f"18/10/2026 - Correo enviado a {mail} con el informe pericial.",
              f"20/10/2026 - {name} aporta facturas de la reparación."):
        line(t)
    y -= 14
    line("5. Resumen para la aseguradora del tercero", 12, True, 22)
    c.setFont("Helvetica", 9)
    rows = [("Asegurado", upper), ("Documento", doc_id), ("Perito", "Javier Martín Soler"),
            ("Importe", "3.370,50 EUR")]
    for k, v in rows:
        c.drawString(60, y, k); c.drawString(200, y, v); c.line(60, y - 4, 520, y - 4); y -= 18
    y -= 40
    line(f"Firmado: {name}")
    line("Madrid, 20 de octubre de 2026")
    c.showPage(); c.save()


def signature_png(path):
    from PIL import Image, ImageDraw
    rnd = random.Random(7)
    im = Image.new("RGBA", (600, 200), (255, 255, 255, 0))
    d = ImageDraw.Draw(im)
    pts, x = [], 30
    while x < 560:
        pts.append((x, 100 + rnd.randint(-55, 55))); x += rnd.randint(18, 40)
    d.line(pts, fill=(20, 30, 120, 255), width=6, joint="curve")
    d.line([(60, 160), (520, 150)], fill=(20, 30, 120, 255), width=4)
    im.save(path)


def flat_form(dest):
    """A printed authorisation form with no fields: labels and lines only."""
    c = canvas_for(dest / "autorizacion-recogida.pdf", "Autorización", "")
    c.setFont("Helvetica-Bold", 14)
    c.drawCentredString(297, 790, "AUTORIZACIÓN PARA RECOGIDA DE DOCUMENTACIÓN")
    c.setFont("Helvetica", 11)
    rows = [(730, "D./Dña.:", 125, 520), (700, "con DNI:", 125, 300), (670, "autoriza a D./Dña.:", 185, 520),
            (640, "con DNI:", 125, 300)]
    for y, label, x0, x1 in rows:
        c.drawString(60, y, label); c.line(x0, y - 2, x1, y - 2)
    text = ("para que en su nombre recoja la documentación del expediente académico en la secretaría "
            "del centro.")
    c.drawString(60, 600, text[:88]); c.drawString(60, 585, text[88:])
    c.drawString(60, 530, "Fecha:"); c.line(105, 528, 250, 528)
    c.drawString(60, 480, "Firma del autorizante:")
    c.rect(60, 380, 220, 85)
    c.setFont("Helvetica", 8)
    c.drawString(60, 340, "Adjuntar fotocopia del DNI de ambas personas.")
    c.showPage(); c.save()
    signature_png(dest / "firma.png")


def invoices(dest):
    """Three invoices: January and March as PDFs (March's page saved sideways), February as a
    large photo of a printed invoice (JPEG), so the merged file is over 2 MB until compressed."""
    from PIL import Image, ImageDraw, ImageFont, ImageFilter
    def invoice(c, month, num, total):
        c.setFont("Helvetica-Bold", 16); c.drawString(60, 780, f"FACTURA {num}")
        c.setFont("Helvetica", 11)
        c.drawString(60, 750, f"Fecha: 15/{month:02d}/2026")
        c.drawString(60, 730, "Proveedor: Suministros Ejemplo S.L.   CIF B00000000")
        c.drawString(60, 690, "Concepto: Mantenimiento mensual de equipos")
        c.drawString(60, 670, f"Total: {total} EUR")
    c = canvas_for(dest / "factura-enero.pdf", "Factura enero")
    invoice(c, 1, "2026-001", "242,00"); c.showPage(); c.save()
    c = canvas_for(dest / ".marzo.pdf", "Factura marzo")
    invoice(c, 3, "2026-003", "260,15"); c.showPage(); c.save()
    from pypdf import PdfReader, PdfWriter   # a portrait page saved with /Rotate 90: shows sideways
    w = PdfWriter(clone_from=PdfReader(dest / ".marzo.pdf"))
    w.pages[0].rotate(90)
    w.write(dest / "factura-marzo.pdf"); (dest / ".marzo.pdf").unlink()
    rnd = random.Random(11)
    w, h = 2480, 3508
    im = Image.new("RGB", (w, h), (236, 232, 224))
    px = im.load()
    for _ in range(900000):   # paper grain: makes the photo heavy, as phone photos are
        x, y = rnd.randrange(w), rnd.randrange(h)
        v = rnd.randint(200, 250); px[x, y] = (v, v - 3, v - 8)
    d = ImageDraw.Draw(im)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 64); big = ImageFont.truetype("DejaVuSans-Bold.ttf", 90)
    except OSError:
        font = big = ImageFont.load_default()
    d.text((250, 300), "FACTURA 2026-002", fill=(25, 25, 25), font=big)
    for k, t in enumerate(("Fecha: 15/02/2026", "Proveedor: Suministros Ejemplo S.L.",
                           "Concepto: Mantenimiento mensual de equipos", "Total: 251,68 EUR")):
        d.text((250, 520 + 110 * k), t, fill=(30, 30, 30), font=font)
    im = im.filter(ImageFilter.GaussianBlur(0.6))
    im.save(dest / "factura-febrero.jpg", quality=95, dpi=(300, 300))


def photo_table(dest):
    """A phone photo (tilted, shaded, soft) of a bank statement; two rows have an empty cell in the
    middle, so a reading that ignores columns puts the figure under the wrong heading."""
    from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageFilter
    rows = [("Fecha", "Concepto", "Cargo", "Abono", "Saldo"),
            ("02/11/2026", "Recibo de la luz", "83,47", "", "1.916,53"),
            ("05/11/2026", "Transferencia recibida", "", "640,00", "2.556,53"),
            ("09/11/2026", "Seguro del hogar", "142,82", "", "2.413,71"),
            ("14/11/2026", "Devolución de compra", "", "38,95", "2.452,66"),
            ("21/11/2026", "Supermercado", "117,68", "", "2.334,98")]
    im = Image.new("RGB", (1500, 900), (250, 249, 245))
    d = ImageDraw.Draw(im)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 28)
    except OSError:
        font = ImageFont.load_default(28)
    d.text((60, 60), "Movimientos de la cuenta. Noviembre de 2026", fill=(25, 25, 25), font=font)
    xs = (60, 280, 760, 980, 1200, 1440)
    for r, row in enumerate(rows):
        y = 160 + 90 * r
        for k, t in enumerate(row):
            d.rectangle((xs[k], y, xs[k + 1], y + 90), outline=(60, 60, 60), width=2)
            w = d.textlength(t, font=font)
            d.text((xs[k] + 14 if k < 2 else xs[k + 1] - 14 - w, y + 28), t, fill=(25, 25, 25), font=font)
    im = im.rotate(-3, expand=True, fillcolor=(92, 70, 52), resample=Image.BICUBIC)
    shade = Image.linear_gradient("L").resize(im.size).point(lambda v: 150 + v * 105 // 255).rotate(180)
    im = ImageChops.multiply(im, Image.merge("RGB", (shade,) * 3)).filter(ImageFilter.GaussianBlur(1.1))
    im.save(dest / "extracto-foto.jpg", quality=72)


def main():
    case, dest = sys.argv[1], Path(sys.argv[2])
    dest.mkdir(parents=True, exist_ok=True)
    if case == "pdf-redact-before-sending":
        claim_file(dest)
    elif case == "pdf-fill-printed-form":
        flat_form(dest)
    elif case == "pdf-merge-invoices-for-email":
        invoices(dest)
    elif case == "pdf-extract-photo-table":
        photo_table(dest)
    else:
        sys.exit(f"unknown case {case}")


if __name__ == "__main__":
    main()
