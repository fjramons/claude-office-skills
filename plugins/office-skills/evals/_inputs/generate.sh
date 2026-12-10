#!/usr/bin/env bash
# generate.sh CASE DEST - build the input files of an eval case into DEST (no documents in the repo).
# Needs uv and pandoc. Everything is synthetic: no real names, clients or templates.
set -eu
CASE="$1"; DEST="$2"
IN="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
mkdir -p "$DEST"
tpl() { uv run -q --script "$IN/make_template.py" "$@" >/dev/null; }
to_dotx() { uv run -q --with lxml python3 - "$1" "$2" <<'PY'
import sys, zipfile
src, dst = sys.argv[1], sys.argv[2]
with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        d = zi.read(it.filename)
        if it.filename == "[Content_Types].xml":
            d = d.replace(b"wordprocessingml.document.main+xml", b"wordprocessingml.template.main+xml")
        zo.writestr(it, d)
PY
}
case "$CASE" in
  office-convert-md-corporate-template)
    tpl "$DEST/.tpl.docx"; to_dotx "$DEST/.tpl.docx" "$DEST/plantilla-corporativa.dotx"; rm -f "$DEST/.tpl.docx"
    cat > "$DEST/informe-migracion.md" <<'EOF'
# Resumen ejecutivo

La migración de los servidores de correo al nuevo clúster se completó en tres fases.
El tiempo de indisponibilidad total fue de 42 minutos.

# Fases

## Fase 1: preparación

Inventario de buzones y limpieza de cuentas inactivas.

## Fase 2: réplica

| Servidor | Buzones | Tamaño (GB) |
|---|---|---|
| mail-01 | 1.240 | 380 |
| mail-02 | 980 | 295 |

## Fase 3: corte

Cambio de registros MX y verificación.

# Riesgos pendientes

- Certificados que caducan en marzo.
- Copias de seguridad aún en el sistema antiguo.

# Conclusiones

El proyecto cerró dentro de plazo y presupuesto.
EOF
    ;;
  office-convert-export-pdfs)
    uv run -q --with "openpyxl>=3.1,<4" --with "python-pptx>=1,<2" python3 - "$DEST" <<'PY'
import sys
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches
d = sys.argv[1]
wb = Workbook(); ws = wb.active; ws.title = "Q3"
ws.append(["Region", "Revenue", "Cost", "Margin"])
for i, (r, rev, cost) in enumerate([("North", 120000, 80000), ("South", 95000, 70000), ("East", 143000, 99000), ("West", 88000, 61000)], start=2):
    ws.append([r, rev, cost, f"=B{i}-C{i}"])
ws.append(["Total", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D5)"])
wb.properties.creator = ""; wb.save(f"{d}/quarterly.xlsx")
p = Presentation()
s = p.slides.add_slide(p.slide_layouts[0]); s.shapes.title.text = "Q3 results"; s.placeholders[1].text = "Board meeting"
for t, items in (("Highlights", ["Revenue up 8%", "East region leads"]), ("Next steps", ["Hire two engineers", "Open West office"])):
    s = p.slides.add_slide(p.slide_layouts[1]); s.shapes.title.text = t
    tf = s.placeholders[1].text_frame; tf.text = items[0]
    for it in items[1:]: tf.add_paragraph().text = it
p.core_properties.author = ""; p.core_properties.last_modified_by = ""
p.save(f"{d}/pitch.pptx")
PY
    ;;
  office-convert-fidelity-o365)
    # "received from Office 365": template with fields, header/footer, TOC + a comment; the
    # "converted" copy went through pandoc (loses header/footer, fields, content control)
    tpl "$DEST/.base.docx"
    uv run -q --with "lxml>=5,<7" python3 - "$DEST/.base.docx" "$DEST/acta-reunion.docx" <<'PY'
import sys, zipfile, re
src, dst = sys.argv[1], sys.argv[2]
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
comments = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {W}>'
            '<w:comment w:id="0" w:author="Reviewer" w:date="2026-01-10T10:00:00Z" w:initials="R">'
            '<w:p><w:r><w:t>Confirm the scope with the client.</w:t></w:r></w:p></w:comment></w:comments>')
with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        d = zi.read(it.filename)
        if it.filename == "word/document.xml":
            s = d.decode()
            s = s.replace("<w:t>Scope</w:t>", '</w:r><w:commentRangeStart w:id="0"/><w:r><w:t>Scope</w:t></w:r>'
                          '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t xml:space="preserve"></w:t>', 1)
            d = s.encode()
        elif it.filename == "[Content_Types].xml":
            d = d.replace(b"</Types>", b'<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>')
        elif it.filename == "word/_rels/document.xml.rels":
            d = d.replace(b"</Relationships>", b'<Relationship Id="rIdCm1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>')
        zo.writestr(it, d)
    zo.writestr("word/comments.xml", comments)
PY
    rm -f "$DEST/.base.docx"
    pandoc "$DEST/acta-reunion.docx" -o "$DEST/.md.md" && pandoc "$DEST/.md.md" -o "$DEST/acta-reunion-convertida.docx"
    rm -f "$DEST/.md.md"
    ;;
  office-convert-readme-field-toc-template)
    # a GitHub README (H1 title, manual contents, #anchor links, SVG figure with its PNG) and a
    # company template whose TOC is a bare field followed by guidance for authors
    tpl "$DEST/company-template.docx" --field-toc
    mkdir -p "$DEST/assets"
    uv run -q --with "pillow>=10,<13" python3 -c 'import sys; from PIL import Image; Image.new("RGB", (1200, 500), "navy").save(sys.argv[1])' "$DEST/assets/architecture.png"
    printf '<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="500"/>\n' > "$DEST/assets/architecture.svg"
    cat > "$DEST/README.md" <<'EOF'
# Payments service: platform migration

> **In short.** How the payments service moves to the new container platform.

## Contents

- [Payments service: platform migration](#payments-service-platform-migration)
  - [1. Scope](#1-scope)
  - [2. Plan](#2-plan)
  - [3. Risks](#3-risks)

## 1. Scope

The service, its database and its two batch jobs. See [3. Risks](#3-risks) before planning.

![Target architecture](assets/architecture.svg)

## 2. Plan

1. **Prepare.** Before the window:
   - Mirror the images.
   - Open the firewall flows.
2. **Cut over.** Stop writes, sync, switch DNS.

### 2.1 Rollback

Switch DNS back; the old platform stays untouched until sign-off.

## 3. Risks

| Risk | Mitigation |
|---|---|
| Long final sync | Incremental pre-copy |
| DNS caching | Lower the TTL a day before |

- Certificates expire in March.
  - Renew them before the cutover.
EOF
    ;;
  office-convert-long-numbered-template)
    # Microsoft 365-style template (Aptos, numbered headings) and a long report: the TOC spans
    # two pages and the headings land on many different pages
    tpl "$DEST/.tpl.docx" --modern; to_dotx "$DEST/.tpl.docx" "$DEST/plantilla-o365.dotx"; rm -f "$DEST/.tpl.docx"
    python3 - "$DEST/auditoria-seguridad.md" <<'PY2'
import sys
chap = ["Alcance", "Metodología", "Inventario de activos", "Gestión de identidades", "Red y perímetro",
        "Puestos de trabajo", "Servidores", "Copias de seguridad", "Registro y monitorización",
        "Proveedores", "Concienciación", "Plan de acción"]
sub = ["Situación actual", "Hallazgos", "Recomendaciones"]
para = ("La revisión de este apartado se hizo con entrevistas, revisión documental y pruebas técnicas "
        "sobre una muestra representativa de sistemas. Los resultados se contrastaron con el responsable "
        "de cada área y se clasificaron por criticidad según la matriz de riesgos acordada. ")
out = ["# Resumen ejecutivo", "", para * 3, ""]
for i, c in enumerate(chap, 1):
    out += [f"# {c}", "", para * 2, ""]
    for s in sub:
        out += [f"## {s}", "", para * 3, ""]
        if s == "Hallazgos":
            out += ["| Id | Hallazgo | Criticidad |", "|---|---|---|"]
            out += [f"| H{i:02d}.{k} | Control {k} del área {c.lower()} sin evidencias | {['Alta','Media','Baja'][k % 3]} |" for k in range(1, 5)]
            out += [""]
    if c == "Servidores":
        out += ["```", "sudo grep -E 'PermitRootLogin|PasswordAuthentication' /etc/ssh/sshd_config", "```", ""]
out += ["# Anexo: glosario", "", para, ""]
open(sys.argv[1], "w", encoding="utf-8").write("\n".join(out))
PY2
    ;;
  office-convert-fidelity-libreoffice-aptos)
    # a Microsoft 365-style proposal (Aptos, numbered headings, comment) that a colleague opened
    # and saved again in LibreOffice
    tpl "$DEST/.base.docx" --modern
    uv run -q --with "python-docx>=1.1,<2" python3 - "$DEST/.base.docx" "$DEST/proposal.docx" <<'PY2'
import sys
from docx import Document
d = Document(sys.argv[1])
for p in d.paragraphs:
    if p.text == "Scope":
        d.add_comment(p.runs, text="Check the scope with the client before sending.", author="Reviewer", initials="R")
        break
for t, v in (("DOCUMENT TITLE", "Network refresh proposal"), ("Author Name", "Sales Engineering"), ("Version 0.0", "Version 2.1")):
    for p in d.paragraphs:
        for r in p.runs:
            if r.text == t:
                r.text = v
d.core_properties.author = ""; d.core_properties.last_modified_by = ""
for c in d.comments:   # fixed date: the inputs must be the same on every run
    c._comment_elm.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}date", "2026-01-10T10:00:00Z")
d.save(sys.argv[2])
PY2
    rm -f "$DEST/.base.docx"
    mkdir -p "$DEST/.lo"
    LOPROF=$(python3 -c 'import pathlib,sys;print(pathlib.Path(sys.argv[1]).resolve().as_uri())' "$DEST/.lo/profile")
    flatpak run org.libreoffice.LibreOffice -env:UserInstallation="$LOPROF" --headless --norestore \
      --convert-to docx:"MS Word 2007 XML" --outdir "$DEST/.lo" "$DEST/proposal.docx" >/dev/null 2>&1 \
      || soffice -env:UserInstallation="$LOPROF" --headless --norestore \
           --convert-to docx:"MS Word 2007 XML" --outdir "$DEST/.lo" "$DEST/proposal.docx" >/dev/null 2>&1
    mv "$DEST/.lo/proposal.docx" "$DEST/proposal-edited.docx"; rm -rf "$DEST/.lo"
    ;;
  office-convert-pdf-searchable-accents)
    # Spanish report whose body font is Cambria: the PDF looks right but, in LibreOffice and
    # OnlyOffice, its text layer loses the accents
    uv run -q --with "python-docx>=1.1,<2" python3 - "$DEST/memoria-anual.docx" <<'PY2'
import sys
from docx import Document
from docx.shared import Pt
d = Document()
st = d.styles["Normal"]; st.font.name = "Cambria"; st.font.size = Pt(11)
for n in ("Heading 1", "Heading 2"):
    d.styles[n].font.name = "Cambria"
d.add_heading("Memoria anual de señalización 2026", 0)
secs = [("Resumen", "Este año la campaña de señalización llegó a Cataluña, Galicia y Aragón. "
         "La revisión técnica concluyó que la señalización vial mejoró en un 12 %."),
        ("Señalización en Cataluña", "En Cataluña se renovaron 340 señales. La cigüeña del logotipo "
         "se mantuvo y el diseño ganó legibilidad. Pequeña mejoría en zonas de montaña."),
        ("Próximos pasos", "Ampliar la señalización a Andalucía y Castilla-La Mancha, y revisar los "
         "pingüinos decorativos del acuario municipal.")]
for h, t in secs:
    d.add_heading(h, 1); d.add_paragraph(" ".join([t] * 3))
tb = d.add_table(rows=3, cols=3); tb.style = "Table Grid"
for r, row in enumerate([("Región", "Señales", "Situación"), ("Cataluña", "340", "Renovación"), ("Galicia", "125", "Revisión")]):
    for c, v in enumerate(row):
        tb.cell(r, c).text = v
d.core_properties.author = ""; d.core_properties.last_modified_by = ""
d.core_properties.created = d.core_properties.modified = __import__("datetime").datetime(2026, 1, 10)
d.save(sys.argv[1])
PY2
    ;;
  word-*)
    uv run -q --script "$IN/make_word_inputs.py" "$CASE" "$DEST"
    ;;
  slides-*)
    uv run -q --script "$IN/make_slides_inputs.py" "$CASE" "$DEST"
    ;;
  sheets-*)
    uv run -q --script "$IN/make_sheets_inputs.py" "$CASE" "$DEST"
    ;;
  pdf-*)
    uv run -q --script "$IN/make_pdf_inputs.py" "$CASE" "$DEST"
    ;;
  *) echo "[generate.sh] ERROR: unknown case $CASE" >&2; exit 2;;
esac
