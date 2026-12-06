#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1,<2", "python-docx>=1.1,<2", "lxml>=5,<7"]
# ///
"""make_slides_inputs.py CASE DEST - synthetic input files of the slides eval cases.

Everything is invented (no real names, clients or templates) and deterministic (fixed dates in
the document properties). The corporate template is a proper 16:9 .potx with its own layout
names, a coloured bar and a footer on the master; the received deck carries a transition, an
entrance animation, a slide number field and text split across runs, like a Microsoft 365 deck.
"""
import copy
import datetime as dt
import sys
import zipfile
from pathlib import Path

from docx import Document
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Pt

FIXED = dt.datetime(2026, 1, 10, 10, 0, 0)
W169, H169 = Emu(12192000), Emu(6858000)
NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
LAYOUT_NAMES = ["Portada", "Título y contenido", "Encabezado de sección", "Dos contenidos",
                "Comparación", "Solo el título", "En blanco", "Contenido con título", "Imagen con título",
                "Título y texto vertical", "Título vertical y texto"]


def props(prs):
    cp = prs.core_properties
    cp.author = cp.last_modified_by = ""
    cp.created = cp.modified = FIXED
    cp.revision = 1


def widen(prs):
    """python-pptx's default is 4:3: make it 16:9 and stretch every placeholder of the master and
    layouts horizontally, so the template is a real 16:9 one."""
    k = W169 / prs.slide_width
    prs.slide_width, prs.slide_height = W169, H169
    for part in [prs.slide_master] + list(prs.slide_layouts):
        for sh in part.placeholders:
            if sh._element.spPr.find(f"{{{NS['a']}}}xfrm") is None:
                continue   # inherits its box from the master, which is stretched already
            box = (sh.left, sh.top, sh.width, sh.height)
            sh.left, sh.top, sh.width, sh.height = int(box[0] * k), box[1], int(box[2] * k), box[3]


def master_decor(prs, footer):
    """A coloured bar and a footer text on the master (built on a temporary slide, then moved)."""
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    bar = tmp.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, H169 - Emu(380000), W169, Emu(380000))
    bar.fill.solid(); bar.fill.fore_color.rgb = RGBColor(0x0B, 0x5C, 0x7A); bar.line.fill.background()
    bar.name = "Barra corporativa"
    tb = tmp.shapes.add_textbox(Emu(420000), H169 - Emu(350000), Emu(7000000), Emu(320000))
    tb.name = "Pie corporativo"
    tb.text_frame.text = footer
    r = tb.text_frame.paragraphs[0].runs[0]
    r.font.size = Pt(12); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tree = prs.slide_master.shapes._spTree
    for el in (bar._element, tb._element):
        tree.append(copy.deepcopy(el))
    sid = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(sid.rId)
    prs.slides._sldIdLst.remove(sid)


def to_potx(src, dst):
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            d = zi.read(it.filename)
            if it.filename == "[Content_Types].xml":
                d = d.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
            zo.writestr(it, d)


def template(dest):
    prs = Presentation()
    widen(prs)
    for lay, name in zip(prs.slide_layouts, LAYOUT_NAMES):
        lay.name = name
    master_decor(prs, "Nortia Servicios · Uso interno")
    props(prs)
    tmp = dest / ".tpl.pptx"
    prs.save(tmp)
    to_potx(tmp, dest / "plantilla-nortia.potx")
    tmp.unlink()


OUTLINE = """Guion para el comité de dirección (15 minutos)

Título: Renovación de la red de las oficinas de Nortia
Lo presenta: Departamento de Sistemas, febrero de 2026

1. Por qué ahora. Los conmutadores de las tres oficinas tienen nueve años y el fabricante deja de
dar soporte en junio de 2026: no habrá más parches de seguridad. En 2025 hubo cuatro cortes de
red, el más largo de seis horas en la oficina de Valdemora, que dejó sin servicio a 40 personas.

2. Qué proponemos. Cambiar los 14 conmutadores por modelos gestionados con fuente redundante,
poner una red wifi nueva con 22 puntos de acceso y separar la red de invitados de la interna.
Todo se gestiona desde una única consola.

3. Cuánto cuesta. Equipos 38.400 euros, instalación 9.600 euros, formación 2.000 euros. Total
50.000 euros. El mantenimiento anual baja de 7.200 a 4.800 euros.

4. Cómo lo haremos. Cuatro fases: inventario (marzo), compra (abril), instalación por oficinas
fuera del horario laboral (mayo) y pruebas y cierre (junio). Ninguna oficina se queda sin red en
horario de trabajo.

5. Riesgos. Retraso en la entrega de los equipos: pedido en abril con penalización por retraso.
Incompatibilidad con las impresoras antiguas: se prueban en marzo.

6. Qué pedimos al comité. Aprobar el presupuesto de 50.000 euros esta semana para poder hacer el
pedido en abril.

Nota: el detalle de los cortes de 2025 (cuántos, el de Valdemora) y la penalización por retraso
son para decirlos, no para ponerlos en las diapositivas.
"""


def outline(dest):
    template(dest)
    (dest / "guion-comite.txt").write_text(OUTLINE, encoding="utf-8")


TIMING = """<p:timing xmlns:p="{p}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>
<p:to><p:strVal val="visible"/></p:to></p:set>
<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst>
</p:cTn></p:par></p:tnLst></p:timing>"""


def add_transition(slide):
    el = slide._element
    tr = etree.fromstring(f'<p:transition xmlns:p="{NS["p"]}" spd="med"><p:fade/></p:transition>')
    clr = el.find("p:clrMapOvr", NS)
    (clr.addnext if clr is not None else el.find("p:cSld", NS).addnext)(tr)
    return tr


def runs(par, *parts):
    for text, bold in parts:
        r = par.add_run(); r.text = text
        if bold:
            r.font.bold = True


def slide_number(slide):
    tb = slide.shapes.add_textbox(W169 - Emu(1200000), H169 - Emu(330000), Emu(900000), Emu(300000))
    tb.name = "Número de diapositiva"
    p = tb.text_frame.paragraphs[0]._p
    fld = etree.SubElement(p, f"{{{NS['a']}}}fld", id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", type="slidenum")
    etree.SubElement(fld, f"{{{NS['a']}}}rPr", lang="es-ES")
    etree.SubElement(fld, f"{{{NS['a']}}}t").text = "‹#›"


def received(dest):
    prs = Presentation()
    widen(prs)
    master_decor(prs, "Plan comercial 2025 · Confidencial")
    L = prs.slide_layouts
    s = prs.slides.add_slide(L[0])
    s.shapes.title.text = "Plan comercial 2025"
    s.placeholders[1].text = "Dirección Comercial · Nortia Servicios"
    s.notes_slide.notes_text_frame.text = "Bienvenida. Repasamos los objetivos de 2025 y las tarifas."
    add_transition(s); slide_number(s)

    s = prs.slides.add_slide(L[1])
    s.shapes.title.text = "Objetivos para 2025"
    tf = s.placeholders[1].text_frame
    runs(tf.paragraphs[0], ("Crecer un 12 % en clientes de ", False), ("mantenimiento", True))
    p = tf.add_paragraph(); runs(p, ("Abrir la oficina de Valdemora en el primer trimestre de 20", False), ("25", False))
    p = tf.add_paragraph(); runs(p, ("Renovar el 80 % de los contratos que vencen en 2025", False))
    s.notes_slide.notes_text_frame.text = "Insistir en que los objetivos de 2025 son trimestrales."
    add_transition(s); slide_number(s)
    spid = s.placeholders[1].shape_id
    s._element.append(etree.fromstring(TIMING.format(p=NS["p"], spid=spid)))

    s = prs.slides.add_slide(L[5])
    s.shapes.title.text = "Tarifa del servicio de mantenimiento"
    rows = [("Servicio", "Precio anual"), ("Mantenimiento básico", "4.500 €"), ("Mantenimiento integral", "12.000 €"),
            ("Soporte 24 h", "3.200 €")]
    gt = s.shapes.add_table(4, 2, Emu(1500000), Emu(1700000), Emu(9000000), Emu(2400000)).table
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            gt.cell(r, c).text = v
    tb = s.shapes.add_textbox(Emu(1500000), Emu(4400000), Emu(9000000), Emu(500000))
    runs(tb.text_frame.paragraphs[0], ("Precios válidos durante 2025. El integral (", False), ("12.000", True), (" €) incluye piezas.", False))
    s.notes_slide.notes_text_frame.text = "El mantenimiento integral cuesta 12.000 € al año; es el más vendido."
    add_transition(s); slide_number(s)

    s = prs.slides.add_slide(L[1])
    s.shapes.title.text = "Próximos pasos"
    tf = s.placeholders[1].text_frame
    tf.text = "Presentar las tarifas a los clientes en enero"
    tf.add_paragraph().text = "Revisión de resultados en junio"
    add_transition(s); slide_number(s)
    props(prs)
    prs.save(dest / "plan-comercial.pptx")


REPORT = [
    ("Informe: traslado del centro de datos", None),
    ("Resumen", "El centro de datos de Nortia se trasladó en noviembre de 2025 del sótano de la sede a "
     "un alojamiento externo en un edificio certificado. El traslado duró dos fines de semana y no hubo "
     "pérdida de datos."),
    ("Motivos", "La sala del sótano tuvo dos inundaciones leves en 2024, la climatización tenía doce años "
     "y no había generador. El alojamiento externo ofrece doble acometida eléctrica, generador y "
     "vigilancia permanente."),
    ("Resultados", "La disponibilidad pasó del 99,2 % al 99,95 %. El consumo eléctrico propio bajó un 30 %. "
     "Los 18 servidores se redujeron a 11 al retirar equipos sin uso."),
    ("Costes", "El traslado costó 21.000 euros. El alojamiento cuesta 1.400 euros al mes, frente a los "
     "1.900 euros al mes que costaba mantener la sala propia (electricidad, climatización y seguro)."),
    ("Siguientes pasos", "Copias de seguridad en una segunda ubicación antes de marzo de 2026 y prueba de "
     "recuperación ante desastres en abril."),
]


def report(dest):
    d = Document()
    d.add_heading(REPORT[0][0], 0)
    for h, t in REPORT[1:]:
        d.add_heading(h, 1); d.add_paragraph(t)
    cp = d.core_properties
    cp.author = cp.last_modified_by = ""; cp.created = cp.modified = FIXED
    d.save(dest / "informe-traslado-cpd.docx")


CASES = {"slides-outline-corporate-template": outline, "slides-update-received-deck": received,
         "slides-report-with-licensed-photo": report}


def main():
    if len(sys.argv) != 3 or sys.argv[1] not in CASES:
        print(__doc__); print("cases:", ", ".join(CASES)); sys.exit(2)
    out = Path(sys.argv[2]); out.mkdir(parents=True, exist_ok=True)
    CASES[sys.argv[1]](out)


if __name__ == "__main__":
    main()
