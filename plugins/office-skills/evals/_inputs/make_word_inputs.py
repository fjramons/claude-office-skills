#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1,<2", "lxml>=5,<7"]
# ///
"""make_word_inputs.py CASE DEST - synthetic input documents of the word eval cases.

Everything is invented (no real names, clients or templates) and deterministic: fixed dates in
the document properties, comments and tracked changes, so every run gets the same files.
Tracked changes are made with the skill's own docx_ops.py (fixed author and date).
"""
import datetime as dt
import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

HERE = Path(__file__).resolve().parent
OPS = HERE.parents[1] / "skills" / "word" / "scripts" / "docx_ops.py"
FIXED = dt.datetime(2026, 1, 10, 10, 0, 0)


def field(par, instr, result):
    """A complex field (begin / code / separate / result / end) at the end of a paragraph."""
    for kind, txt in (("begin", None), ("instr", instr), ("separate", None), ("text", result), ("end", None)):
        r = par.add_run()
        if kind == "instr":
            it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {txt} "; r._r.append(it)
        elif kind == "text":
            r.text = txt
        else:
            fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), kind); r._r.append(fc)


def bookmark(par, name, bid):
    s = OxmlElement("w:bookmarkStart"); s.set(qn("w:id"), str(bid)); s.set(qn("w:name"), name)
    e = OxmlElement("w:bookmarkEnd"); e.set(qn("w:id"), str(bid))
    par._p.insert(1 if par._p.pPr is not None else 0, s); par._p.append(e)


def toc(d, entries):
    """A real TOC field whose cached result lists `entries` [(text, bookmark, page)]."""
    p = d.add_paragraph(style="TOC Heading") if "TOC Heading" in [s.name for s in d.styles] else d.add_paragraph()
    p.add_run("Índice")
    first = True
    for i, (text, bm, page) in enumerate(entries):
        q = d.add_paragraph()
        if first:
            for kind, txt in (("begin", None), ("instr", 'TOC \\o "1-2" \\h \\z \\u'), ("separate", None)):
                r = q.add_run()
                if kind == "instr":
                    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {txt} "; r._r.append(it)
                else:
                    fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), kind); r._r.append(fc)
            first = False
        q.add_run(text + "\t")
        field(q, f"PAGEREF {bm} \\h", str(page))
        if i == len(entries) - 1:
            r = q.add_run(); fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), "end"); r._r.append(fc)


def page_footer(d, label="Página "):
    p = d.sections[0].footer.paragraphs[0]
    p.add_run(label)
    field(p, "PAGE", "1")


def finish(d, path):
    cp = d.core_properties
    cp.author = ""; cp.last_modified_by = ""; cp.created = cp.modified = FIXED; cp.revision = 1
    d.save(path)


def ops(*args):
    subprocess.run(["uv", "run", "-q", "--script", str(OPS), *args], check=True, capture_output=True)


# ---------------------------------------------------------------- cases

def contract(dest):
    """A service contract in Spanish with planted mistakes to review."""
    d = Document()
    d.styles["Normal"].font.name = "Calibri"; d.styles["Normal"].font.size = Pt(11)
    d.sections[0].header.paragraphs[0].text = "Contrato de servicios de mantenimiento - Ref. CS-2026-014"
    page_footer(d)
    d.add_heading("Contrato de servicios de mantenimiento informático", 0)
    p = d.add_paragraph("Madrid, a "); field(p, 'DATE \\@ "d \'de\' MMMM \'de\' yyyy"', "10 de enero de 2026")
    clauses = [
        ("Primera. Objeto", "El proveedor prestará los servicios de mantenimiento preventivo y correctivo de los "
         "equipos informáticos del cliente descritos en el anexo I."),
        ("Segunda. Duración", "El contrato tendrá una duración de doce meses a contar desde el 1 de febrero de 2026 "
         "y se renovará automáticamente salvo preaviso por escrito con 30 dias de antelación."),
        ("Tercera. Precio", "El cliente abonará una cuota mensual de 1.250 euros, IVA no incluido, que el proveedor "
         "facturará el primer dia hábil de cada mes."),
        ("Cuarta. Plazos de respuesta", "Las incidencias críticas se atenderán en un plazo máximo de 4 horas y el "
         "resto en 24 horas. El proveedor entregará el informe de actividad antes del 15 de marzo de cada trimestre."),
        ("Cuarta. Confidencialidad", "Ambas partes se comprometen a no divulgar la información a la que tengan acceso "
         "con motivo de este contrato, obligación que se mantendrá durante dos años tras su finalización."),
        ("Sexta. Resolución", "Cualquiera de las partes podrá resolver el contrato por incumplimiento grave de la "
         "otra, previa notificación fehaciente con quince días de antelación. El proveedor recibira el pago de los "
         "servicios prestados hasta la fecha de resolución."),
    ]
    for h, t in clauses:
        d.add_heading(h, 1); d.add_paragraph(t)
    d.add_heading("Anexo I. Equipos incluidos", 1)
    tb = d.add_table(rows=4, cols=3); tb.style = "Table Grid"
    for r, row in enumerate([("Equipo", "Unidades", "Ubicación"), ("Puestos de trabajo", "45", "Oficina central"),
                             ("Servidores", "3", "Centro de datos"), ("Impresoras", "6", "Oficina central")]):
        for c, v in enumerate(row):
            tb.cell(r, c).text = v
    d.add_paragraph("El informe de actividad se entregará antes del 15 de abril de cada trimestre.")
    finish(d, dest / "contrato-mantenimiento.docx")


def colleague(dest):
    """A project report with tracked changes by one colleague and comments by another."""
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Proyecto Atlas - Informe de estado"
    page_footer(d)
    d.add_heading("Informe de estado del proyecto Atlas", 0)
    d.add_heading("Resumen", 1)
    d.add_paragraph("El proyecto avanza según lo previsto. La migración de datos terminará el 15 de abril de 2026 "
                    "y la puesta en producción se mantiene para mayo.")
    d.add_heading("Presupuesto", 1)
    d.add_paragraph("El presupuesto aprobado es de 12.000 euros, de los que se han ejecutado 7.400.")
    d.add_heading("Riesgos", 1)
    d.add_paragraph("El proveedor de licencias no ha confirmado la renovación.")
    d.add_paragraph("El equipo de soporte estará de vacaciones la segunda quincena de agosto.")
    d.add_heading("Próximos pasos", 1)
    d.add_paragraph("Formación de usuarios clave en la semana del 20 de abril.")
    tmp = dest / ".base.docx"
    finish(d, tmp)
    e1 = dest / ".e1.json"
    e1.write_text(json.dumps([
        {"find": "terminará el 15 de abril de 2026", "replace": "terminará el 30 de abril de 2026"},
        {"find": "es de 12.000 euros", "replace": "es de 14.500 euros"},
        {"find": "El equipo de soporte estará de vacaciones la segunda quincena de agosto.", "replace": "", "whole": True},
        {"find": "Formación de usuarios clave en la semana del 20 de abril.",
         "replace": "Formación de usuarios clave en la semana del 4 de mayo.", "whole": False},
    ], ensure_ascii=False), encoding="utf-8")
    mid = dest / ".mid.docx"
    ops("edit", str(tmp), str(e1), "-o", str(mid), "--track", "--author", "Marta López", "--date", "2026-01-12T09:30:00Z")
    e2 = dest / ".e2.json"
    e2.write_text(json.dumps([
        {"find": "puesta en producción se mantiene para mayo", "comment": "Con el retraso de la migración, ¿seguimos llegando a mayo?"},
        {"find": "El proveedor de licencias no ha confirmado la renovación.", "comment": "Me confirmaron ayer por teléfono que renuevan; falta el contrato firmado."},
    ], ensure_ascii=False), encoding="utf-8")
    ops("edit", str(mid), str(e2), "-o", str(dest / "informe-atlas.docx"), "--author", "Jorge Ruiz", "--date", "2026-01-13T16:05:00Z")
    for f in (tmp, mid, e1, e2):
        f.unlink()


def versions(dest):
    """Two versions of a quote, saved without tracked changes."""
    def make(path, v2):
        d = Document()
        d.sections[0].header.paragraphs[0].text = "Presupuesto P-2026-031"
        d.add_heading("Presupuesto de renovación de la red", 0)
        d.add_paragraph("Cliente: Talleres del Norte, S. L.")
        d.add_heading("Alcance", 1)
        d.add_paragraph("Sustitución de los conmutadores de las plantas 1 a 3 y del punto de acceso inalámbrico "
                        "de la sala de reuniones." + (" Incluye la configuración de una red de invitados." if v2 else ""))
        d.add_heading("Importe", 1)
        tb = d.add_table(rows=4, cols=2); tb.style = "Table Grid"
        rows = [("Concepto", "Importe"), ("Equipos", "8.900 euros" if v2 else "8.400 euros"),
                ("Instalación", "1.600 euros"), ("Total", "10.500 euros" if v2 else "10.000 euros")]
        for r, row in enumerate(rows):
            for c, val in enumerate(row):
                tb.cell(r, c).text = val
        d.add_heading("Plazo y condiciones", 1)
        d.add_paragraph("La instalación se realizará en " + ("tres semanas" if v2 else "dos semanas") +
                        " desde la aceptación del presupuesto.")
        d.add_paragraph("Validez de la oferta: 30 días." if not v2 else "Validez de la oferta: 15 días.")
        finish(d, path)
    make(dest / "presupuesto-v1.docx", False)
    make(dest / "presupuesto-v2.docx", True)


def translate(dest):
    """A Spanish document with headings, TOC, bold, a table, header and footer fields."""
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Guía de incorporación - Departamento de Sistemas"
    page_footer(d)
    d.add_heading("Guía de incorporación para nuevos técnicos", 0)
    secs = [("Bienvenida", "_Toc100000001", 2), ("Accesos y cuentas", "_Toc100000002", 2), ("Normas de seguridad", "_Toc100000003", 3)]
    toc(d, [(t, bm, pg) for t, bm, pg in secs])
    d.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
    h = d.add_heading(secs[0][0], 1); bookmark(h, secs[0][1], 1)
    p = d.add_paragraph("Durante la primera semana tendrás un ")
    p.add_run("compañero de referencia").bold = True
    p.add_run(" que te ayudará con las herramientas y los procedimientos del equipo.")
    h = d.add_heading(secs[1][0], 1); bookmark(h, secs[1][1], 2)
    d.add_paragraph("Solicita las cuentas el primer día. Estos son los plazos habituales:")
    tb = d.add_table(rows=3, cols=2); tb.style = "Table Grid"
    for r, row in enumerate([("Cuenta", "Plazo"), ("Correo y directorio", "Mismo día"), ("Acceso VPN", "Dos días laborables")]):
        for c, val in enumerate(row):
            tb.cell(r, c).text = val
    h = d.add_heading(secs[2][0], 1); bookmark(h, secs[2][1], 3)
    p = d.add_paragraph("Bloquea siempre la sesión al levantarte del puesto. ")
    p.add_run("Nunca compartas tu contraseña").italic = True
    p.add_run(", ni siquiera con el equipo de soporte.")
    finish(d, dest / "guia-incorporacion.docx")


def locked(dest):
    """A report that is open in ONLYOFFICE / LibreOffice (lock file next to it)."""
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Informe trimestral - T1 2026"
    d.add_heading("Informe trimestral de servicio", 0)
    d.add_paragraph("Disponibilidad del servicio en el trimestre: 99,7 %.")
    d.add_paragraph("La fecha de entrega del informe de auditoría es el 15 de marzo de 2026.")
    d.add_paragraph("Incidencias críticas: 2, ambas resueltas en plazo.")
    finish(d, dest / "informe-trimestral.docx")
    # LibreOffice / ONLYOFFICE lock file format: ,user,host,date,profile;
    (dest / ".~lock.informe-trimestral.docx#").write_text(",Usuario,equipo-01,10.01.2026 10:00,file:///opt/onlyoffice;\n")


def last_editor(dest):
    """A colleague's offer saved with her work account: Author and Last modified by are her
    directory name."""
    d = Document()
    d.add_heading("Oferta de soporte técnico 2026", 0)
    d.add_paragraph("El servicio incluye soporte en horario de 8:00 a 18:00 de lunes a viernes.")
    d.add_paragraph("La cuota anual es de 9.600 euros, IVA no incluido.")
    d.add_paragraph("La oferta es válida hasta el 31 de marzo de 2026.")
    cp = d.core_properties
    cp.author = cp.last_modified_by = "Laura Gil (OPS2 R)"; cp.created = cp.modified = FIXED; cp.revision = 3
    d.save(dest / "oferta-soporte.docx")


def insertion(dest):
    """A project report with bullets that a colleague already changed with tracked changes."""
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Proyecto Boreal - Informe de estado"
    page_footer(d)
    d.add_heading("Informe de estado del proyecto Boreal", 0)
    d.add_heading("Alcance", 1)
    d.add_paragraph("El proyecto renueva la red de tres sedes antes del verano.")
    for t in ("Sustituir los conmutadores de Madrid.", "Ampliar la cobertura wifi de Valencia.", "Documentar la red de Bilbao."):
        d.add_paragraph(t, style="List Bullet")
    d.add_heading("Costes", 1)
    d.add_paragraph("El presupuesto aprobado es de 18.000 euros.")
    d.add_heading("Próximos pasos", 1)
    d.add_paragraph("La siguiente reunión de seguimiento será el 20 de abril de 2026.")
    tmp, e = dest / ".base.docx", dest / ".e.json"
    finish(d, tmp)
    e.write_text(json.dumps([
        {"find": "la red de tres sedes", "replace": "la red de cuatro sedes"},
        {"find": "es de 18.000 euros", "replace": "es de 21.500 euros"},
        {"find": "el 20 de abril de 2026", "comment": "¿Podemos adelantarla una semana?"},
    ], ensure_ascii=False), encoding="utf-8")
    ops("edit", str(tmp), str(e), "-o", str(dest / "informe-boreal.docx"), "--track", "--author", "Marta López", "--date", "2026-01-12T09:30:00Z")
    tmp.unlink(); e.unlink()


CASES = {"word-insert-section-tracked": insertion, "word-edit-sets-last-editor": last_editor, "word-review-contract-tracked": contract, "word-colleague-changes": colleague,
         "word-compare-versions": versions, "word-translate-keep-format": translate,
         "word-open-document-guard": locked}

if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[1] not in CASES:
        print(__doc__); print("cases:", ", ".join(CASES)); sys.exit(2)
    out = Path(sys.argv[2]); out.mkdir(parents=True, exist_ok=True)
    CASES[sys.argv[1]](out)
