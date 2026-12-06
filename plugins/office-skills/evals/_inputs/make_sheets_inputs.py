#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1,<4", "reportlab>=4,<5", "lxml>=5,<7"]
# ///
"""make_sheets_inputs.py CASE DEST - synthetic input files of the sheets eval cases.

Everything is invented and deterministic. The received workbook looks like one saved by Excel:
every formula carries its cached result, there is a calcChain, a chart, a data validation, a
conditional format, a comment, a hidden sheet, frozen panes and a defined name used in formulas.
The PDF report has two ruled tables with Spanish number formats (1.234.567,89, 5,3 %, codes with
leading zeros) between headings and paragraphs.
"""
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def received_workbook(dest):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation

    products = [("Router X200", 120, 179.90), ("Switch S24", 45, 249.00),
                ("Punto de acceso A6", 300, 89.50), ("Cable Cat6 (caja)", 80, 64.75)]
    wb = Workbook()
    ws = wb.active
    ws.title = "Ventas"
    ws.append(["Producto", "Unidades", "Precio", "Importe"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    for i, (name, units, price) in enumerate(products, start=2):
        ws.append([name, units, price, f"=B{i}*C{i}"])
        ws[f"C{i}"].number_format = '#,##0.00 "€"'
        ws[f"D{i}"].number_format = '#,##0.00 "€"'
    n = len(products) + 1
    ws[f"A{n + 1}"] = "Total sin IVA"
    ws[f"D{n + 1}"] = f"=SUM(D2:D{n})"
    ws[f"A{n + 2}"] = "Total con IVA"
    ws[f"D{n + 2}"] = f"=D{n + 1}*(1+IVA)"
    for r in (n + 1, n + 2):
        ws[f"A{r}"].font = Font(bold=True)
        ws[f"D{r}"].font = Font(bold=True)
        ws[f"D{r}"].number_format = '#,##0.00 "€"'
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 14
    ws.freeze_panes = "A2"
    ws["C2"].comment = Comment("Precio de tarifa del distribuidor, sin descuentos.", "Compras")
    dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", showErrorMessage=True,
                        error="Las unidades no pueden ser negativas")
    ws.add_data_validation(dv)
    dv.add(f"B2:B{n}")
    ws.conditional_formatting.add(f"D2:D{n}", CellIsRule(operator="greaterThan", formula=["20000"],
                                                           fill=PatternFill("solid", fgColor="C6EFCE")))
    ch = BarChart()
    ch.title = "Importe por producto"
    ch.add_data(Reference(ws, min_col=4, min_row=1, max_row=n), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n))
    ws.add_chart(ch, "F2")

    par = wb.create_sheet("Parámetros")
    par["A1"], par["B1"] = "IVA", 0.21
    par["B1"].number_format = "0%"
    wb.defined_names["IVA"] = DefinedName("IVA", attr_text="'Parámetros'!$B$1")

    res = wb.create_sheet("Resumen")
    res["A1"], res["B1"] = "Total sin IVA", f"=Ventas!D{n + 1}"
    res["A2"], res["B2"] = "Total con IVA", f"=Ventas!D{n + 2}"
    res["A3"], res["B3"] = "Producto con más importe", f"=INDEX(Ventas!A2:A{n},MATCH(MAX(Ventas!D2:D{n}),Ventas!D2:D{n},0))"
    res.column_dimensions["A"].width = 26
    res.column_dimensions["B"].width = 20
    for r in (1, 2):
        res[f"B{r}"].number_format = '#,##0.00 "€"'
    notes = wb.create_sheet("Notas")
    notes["A1"] = "Tarifa revisada en diciembre de 2025. No borrar esta hoja."
    notes.sheet_state = "hidden"
    wb.properties.creator = "Departamento comercial"
    tmp = Path(str(dest) + ".tmp")
    wb.save(tmp)

    # cached results, as Excel stores them, and a calcChain
    amounts = [u * p for _, u, p in products]
    total = sum(amounts)
    best = products[amounts.index(max(amounts))][0]
    cached = {"Ventas": {f"D{i}": a for i, a in enumerate(amounts, start=2)}}
    cached["Ventas"][f"D{n + 1}"] = total
    cached["Ventas"][f"D{n + 2}"] = total * 1.21
    cached["Resumen"] = {"B1": total, "B2": total * 1.21, "B3": best}
    with zipfile.ZipFile(tmp) as zi, zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zo:
        wbx = zi.read("xl/workbook.xml").decode()
        names = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', wbx)
        rels = zi.read("xl/_rels/workbook.xml.rels").decode()
        part_of = {}
        for nm, rid in names:
            t = re.search(r'Id="%s"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="%s"' % (rid, rid), rels)
            tgt = (t.group(1) or t.group(2)).lstrip("/")
            part_of[nm] = tgt if tgt.startswith("xl/") else "xl/" + tgt
        chain = []
        for it in zi.infolist():
            d = zi.read(it.filename)
            sheet = next((nm for nm, p in part_of.items() if p == it.filename), None)
            if sheet in cached:
                root = etree.fromstring(d)
                sid = [nm for nm, _ in names].index(sheet) + 1
                for c in root.iter(f"{{{S}}}c"):
                    if c.get("r") in cached[sheet] and c.find(f"{{{S}}}f") is not None:
                        v = c.find(f"{{{S}}}v")
                        v = v if v is not None else etree.SubElement(c, f"{{{S}}}v")
                        val = cached[sheet][c.get("r")]
                        if isinstance(val, str):
                            c.set("t", "str"); v.text = val
                        else:
                            v.text = repr(round(val, 10))
                        chain.append((c.get("r"), sid))
                d = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            if it.filename == "xl/workbook.xml":
                d = d.replace(b"<calcPr ", b"<calcPr ") if b"<calcPr" in d else \
                    d.replace(b"</workbook>", b'<calcPr calcId="191029"/></workbook>')
            if it.filename == "[Content_Types].xml":
                d = d.replace(b"</Types>", b'<Override PartName="/xl/calcChain.xml" ContentType="application/'
                              b'vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>')
            if it.filename == "xl/_rels/workbook.xml.rels":
                d = d.replace(b"</Relationships>", b'<Relationship Id="rIdCc1" Type="http://schemas.openxmlformats.org/'
                              b'officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>')
            if it.filename == "docProps/app.xml":
                d = re.sub(rb"<Application>[^<]*</Application>", b"<Application>Microsoft Excel</Application>", d)
            zo.writestr(it, d)
        cc = "".join(f'<c r="{r}" i="{i}"/>' for r, i in chain)
        zo.writestr("xl/calcChain.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                                         f'<calcChain xmlns="{S}">{cc}</calcChain>')
    tmp.unlink()


def pdf_report(dest):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    st = getSampleStyleSheet()
    grid = TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                       ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                       ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                       ("ALIGN", (2, 1), (-1, -1), "RIGHT")])
    t1 = [["Región", "Código", "Ventas 2025", "Ventas 2026", "Variación"],
          ["Norte", "007", "1.234.567,89", "1.300.000,00", "5,3 %"],
          ["Sur", "012", "987.654,32", "950.123,45", "-3,8 %"],
          ["Centro", "003", "2.000.000,00", "2.150.500,10", "7,5 %"],
          ["Levante", "021", "1.456.789,01", "1.502.300,00", "3,1 %"],
          ["Islas", "030", "512.340,55", "498.700,00", "-2,7 %"]]
    t2 = [["Trimestre", "Personal", "Marketing", "Otros", "Total"],
          ["T1", "410.250,00 €", "85.300,50 €", "12.400,00 €", "507.950,50 €"],
          ["T2", "415.900,00 €", "92.150,75 €", "(3.200,00) €", "504.850,75 €"],
          ["T3", "398.700,00 €", "60.000,00 €", "8.950,25 €", "467.650,25 €"],
          ["T4", "430.120,00 €", "120.480,00 €", "15.000,00 €", "565.600,00 €"]]
    story = [Paragraph("Informe de ventas por regiones 2026", st["Title"]),
             Paragraph("Resumen preparado por el área comercial con las cifras de cierre del ejercicio. "
                       "Las ventas se expresan en euros sin IVA.", st["BodyText"]), Spacer(1, 12),
             Paragraph("1. Ventas por región", st["Heading2"]), Table(t1, style=grid), Spacer(1, 12),
             Paragraph("La región Centro sigue siendo la de mayor volumen; Sur e Islas bajan ligeramente.",
                       st["BodyText"]), PageBreak(),
             Paragraph("2. Gastos por trimestre", st["Heading2"]), Table(t2, style=grid), Spacer(1, 12),
             Paragraph("En T2, «Otros» es negativo por la devolución de una fianza.", st["BodyText"])]
    doc = SimpleDocTemplate(str(dest), pagesize=A4, title="Informe de ventas por regiones 2026",
                            author="Área comercial", creator="make_sheets_inputs", invariant=1)
    doc.build(story)


def main():
    case, dest = sys.argv[1], Path(sys.argv[2])
    dest.mkdir(parents=True, exist_ok=True)
    if case == "sheets-update-received-workbook":
        received_workbook(dest / "ventas-2026.xlsx")
    elif case == "sheets-pdf-tables-to-excel":
        pdf_report(dest / "informe-ventas-regiones.pdf")
    elif case == "sheets-budget-from-scratch":
        pass   # no input files: everything is in the prompt
    else:
        sys.exit(f"unknown case {case}")


if __name__ == "__main__":
    main()
