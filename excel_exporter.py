"""
Generador nativo de archivos Excel (.xlsx OpenXML) fiel al formato oficial provisto en:
formatoExcel/FormatoTablaEquivalencias.xlsx
Columnas y bloques del formato:
  - Columna A: Semestre (ej. Cuarto Semestre, Quinto Semestre, Sexto Semestre, Séptimo Semestre, Octavo Semestre) con texto vertical
  - Columna B: ME FALTAN CURSAR ESTAS MATERIAS (UPIICSA): (listado de todas las materias que te falten cursar)
  - Columna D: Código (si existe) de las materias en la Universidad Destino
  - Columna E: Materias en Universidad Destino
  - Columna G: Sugerencia de Equivalencia (listado de materias de la UPIICSA que consideres tienen equivalencia en tu universidad destino)
"""

import io
import os
import zipfile
from xml.sax.saxutils import escape

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FORMATO_OFICIAL_PATH = os.path.join(BASE_DIR, "formatoExcel", "FormatoTablaEquivalencias.xlsx")

SEMESTRE_NAMES = {
    4: "  Cuarto Semestre",
    5: "  Quinto Semestre",
    6: "  Sexto Semestre",
    7: "  Séptimo Semestre",
    8: "  Octavo Semestre",
}


def obtener_plantilla_oficial_bytes() -> bytes:
    """Devuelve directamente el archivo FormatoTablaEquivalencias.xlsx de la carpeta formatoExcel."""
    if os.path.isfile(FORMATO_OFICIAL_PATH):
        with open(FORMATO_OFICIAL_PATH, "rb") as fh:
            return fh.read()
    return generar_xlsx_equivalencias({}, [], {})


def _cell_str(col: str, row: int, val: str, style: int) -> str:
    txt = escape(str(val or ""))
    if not txt:
        return f'<c r="{col}{row}" s="{style}"/>'
    return f'<c r="{col}{row}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{txt}</t></is></c>'


def generar_xlsx_equivalencias(propuesta: dict, detalles: list, alumno: dict = None) -> bytes:
    """
    Genera un archivo .xlsx siguiendo la estructura exacta de FormatoTablaEquivalencias.xlsx:
      - Fila 1:
          A1:B1 (estilo 2, fondo amarillo, letra verde): 'ME FALTAN CURSAR ESTAS MATERIAS (UPIICSA):'
          C1 (estilo 3, borde)
          D1:E1 (estilo 4, fondo azul #0070C0, letra blanca): 'Materias en Universidad Destino'
          F1 (estilo 3, borde)
          G1 (estilo 5, letra verde con borde): 'Sugerencia de Equivalencia '
      - Filas agrupadas por Semestre (4° a 8° semestre o los semestres con materias registradas),
        con la columna A combinada verticalmente por bloque de semestre (estilo 6, rotación 90°).
    """
    if not detalles and os.path.isfile(FORMATO_OFICIAL_PATH):
        return obtener_plantilla_oficial_bytes()

    # Agrupar detalles por semestre (4 a 8)
    grupos: dict[int, list[dict]] = {}
    for d in detalles:
        try:
            sem = int(d.get("semestre_upiicsa") or 7)
        except Exception:
            sem = 7
        if sem < 4 or sem > 8:
            sem = 7
        grupos.setdefault(sem, []).append(d)

    if not grupos:
        grupos = {7: [{} for _ in range(6)], 8: [{} for _ in range(8)]}

    rows_xml = []
    merges = []

    # Fila 1: Encabezados idénticos a FormatoTablaEquivalencias.xlsx
    rows_xml.append(
        '<row r="1" spans="1:10">'
        + _cell_str("A", 1, "ME FALTAN CURSAR ESTAS MATERIAS (UPIICSA):", 2)
        + _cell_str("B", 1, "", 2)
        + _cell_str("C", 1, "", 3)
        + _cell_str("D", 1, "Materias en Universidad Destino", 4)
        + _cell_str("E", 1, "", 4)
        + _cell_str("F", 1, "", 3)
        + _cell_str("G", 1, "Sugerencia de Equivalencia ", 5)
        + "</row>"
    )

    cur_row = 2
    semestres_ordenados = sorted(grupos.keys())
    for idx_s, sem in enumerate(semestres_ordenados):
        items = grupos[sem]
        # Garantizar al menos 4 filas por bloque de semestre para que la etiqueta vertical luzca igual al formato
        while len(items) < 4:
            items.append({})

        start_row = cur_row
        sem_label = SEMESTRE_NAMES.get(sem, f"  {sem}.º Semestre")

        for i, item in enumerate(items):
            r = cur_row
            a_val = sem_label if i == 0 else ""
            b_val = item.get("materia_upiicsa") or ""
            d_val = item.get("clave_destino") or ""
            e_val = item.get("materia_destino") or ""
            g_val = item.get("sugerencia_equivalencia") or item.get("observaciones") or (b_val if e_val else "")

            rows_xml.append(
                f'<row r="{r}" spans="1:10">'
                + _cell_str("A", r, a_val, 6)
                + _cell_str("B", r, b_val, 3)
                + _cell_str("C", r, "", 3)
                + _cell_str("D", r, d_val, 3)
                + _cell_str("E", r, e_val, 3)
                + _cell_str("F", r, "", 3)
                + _cell_str("G", r, g_val, 3)
                + "</row>"
            )
            cur_row += 1

        end_row = cur_row - 1
        if end_row > start_row:
            merges.append(f'<mergeCell ref="A{start_row}:A{end_row}"/>')

        # Fila separadora entre bloques de semestre (como la fila 8 en FormatoTablaEquivalencias.xlsx)
        if idx_s < len(semestres_ordenados) - 1:
            r = cur_row
            rows_xml.append(
                f'<row r="{r}" spans="1:10">'
                + _cell_str("A", r, "", 3)
                + _cell_str("B", r, "", 3)
                + _cell_str("C", r, "", 3)
                + _cell_str("D", r, "", 3)
                + _cell_str("E", r, "", 3)
                + _cell_str("F", r, "", 3)
                + _cell_str("G", r, "", 3)
                + "</row>"
            )
            cur_row += 1

    merge_xml = f'<mergeCells count="{len(merges)}">{"".join(merges)}</mergeCells>' if merges else ""

    sheet_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews>
    <sheetView tabSelected="1" zoomScale="120" workbookViewId="0"/>
  </sheetViews>
  <sheetFormatPr baseColWidth="10" defaultRowHeight="16"/>
  <cols>
    <col min="1" max="1" width="7.5" customWidth="1"/>
    <col min="2" max="2" width="38.0" customWidth="1"/>
    <col min="3" max="3" width="5.5" customWidth="1"/>
    <col min="4" max="4" width="22.0" customWidth="1"/>
    <col min="5" max="5" width="52.0" customWidth="1"/>
    <col min="6" max="6" width="5.5" customWidth="1"/>
    <col min="7" max="7" width="38.0" customWidth="1"/>
  </cols>
  <sheetData>
    {"".join(rows_xml)}
  </sheetData>
  {merge_xml}
</worksheet>"""

    # Estilos idénticos a FormatoTablaEquivalencias.xlsx
    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF00B050"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0070C0"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF000000"/></left>
      <right style="thin"><color rgb="FF000000"/></right>
      <top style="thin"><color rgb="FF000000"/></top>
      <bottom style="thin"><color rgb="FF000000"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center" textRotation="90"/>
    </xf>
  </cellXfs>
</styleSheet>"""

    workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Tabla de Equivalencias" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""

    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()
