# -*- coding: utf-8 -*-
"""Inventario de bienes y servicios adquiridos con el capital semilla (hoja que acompaña a la ficha de visita técnica).

Uso:
  python3 -m fonquito inventario --items items.csv --emprendimiento Ananau --ruc 1715310890001 \
      --emprendedor "Maria Helena Calderon Olmedo" --lugar "Gaspar de Carvajal y Simón Bolivar. Tumbaco" \
      --fecha "20 de agosto 2026" --maps https://maps.app.goo.gl/xxxx \
      --acta "Acta de Transacción s/n, suscrita el 29 de julio de 2025" --salida "Inventario Ananau.xlsx"

items.csv / items.xlsx: una fila por comprobante, con columnas (en cualquier orden, sin distinguir mayúsculas):
  comprobante, detalle, serie, estado, ubicacion, evidencia, observaciones
Vacíos: serie = NA, estado = --estado (En curso), ubicacion = --maps.
La hoja se parte de plantillas/Modelo_inventario.xlsx (20 filas de detalle): se agregan o quitan filas y se
reubican las firmas y declaraciones conservando formato, combinaciones y alturas.
"""
import copy
import csv
import re
from pathlib import Path

import openpyxl

PLANTILLA = Path(__file__).parent / "plantillas" / "Modelo_inventario.xlsx"
FILA0, CAP = 15, 20            # primera fila de detalle y filas que trae el modelo
COLS = ("comprobante", "detalle", "serie", "estado", "ubicacion", "evidencia", "observaciones")


def leer_items(ruta):
    ruta = Path(ruta)
    if ruta.suffix.lower() in (".xlsx", ".xlsm"):
        ws = openpyxl.load_workbook(ruta, data_only=True).worksheets[0]
        filas = [[("" if c is None else str(c).strip()) for c in r] for r in ws.iter_rows(values_only=True)]
    else:
        txt = ruta.read_text(encoding="utf-8-sig")
        dial = csv.Sniffer().sniff(txt.splitlines()[0], delimiters=",;\t")
        filas = [[c.strip() for c in r] for r in csv.reader(txt.splitlines(), dial)]
    cab = [c.lower().replace("ó", "o").replace("é", "e").replace("í", "i") for c in filas[0]]
    idx = {c: cab.index(c) for c in COLS if c in cab}
    if "comprobante" not in idx or "detalle" not in idx:
        raise SystemExit("items: faltan las columnas comprobante y detalle")
    out = []
    for r in filas[1:]:
        if not any(r):
            continue
        out.append({c: (r[i] if i < len(r) else "") for c, i in idx.items()})
    return out


SERVICIOS = ("rebranding", "asesor", "servicios", "audio", "representación", "representante", "reformulación", "notificación",
             "registro", "análisis", "packaging", "diseño", "instalaciones eléctricas", "contable", "senadi", "tasa", "desarrollo",
             "capacitación", "marketing", "publicidad", "estrategia", "consultor", "profesional", "mentor", "fee", "abrigos",
             "videos", "sublimación", "fotograf", "tapizado", "página web", "alojamiento", "pauta", "honorarios", "iso 9001",
             "legal", "eventos", "adecuaciones en bodega", "construcción", "producción de prendas")


def leer_informe_docx(ruta):
    """Lee la tabla 'Ejecución presupuestaria' del informe final (.docx): devuelve [(comprobante, detalle, estado, observaciones)].
    Columnas usadas: 'Factura No.' y 'Detalle de la inversión' (más el detalle de la factura si el de la inversión es genérico)."""
    import docx
    n = lambda x: re.sub(r"\s+", " ", x.text.strip())
    d = docx.Document(ruta)
    tablas = [t for t in d.tables if "detalle de la inv" in n(t.rows[0].cells[1]).lower()]
    if not tablas:
        raise SystemExit("No se encontró la tabla con 'Detalle de la inversión' en el .docx")
    out = []
    for tabla in tablas:
        hdr = [n(c).lower() for c in tabla.rows[0].cells]
        fi = next(i for i, h in enumerate(hdr) if h.startswith("factura"))
        for r in tabla.rows:
            c = r.cells
            inv, fa, fac = n(c[1]), n(c[2]), re.sub(r"^(no\.?:?|\.)\s*", "", n(c[fi]), flags=re.I)
            if (not inv or inv.lower().startswith(("detalle", "subtotal", "valor", "porcentaje", "04 de", "mes de"))
                    or n(c[0]).lower().startswith(("concepto", "subtotal")) or not re.search(r"\d", fac)):
                continue
            fac = re.sub(r"\s*-\s*", "-", fac)
            if len(inv) > 110:
                inv = fa
            elif fa and inv.lower().rstrip(".") != fa.lower().rstrip(".") and len(inv) < 60 and not fa.lower().startswith(inv.lower()[:20]):
                inv = f"{inv}: {fa[:110]}"
            if inv.isupper() and len(inv) > 3:
                inv = inv[:1] + inv[1:].lower()
            low = inv.lower()
            if "empretec" in low:
                est, obs = "Certificado", "Certificado"
            elif any(k in low for k in SERVICIOS):
                est, obs = "Realizado", "Factura"
            else:
                est, obs = "Verificado", "Factura"
            if re.match(r"(s-?\d|nota de venta|nv)", fac, re.I):
                obs = "Comprobante SENADI" if fac.upper().startswith("S") and "senadi" in low else "Nota de venta"
            out.append((fac, inv, est, obs))
    return out


def generar(items, salida, emprendimiento, ruc, emprendedor, lugar, fecha, maps="", acta="", estado="En curso",
            convocatoria="QUITO MUJER", anio="2024", asesor="Ricardo Nolivos Cardoso", evidencia=""):
    wb = openpyxl.load_workbook(PLANTILLA)
    ws = wb.worksheets[0]
    if not ws._images:
        raise SystemExit("No se cargó el logo de la plantilla: Pillow no está disponible "
                         "(pip install --target /tmp/pilx pillow y PYTHONPATH=/tmp/pilx).")
    n = len(items)
    delta = n - CAP
    ult_viejo, ult_nuevo = FILA0 + CAP - 1, FILA0 + max(n, 1) - 1
    if delta:
        ini = ult_viejo + 1                                     # fila 35: separador, firmas y declaraciones
        fin = ws.max_row
        fusiones = [str(m) for m in ws.merged_cells.ranges if m.min_row >= ini]
        for m in fusiones:
            ws.unmerge_cells(m)
        alturas = {r: ws.row_dimensions[r].height for r in range(ini, fin + 1)}
        ws.move_range(f"A{ini}:I{fin}", rows=delta, cols=0, translate=False)
        for r, h in alturas.items():
            ws.row_dimensions[r + delta].height = h
        for m in fusiones:
            a, b = m.split(":")
            sh = lambda ref: re.sub(r"\d+", lambda x: str(int(x.group()) + delta), ref)
            ws.merge_cells(f"{sh(a)}:{sh(b)}")
        for r in range(ult_viejo + 1, ult_nuevo + 1):             # filas nuevas con el formato de la última
            for c in range(1, 10):
                ws.cell(r, c)._style = copy.copy(ws.cell(ult_viejo, c)._style)
            ws.row_dimensions[r].height = ws.row_dimensions[ult_viejo].height
    ws["B5"] = f"SEGUIMIENTO EXPOST - FONQUITO MUJER {anio}"
    ws["D7"], ws["D8"], ws["D9"], ws["D10"] = convocatoria, fecha, emprendimiento, ruc
    ws["D11"], ws["D12"], ws["D13"] = emprendedor, lugar, asesor
    for i, it in enumerate(items):
        r = FILA0 + i
        vals = [it.get("comprobante", ""), it.get("detalle", ""), it.get("serie") or "NA", it.get("estado") or estado,
                it.get("ubicacion") or maps, it.get("evidencia") or evidencia, it.get("observaciones", "")]
        for c, v in zip(range(2, 9), vals):
            ws.cell(r, c).value = v
    base = " mediante " + acta if acta else ""
    r_rep, r_ase = 37 + delta, 41 + delta
    ws[f"B{r_rep}"] = (f"Yo, {emprendedor}, en mi calidad de Representante del emprendimiento, {emprendimiento}, con Nº de RUC. {ruc} "
                       f"declaro que he entregado la información fidedigna sobre los servicios y/o bienes que se han descrito y que los mismos "
                       f"formaron parte de las adquisiciones realizadas con el fondo de capital semilla entregado por ConQuito,{base}, "
                       f"mismos que se encuentra a conformidad.")
    ws[f"B{r_ase}"] = (f"Yo, {asesor}, en mi calidad de Asesor de Seguimiento Expost del emprendimiento, {emprendimiento}, declaro que he "
                       f"verificado los servicios y/o bienes anteriormente descritos. Mismos que formaron parte de las adquisiciones realizadas "
                       f"con el fondo de capital semilla entregado por ConQuito,{base}. Estos servicios y/o bienes se encuentra a conformidad.")
    ws.print_area = f"B1:H{43 + delta}"
    ws.title = "Inventario"
    wb.save(salida)
    return n
