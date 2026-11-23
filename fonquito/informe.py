# -*- coding: utf-8 -*-
"""Llena el informe mensual .xlsm del técnico (Carátula, Anexo 1 ingresos, Anexo 2 gastos, Anexo 3,
Informe mensual y Estado de resultados) a partir de los Excel ya validados (Ventas_/Gastos_).

Uso:
  python3 -m fonquito informe --formato "09. Informe Octubre X.xlsm" --ventas Ventas_Oct2026_X.xlsx \
      --gastos Gastos_Oct2026_X.xlsx --salida "09. Informe Octubre X.xlsm" \
      [--manual "15/10/2026|1717017592001|001-001-000000779|PROVEEDOR|DESCRIPCIÓN|COSTO OPERATIVO|552.00|0"] \
      [--descripciones "001-100-000000221=CONSUMO DE ALIMENTOS"] [--tipos-gasto "001-005-000013036=GASTO VENTAS"] \
      [--anexo3-texto "texto"]

Reglas: solo entran filas no INVÁLIDAS; los comprobantes no electrónicos (notas de venta) se agregan con --manual.
El .xlsm se edita con openpyxl (keep_vba) y las fórmulas se amplían a las filas reales; las macros no se ejecutan.
"""
import collections
import copy
import datetime
import re
import warnings

import openpyxl
from openpyxl.utils import get_column_letter as L

warnings.simplefilter("ignore")

COMBUSTIBLE = ("EXTRA", "SUPER", "SÚPER", "DIESEL", "DIÉSEL", "ECOPAIS", "ECOPAÍS", "GASOLINA")


def _m(x):
    return "$ " + f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _limpia(txt, n=70):
    t = re.sub(r"\s+", " ", str(txt or "")).strip().upper()
    t = re.sub(r"\bPROGRAMA DE PROGRAMA\b", "PROGRAMA", t)
    return t[:n].rstrip(" ,;.")


def _desc_gasto(txt):
    t = _limpia(txt)
    if any(t == c or t.startswith(c + " ") for c in COMBUSTIBLE):
        return "COMBUSTIBLE"
    return t


def tipo_gasto(desc, proveedor, tipo_excel):
    d = (desc + " " + proveedor).lower()
    if "combustible" in d:
        return "COSTO OPERATIVO"
    if any(k in d for k in ("datos móviles", "internet", "bancarios", "contador", "honorarios", "servicios prestados")):
        return "GASTO ADMINISTRATIVO"
    if any(k in d for k in ("publicidad", "auspicio", "refrigerio", "almuerzo", "alimentos", "bocaditos", "delivery",
                            "servientrega", "entradas", "cine", "libro")):
        return "GASTO VENTAS"
    return tipo_excel or "COSTO OPERATIVO"


def _filas(ws, ini=9):
    for r in ws.iter_rows(min_row=ini, values_only=True):
        if isinstance(r[0], int):
            yield r


def _tabla_bloque(ws, filas, escribir, estilo_fila):
    """Ajusta la tabla del anexo a len(filas) y baja/sube el bloque inferior (total, firmas, notas)."""
    tb = next(iter(ws.tables.values()))
    ref = tb.ref                                   # p. ej. A8:L12
    ult_viejo = int(re.sub(r"[A-Z]+", "", ref.split(":")[1]))
    ult_col = re.sub(r"\d+", "", ref.split(":")[1])
    n = len(filas)
    ult_nuevo = 8 + max(n, 1)
    delta = ult_nuevo - ult_viejo
    maxr = ws.max_row
    ncol = openpyxl.utils.column_index_from_string(ult_col)
    for rr in range(ult_nuevo + 1, ult_viejo + 1):  # si hay menos filas que el modelo, se vacían las sobrantes
        for c in range(1, ncol + 1):
            ws.cell(rr, c).value = None
    if delta:
        ws.move_range(f"A{ult_viejo + 1}:{ult_col}{maxr}", rows=delta, cols=0, translate=False)
        for r in range(maxr, ult_viejo, -1):       # alturas de fila acompañan al bloque
            h = ws.row_dimensions[r].height
            if r + delta > 0:
                ws.row_dimensions[r + delta].height = h
    base = max(ult_viejo, 9)
    for rr in range(9, ult_nuevo + 1):
        if rr > ult_viejo:                          # filas nuevas heredan el estilo de la última fila de datos
            for c in range(1, ncol + 1):
                ws.cell(rr, c)._style = copy.copy(ws.cell(base if base <= ult_viejo else 9, c)._style)
        ws.row_dimensions[rr].height = ws.row_dimensions[9].height
    for i, f in enumerate(filas):
        escribir(9 + i, i, f)
    tb.ref = f"A8:{ult_col}{ult_nuevo}"
    if tb.autoFilter is not None:
        tb.autoFilter.ref = tb.ref
    if ws.print_area:
        pa = ws.print_area if isinstance(ws.print_area, str) else str(ws.print_area)
        m = re.match(r"'?([^'!]+)'?!\$A\$1:\$([A-Z]+)\$(\d+)", pa)
        if m:
            ws.print_area = f"A1:{m.group(2)}{int(m.group(3)) + delta}"
    return ult_nuevo, ult_nuevo + 1                 # última fila de datos, fila de TOTAL


def llenar(formato, ventas, gastos, salida, manuales=(), descripciones=None, tipos=None, texto_anexo3=None):
    descripciones, tipos = descripciones or {}, tipos or {}
    wb = openpyxl.load_workbook(formato, keep_vba=True)
    a1, a2, a3, im = wb["ANEXO 1"], wb["ANEXO 2"], wb["ANEXO 3"], wb["INFORME MENSUAL"]

    # ---- ventas (ANEXO 1)
    vh = openpyxl.load_workbook(ventas)["Registro de Ventas"]
    filas_v = [r for r in _filas(vh, 10) if "INVÁLIDA" not in str(r[12] or "")]
    if not filas_v:
        filas_v = [r for r in _filas(vh) if "INVÁLIDA" not in str(r[12] or "")]

    def esc_v(rr, i, r):
        vals = {1: i + 1, 2: r[1], 3: str(r[2]), 4: str(r[3]), 5: r[4],
                6: descripciones.get(str(r[3])) or _limpia(r[5]), 7: r[6] or "NACIONAL", 8: r[7] or "APLICA",
                9: r[8], 10: r[9], 11: r[10]}
        for c, x in vals.items():
            a1.cell(rr, c).value = x
        a1.cell(rr, 12).value = f"=J{rr}+K{rr}"
        a1.cell(rr, 2).number_format = "dd/mm/yyyy"
        a1.cell(rr, 3).number_format = "@"
        a1.cell(rr, 4).number_format = "@"
        for c in (10, 11):
            a1.cell(rr, c).number_format = "#,##0.00"
        a1.cell(rr, 12).number_format = "\\$#,##0.00"

    ult1, tot1 = _tabla_bloque(a1, filas_v, esc_v, None)
    for col in "JKL":
        a1[f"{col}{tot1}"] = f"=SUM({col}9:{col}{ult1})"

    # ---- gastos (ANEXO 2)
    gh = openpyxl.load_workbook(gastos)["Registro de Gastos"]
    regs = []
    for r in _filas(gh, 10):
        if "INVÁLIDA" in str(r[11] or ""):
            continue
        fac = str(r[3])
        desc = descripciones.get(fac) or _desc_gasto(r[5])
        t = tipos.get(fac) or tipo_gasto(desc.lower(), str(r[4]).lower(), r[7])
        regs.append([r[1], str(r[2]), fac, r[4], desc, r[6] or "NACIONAL", t, r[8], r[9]])
    for m in manuales:                              # fecha|ruc|factura|proveedor|descripcion|tipo|subtotal|iva
        f, ruc, fac, prov, desc, t, sub, iva = [x.strip() for x in m.split("|")]
        regs.append([datetime.datetime.strptime(f, "%d/%m/%Y"), ruc, fac, prov, desc.upper(), "NACIONAL", t, float(sub), float(iva)])
    regs.sort(key=lambda x: x[0])

    def esc_g(rr, i, x):
        for c, val in enumerate([i + 1] + x, 1):
            a2.cell(rr, c).value = val
        a2.cell(rr, 11).value = f"=I{rr}+J{rr}"
        a2.cell(rr, 2).number_format = "dd/mm/yyyy"
        a2.cell(rr, 3).number_format = "@"
        a2.cell(rr, 4).number_format = "@"
        for c in (9, 10, 11):
            a2.cell(rr, c).number_format = "#,##0.00"

    ult2, tot2 = _tabla_bloque(a2, regs, esc_g, None)
    for col in "IJK":
        a2[f"{col}{tot2}"] = f"=SUM({col}9:{col}{ult2})"

    # ---- informe mensual: rangos a las filas reales
    im["D14"] = f"=SUMIF('ANEXO 1'!$H$9:$H${ult1},\"APLICA\",'ANEXO 1'!$J$9:$J${ult1})"
    for r, t in ((20, "COSTO OPERATIVO"), (21, "GASTO ADMINISTRATIVO"), (22, "GASTO VENTAS")):
        im[f"D{r}"] = f"=SUMIF('ANEXO 2'!$H$9:$H${ult2},\"{t}\",'ANEXO 2'!$I$9:$I${ult2})"

    # ---- cobertura (Anexo 3): el técnico/emprendedora escribe lo cualitativo; si falta, se redacta con cifras
    tt = collections.Counter()
    for x in regs:
        tt[x[6]] += x[7]
    ing = sum(r[9] for r in filas_v)
    gas = sum(tt.values())
    res = ing - gas
    if texto_anexo3:
        a3["A13"] = texto_anexo3
    elif not (a3["A13"].value or "").strip():
        a3["A13"] = (f"En el período facturó {_m(ing)} (sin IVA) mediante {len(filas_v)} facturas de venta. Los gastos del mes suman {_m(gas)} "
                     f"(sin IVA): costos de producción {_m(tt['COSTO OPERATIVO'])}, gastos administrativos {_m(tt['GASTO ADMINISTRATIVO'])} "
                     f"y gastos de ventas {_m(tt['GASTO VENTAS'])}. El resultado es una {'utilidad' if res >= 0 else 'pérdida'} de {_m(abs(res))}.")
    wb.save(salida)
    return {"ventas": len(filas_v), "gastos": len(regs), "ingresos": ing, "gastos_total": gas,
            "por_tipo": dict(tt), "resultado": res, "fila_total_ventas": tot1, "fila_total_gastos": tot2,
            "registros_gasto": regs}
