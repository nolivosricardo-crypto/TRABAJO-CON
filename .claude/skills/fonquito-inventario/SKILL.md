---
name: fonquito-inventario
description: Elabora el Inventario de bienes y servicios adquiridos con el capital semilla que acompaña a la ficha de visita técnica de cada emprendimiento de FonQuito Mujer (hoja "Inventario" del modelo institucional con logo CONQUITO). Usar cuando el técnico pida "el inventario de [emprendimiento]", "inventario de bienes de la visita", "llena la hoja de inventario" o entregue las facturas/contratos pagados con el capital semilla de un emprendimiento.
---

# Inventario de bienes y servicios del capital semilla

Hoja que se entrega junto con la ficha de visita técnica: lista, comprobante por comprobante, lo que el emprendimiento compró con el capital semilla y su estado a la fecha de la visita, con las declaraciones firmadas de la emprendedora y del técnico. El modelo está en `fonquito/plantillas/Modelo_inventario.xlsx` (20 filas de detalle; el comando agrega o quita filas y reubica firmas conservando formato y logo).

## Datos que hay que tener (pedirlos si faltan)
1. **Emprendimiento:** nombre, RUC, emprendedora, lugar de levantamiento (dirección del negocio) y enlace de Google Maps (el mismo croquis de la ficha).
2. **Fecha de la visita** en texto ("20 de agosto 2026"): sale de la ficha o del control de reuniones.
3. **Acta de Transacción** del emprendimiento (n° y fecha de suscripción; p. ej. "Acta de Transacción s/n, suscrita el 29 de julio de 2025"): se cita en las dos declaraciones.
4. **Comprobantes pagados con el capital semilla** (una fila por comprobante): n° de factura o comprobante (para pagos al ARCSA/NSO, el n° de orden), detalle, estado, y el respaldo que lo sustenta. Se toman de las facturas y del cronograma de inversión de la etapa de incubación y de los informes mensuales de incubación.

## Columnas del archivo de ítems (CSV con `;` o XLSX)
`comprobante; detalle; serie; estado; ubicacion; evidencia; observaciones`

| Columna | Qué poner |
|---|---|
| comprobante | N° de factura (001-001-000000033) u orden de pago (ORD-NSO-2025-14128) |
| detalle | Lo que dice la factura, en lenguaje claro (servicio o bien, con etapa si es por etapas) |
| serie | N° de serie de equipos y maquinaria; `NA` para servicios (por defecto) |
| estado | Servicios: Certificado / En curso / Cumplido. Bienes: Operativo / Bueno (por defecto "En curso") |
| ubicacion | Enlace de Google Maps del negocio (por defecto el `--maps`) |
| evidencia | Dónde está el respaldo: carpeta del mes del informe ("Mes2 Del 25ago-24sep25") o "N.Visita Técnica e Inventario X" |
| observaciones | Tipo de respaldo: Certificado, Contrato, Documento de aprobación, Certificado ARCSA, Factura |

Para bienes físicos (maquinaria, equipos) el técnico debe haberlos visto en la visita: estado y serie salen de la inspección, no de la factura. Los servicios se verifican por contrato, certificado o entregable.

## Comando
```
export PYTHONPATH=/tmp/pilx        # Pillow instalado con: pip install --target /tmp/pilx pillow (el logo se pierde sin él)
python3 -W ignore -m fonquito inventario --items items.csv --emprendimiento "Ananau" --ruc 1715310890001 \
   --emprendedor "Maria Helena Calderon Olmedo" --lugar "Gaspar de Carvajal y Simón Bolivar. Tumbaco" \
   --fecha "20 de agosto 2026" --maps https://maps.app.goo.gl/xxxx \
   --acta "Acta de Transacción s/n, suscrita el 29 de julio de 2025" --salida "Inventario Ananau.xlsx"
```
Opciones: `--estado`, `--evidencia` (valores por defecto), `--anio` (convocatoria, 2024), `--asesor`.

## Controles antes de entregar
- Cada fila corresponde a un comprobante real; sin duplicados y sin facturas de la etapa expost.
- Convocatoria y año del encabezado correctos ("FONQUITO MUJER 2024"; en fichas anteriores aparecía "2023" por error).
- El lugar y la fecha coinciden con la ficha de visita del mismo emprendimiento.
- Convertir a PDF (`soffice --headless --convert-to pdf`) y revisar que logo, filas, declaraciones y firmas queden completas; el modelo ocupa 2 páginas.
- El inventario de la hoja "Inventario" de la ficha `.xlsx` debe ser el mismo; si la ficha trae la hoja vacía, copiar el resultado allí o adjuntar este archivo.
