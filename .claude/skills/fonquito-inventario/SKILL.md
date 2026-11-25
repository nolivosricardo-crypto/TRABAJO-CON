---
name: fonquito-inventario
description: Elabora el Inventario de bienes y servicios adquiridos con el capital semilla que acompaña a la ficha de visita técnica de cada emprendimiento de FonQuito Mujer (hoja "Inventario" del modelo institucional con logo CONQUITO). Usar cuando el técnico pida "el inventario de [emprendimiento]", "inventario de bienes de la visita", "llena la hoja de inventario" o entregue las facturas/contratos pagados con el capital semilla de un emprendimiento.
---

# Inventario de bienes y servicios del capital semilla

Hoja que se entrega junto con la ficha de visita técnica: lista, comprobante por comprobante, lo que el emprendimiento compró con el capital semilla y su estado a la fecha de la visita, con las declaraciones firmadas de la emprendedora y del técnico. El modelo está en `fonquito/plantillas/Modelo_inventario.xlsx` (20 filas de detalle; el comando agrega o quita filas y reubica firmas conservando formato y logo).

## Fuente de los comprobantes (en este orden de preferencia)
1. **Informe final de ejecución / cierre de incubación del emprendimiento** (tabla "VII. De la ejecución presupuestaria y aporte de las contrapartes", columnas **Factura No.** y **Detalle de la inversión**). Es la fuente completa y cuadrada con el capital semilla: **no usar los inventarios anteriores de la técnica de capital semilla como fuente única**; en la práctica estaban incompletos (LUNA MIA 9 de 18, TITHAN 4 de 8, VIVATEC 42 de 53, MARKEZINA 19 de 52), con números de factura cortados o cambiados (VIVATEC, KAMIMO) y sin los meses de ampliación de plazo.
2. Inventarios previos (octubre y diciembre de 2025): solo para contrastar y para tomar números de serie y estados.
3. Cronograma de inversión con las facturas, si no hay informe.

## Cómo leer el informe
- **.docx** (lo más cómodo): `python3 -W ignore -m fonquito inventario --informe "<informe .docx>" ...` lee las tablas con "Detalle de la inversión" (puede haber varias), extrae factura y detalle y clasifica. Probado con 9 emprendimientos; el conteo coincidió con el de la tabla.
- **PDF escaneado** (FAROLA, JCV, ANANAU, LUNA MIA, VIVATEC): sin texto. Renderizar con `pdftoppm -r 150`, rotar con Pillow las páginas apaisadas (algunas quedan rotadas 90° y otras 270°; probar ambos sentidos) y leer. Los números de factura se parten en varias líneas por el ancho de la celda (`001-001-` / `00000000` / `6` = 001-001-000000006): juntarlos. Los subtotales por mes del informe sirven para comprobar que no falta ninguna fila.
- **Cuadre obligatorio:** la suma del Aporte Fonquito de las filas debe igualar el VALOR TOTAL del informe y (capital − remanente) de la BASE DE DATOS del informe `.xlsm`. Reportar la diferencia si no cuadra.

## Datos que hay que tener (pedirlos si faltan)
1. **Emprendimiento:** nombre, RUC, emprendedora, lugar de levantamiento (dirección del negocio) y enlace de Google Maps. Si hay coordenadas en la ficha (0°09'38.0"S 78°27'48.1"W), convertirlas a decimal: `https://maps.google.com/?q=-0.160556,-78.463361`.
2. **Fecha de la visita** en texto ("20 de agosto 2026"): sale de la ficha o del control de reuniones. Si el emprendimiento no tuvo visita ese mes, usar la fecha de su ficha más reciente y decirlo.
3. **Acta de Transacción** (fecha de suscripción): 24, 25, 28 o 29 de julio de 2025 según el emprendimiento (TITHAN, 31 de julio). El informe final la menciona en el texto ("Con fecha ... suscribe el Acta").
4. **Comprobantes**: ver arriba.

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
Con el informe .docx: `python3 -W ignore -m fonquito inventario --informe informe.docx --emprendimiento ... --salida ...` (sin `--items`). Con archivo propio:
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

## Reglas de clasificación (las aplica `--informe`; revisar el resultado)
- **Empretec** → estado y observación "Certificado". **Servicios** (marketing, diseño, desarrollo, asesorías, SENADI, ARCSA, notificación sanitaria, honorarios, alojamiento, fee) → "Realizado" o "Contrato". **Bienes, materiales y empaques** → "Verificado".
- Detalle: el de la inversión; si es genérico ("Mobiliario", "Compra de maquinaria", "Pago Senadi", "Materiales para adecuación") se le agrega lo que dice la factura.
- Comprobantes que no son facturas electrónicas se conservan como vienen y se marcan en observaciones: notas de venta (`NV 33`), liquidaciones de aduana, "INVOICE NO" del exterior, tasas SENADI (`S-1473901`).
- Los consumibles (materia prima, telas, canecas de limpieza, lotes de insumos) quedan "Verificado" por uniformidad: avisar al técnico que podría convenir "Utilizado". Solo los bienes físicos (equipos, maquinaria, mobiliario) se ven en sitio.

## Errores frecuentes del informe que hay que avisar
- Números con dígitos de menos (`01-001-...`, `001-100-00000016`), con 7 dígitos en el último tramo, o repetidos entre emisores distintos (válido).
- Años mal digitados (27/09/2027, 04/02/2025) y aportes del emprendedor/Fonquito invertidos.
- Filas de formato intermedias ("Mes de reporte...") y filas sin monto (ISO 9001 de TITHAN).
- Inventarios previos con la hoja "Inventario" de la ficha `.xlsx` con datos de **otro emprendimiento** (Áltitum Space On / ANANAU): sustituirla.
- Informe "parcial" que cubre todo el capital: tomar la lista como completa si el valor total cuadra.

## Estado del ciclo noviembre 2026 (hecho)
Los 14 inventarios se rehicieron con el informe final: ANANAU 21, BIO1 6, FAROLA 43, JCV SOCIAL 22, KALIMERA 17, KAMIMO 19, LUNA MIA 18, MARKEZINA 52, RUNAWANA 13, SHAMPOOIK 53, SOLUCIONES CBD 20, TEACOMPAÑO 5, TITHAN 8, VIVATEC 53. Pendiente del técnico: fecha y lugar de BIO1, FAROLA y JCV SOCIAL (no visitados en noviembre), lugar de TEACOMPAÑO y VIVATEC, y Acta de Transacción de JCV SOCIAL.
