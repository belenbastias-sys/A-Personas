# Seguimiento de firma — Procedimientos de SST (Orizon S.A.)

Scripts para generar en cada corte (lunes, miércoles y viernes 08:00):

1. `Control_Avance_Firma_SST_Respaldo_Gestion_<AAAAMMDD>.xlsx`: control automatizado y respaldo de gestión. Hojas: Control, Resumen por Supervisor, Detalle Pendientes y Export_Buk (oculta). Formato acordado el 30-11-2026: sin hoja de notas ni gráfico; tablas "Por localidad" y "Por gerencia"; Detalle sin columnas Fuero ni Filtro Documental.
2. `Correos_Seguimiento_Firma_SST_Supervisores_<AAAAMMDD>_<HHMM>.docx`: un correo por supervisor con pendientes.

Ningún archivo de datos (exports de Buk, Excel o Word generados) se guarda en este repositorio, porque contienen datos personales.

## Uso

```bash
# 1) Excel: export actual + export del corte anterior (para la columna Δ)
python3 build_control.py <reporte_firma_actual.xlsx> <reporte_firma_anterior.xlsx> Control_Avance_Firma_SST_Respaldo_Gestion_AAAAMMDD.xlsx

# 2) Recalcular fórmulas (LibreOffice)
python3 <ruta-skill-xlsx>/scripts/recalc.py Control_Avance_Firma_SST_Respaldo_Gestion_AAAAMMDD.xlsx 350

# 3) Word: usa los .pkl que deja el paso 1 junto al Excel
python3 build_correos.py Control_Avance_Firma_SST_Respaldo_Gestion_AAAAMMDD.xlsx Correos_Seguimiento_Firma_SST_Supervisores_AAAAMMDD_HHMM.docx "DD-MM-AAAA HH:MM"
```

Fuente esperada: Buk, *Reporte de Firma Documentos OK 2026*, con 5 filas de metadatos y el encabezado en la fila 6. La fecha y hora de generación se leen de la fila 2.

## Criterios fijos

- Campaña: el nombre de archivo contiene `SST-OR-MR` (procedimientos MR-005/006/007/008/010). El resto de los documentos del export queda fuera.
- Solo trabajadores Activos. Incluye Coquimbo y El Golf como bloques separados de "Coronel y plantas".
- Pendiente = `Estado Firma Trabajador(a) == "No firmado"`. La empresa no firma (No Requiere Firma).
- Plazo: hasta el viernes 18-12-2026 (extendido el 10-12-2026; antes 01-12-2026). Se configura en la constante VENCE de los tres scripts; el plazo en días hábiles se calcula solo. Feriados 08-12 y 25-12. 🟢 ≤ plazo−2 · 🟡 ≤ plazo · 🔴 > plazo.
- Semáforo por supervisor según % firmado: ✅ completo · 🟢 ≥80% · 🟡 50–79% · 🔴 <50%.
- Códigos de `Filtro documental` obsoletos (ETI, A1–A4, BB, E): se dejan en blanco, sin borrar la fila. Fuero se separa del resto, y las fichas F se separan de T/E/D.
- Control de duplicados: RUT + Nombre de Archivo (se detiene si encuentra alguno).
- Correos: `@orizon.cl` se reemplaza por `@nutrisco.com` en Correo Supervisor, Email y Email Personal (desde 07-12-2026). Export_Buk conserva el dato crudo de Buk.
- Paleta azul (#1F4E79 / #2E75B6 / #DDEBF7), sin naranja. Firma de correos: "Equipo SST Orizon S.A.".

## Lotes de emisión

Cada lote se controla por separado, según la fecha de creación del documento (instrucción de Belén del 11-12-2026). Se define con variables de entorno, que usan los tres scripts:

- Lote 24-11 (por defecto): `LOTE_DESDE=2026-11-24 LOTE_HASTA=2026-11-30`. Histórico: `historico_cortes_sst.csv`.
- Lote temporada: `LOTE_DESDE=2026-12-10 LOTE_HASTA=2026-12-31 LOTE_NOMBRE="Lote temporada 10/11-12" LOTE_TAG=_lote_temporada`. Histórico: `historico_cortes_sst_lote_temporada.csv`.

Antes de procesar el lote de temporada se corre `dedup_lote.py`: Buk emitió el MR-008 dos o tres veces a la misma persona y ficha. El script deja una copia por persona (la firmada o, si no hay, la más reciente), escribe un export depurado y un Excel con las copias que SST debe anular en Buk. El conteo es por persona.

```bash
python3 dedup_lote.py <reporte.xlsx> rf_dedup.xlsx Duplicados_MR008_Lote_Temporada_AAAAMMDD.xlsx 2026-12-10 2026-12-31
```

## Listado de cierre

`python3 build_cierre.py <reporte_firma.xlsx> Cierre_Campana_Firma_SST_Pendientes_<AAAAMMDD_HHMM>.xlsx` arma el listado de pendientes al cierre en tres grupos: Con fuero, Flota (embarcados, nómina Coronel Rol Flota) y Resto. Incluye la acción propuesta para cada grupo y columnas de gestión para la Bitácora de Compromisos.

## Histórico de cortes

`build_control.py` mantiene `historico_cortes_sst.csv` junto al Excel de salida (una fila por corte, se actualiza por fecha y hora de generación, sin duplicar). Ese CSV alimenta el Registro de cortes de la hoja Control. Copia en `historico/` (solo cifras agregadas, sin datos personales): antes de cada corte se copia junto al Excel de salida y después se actualiza en el repositorio. Si se pierde, se reconstruye corriendo build_control.py sobre los reportes anteriores en orden.

Pasado el plazo (VENCE), las columnas de seguimiento del Detalle siguen con los lunes, miércoles y viernes de la semana siguiente al corte, y los correos dicen "plazo vencido" y piden firmar a la brevedad.

El lote de temporada se corre con `LOTE_HASTA=2026-12-16` desde el corte del 29-12: los MR-008 creados desde el 17-12 son de ingresos nuevos y no se mezclan con el lote.

La hoja Export_Buk se lee hasta max(30.000, filas del export + 1.000). Los exports de Buk cambian de rango de fechas entre un día y otro; el filtro de campaña deja solo los procedimientos SST.
