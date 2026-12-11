import sys, re, pandas as pd, numpy as np, datetime as dt, openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
SRC, OUT = sys.argv[1], sys.argv[2]
import os
LOTE_DESDE = pd.Timestamp(os.environ.get('LOTE_DESDE','2026-11-24')); LOTE_HASTA = pd.Timestamp(os.environ.get('LOTE_HASTA','2026-11-30'))
LOTE_NOMBRE = os.environ.get('LOTE_NOMBRE','Lote 24-11')
VENCE = dt.date(2026, 12, 18)  # plazo extendido (antes 01-12-2026)
t = next(openpyxl.load_workbook(SRC, read_only=True).worksheets[0].iter_rows(min_row=2, max_row=2, values_only=True))[0]
m = re.search(r"(\d{2})/(\d{2})/(\d{4}) a las (\d{2}):(\d{2})(AM|PM)", t)
GEN = dt.datetime(int(m[3]), int(m[2]), int(m[1]), int(m[4]) % 12 + (12 if m[6] == "PM" else 0), int(m[5]))
n = pd.read_excel(SRC, header=5)
for c in ("Correo Supervisor", "Email", "Email Personal"):
    if c in n: n[c] = n[c].astype("string").str.replace(r"@orizon\.cl\b", "@nutrisco.com", case=False, regex=True)
_fc = pd.to_datetime(n['Fecha Creación'], errors='coerce')
s = n[n['Nombre de Archivo'].str.contains('SST-OR-MR', na=False) & (n.Estado == 'Activo') & (_fc >= LOTE_DESDE) & (_fc < LOTE_HASTA + pd.Timedelta(days=1))]
p = s[s['Estado Firma Trabajador(a)'] == 'No firmado'].copy()
fz = p['Filtro documental'].astype(str).str.upper().str.contains('FUERO')
fl = p['Nomina de Pago'].astype(str).str.strip().str.casefold().eq('coronel rol flota')
p['Segmento cierre'] = ['Con fuero' if a else ('Flota (embarcados)' if b else 'Resto') for a, b in zip(fz, fl)]
p['Procedimiento SST'] = p['Nombre de Archivo'].str.extract(r'(SST-OR-MR-\d+)')[0]
p['Días hábiles desde emisión'] = int(np.busday_count(LOTE_DESDE.date() + dt.timedelta(days=1), (GEN.date() + dt.timedelta(days=1)), holidays=['2026-12-08']))
acc = {'Con fuero': 'Validar con Relaciones Laborales/SST: licencia pre/post natal; firma diferida al reintegro o envío a correo personal.',
       'Flota (embarcados)': 'Coordinar con Flota la firma al recalar (supervisor de nave).',
       'Resto': 'Escalar a jefatura de área; compromiso de firma con fecha.'}
p['Acción propuesta'] = p['Segmento cierre'].map(acc)
order = {'Con fuero': 0, 'Flota (embarcados)': 1, 'Resto': 2}
p = p.sort_values(['Segmento cierre', 'Nombre Supervisor', 'Nombre Completo'], key=lambda c: c.map(order) if c.name == 'Segmento cierre' else c)
emit, firm = len(s), int((s['Estado Firma Trabajador(a)'] == 'Firmado').sum())
AZ, MED, CEL, TOT = "1F4E79", "2E75B6", "DDEBF7", "BDD7EE"
th = Side(style='thin', color='BFBFBF'); B = Border(left=th, right=th, top=th, bottom=th)
def hdr(ws, r, cols, fill=AZ):
    for i, c in enumerate(cols):
        x = ws.cell(r, 1 + i, c); x.font = Font(bold=True, color='FFFFFF'); x.fill = PatternFill('solid', fgColor=fill); x.border = B
        x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[r].height = 32
wb = Workbook(); rs = wb.active; rs.title = 'Resumen Cierre'
rs['A1'] = f'Pendientes de firma Procedimientos de SST — {LOTE_NOMBRE} — al {GEN:%d-%m-%Y %H:%M}'; rs['A1'].font = Font(bold=True, size=14, color=AZ)
rs['A2'] = f'Emitidos (Activos) {emit} · Firmados {firm} ({firm/emit:.1%}) · Pendientes {len(p)} de {p["Número de Documento"].nunique()} personas · Plazo vencido el 01-12-2026'.replace('.', ',', 1) if False else f'Emitidos (Activos) {emit} · Firmados {firm} ({firm/emit*100:.1f}%) · Pendientes {len(p)} de {p["Número de Documento"].nunique()} personas · ' + (f'Plazo de firma hasta el {VENCE:%d-%m-%Y}' if GEN.date() <= VENCE else f'Plazo vencido el {VENCE:%d-%m-%Y}')
segs = ['Con fuero', 'Flota (embarcados)', 'Resto']; areas = sorted(p['Nombre Área'].unique())
hdr(rs, 4, ['Segmento'] + areas + ['Total docs', 'Personas', 'Acción propuesta'])
for i, sg in enumerate(segs):
    r = 5 + i; q = p[p['Segmento cierre'] == sg]; rs.cell(r, 1, sg).font = Font(bold=True)
    for j, a in enumerate(areas): rs.cell(r, 2 + j, int((q['Nombre Área'] == a).sum()))
    rs.cell(r, 2 + len(areas), len(q)).font = Font(bold=True); rs.cell(r, 3 + len(areas), int(q['Número de Documento'].nunique()))
    rs.cell(r, 4 + len(areas), acc[sg]).alignment = Alignment(wrap_text=True, vertical='top')
    for j in range(1, 5 + len(areas)): rs.cell(r, j).border = B
    rs.row_dimensions[r].height = 45
r = 8; rs.cell(r, 1, 'TOTAL').font = Font(bold=True)
for j in range(2, 3 + len(areas)): rs.cell(r, j, f'=SUM({L(j)}5:{L(j)}7)').font = Font(bold=True)
rs.cell(r, 3 + len(areas), int(p['Número de Documento'].nunique())).font = Font(bold=True, color='0000FF')
for j in range(1, 5 + len(areas)): rs.cell(r, j).fill = PatternFill('solid', fgColor=TOT); rs.cell(r, j).border = B
rs.column_dimensions['A'].width = 22
for j in range(2, 4 + len(areas)): rs.column_dimensions[L(j)].width = 16
rs.column_dimensions[L(4 + len(areas))].width = 60; rs.sheet_view.showGridLines = False
d = wb.create_sheet('Pendientes Cierre')
d['A1'] = f'Pendientes de firma — {LOTE_NOMBRE} — {GEN:%d-%m-%Y %H:%M}'; d['A1'].font = Font(bold=True, size=14, color=AZ)
cols = ['Segmento cierre', 'Nombre Área', 'Nombre Supervisor', 'Correo Supervisor', 'Nombre Completo', 'Número de Documento', 'Código de Ficha', 'Cargo', 'Lugar de Trabajo', 'Nomina de Pago', 'Sindicato', 'Tipo contratación', 'Procedimiento SST', 'Fecha Creación', 'Días hábiles desde emisión', 'Acción propuesta']
man = ['Responsable', 'Fecha compromiso', 'Estado gestión', 'Observación']
hdr(d, 3, cols + man)
for j in range(len(cols) + 1, len(cols) + len(man) + 1): d.cell(3, j).fill = PatternFill('solid', fgColor=MED)
for i, (_, x) in enumerate(p.iterrows()):
    rr = 4 + i
    for j, c in enumerate(cols, 1):
        v = x[c]
        if isinstance(v, pd.Timestamp): v = v.to_pydatetime()
        elif v is pd.NA or (not isinstance(v, str) and pd.isna(v)): v = None
        elif isinstance(v, np.integer): v = int(v)
        d.cell(rr, j, v).border = B
    d.cell(rr, cols.index('Fecha Creación') + 1).number_format = 'dd-mm-yyyy'
    for j in range(len(cols) + 1, len(cols) + len(man) + 1): d.cell(rr, j).fill = PatternFill('solid', fgColor=CEL); d.cell(rr, j).border = B
    d.cell(rr, len(cols) + 2).number_format = 'dd-mm-yyyy'
last = 3 + len(p)
dv = DataValidation(type='list', formula1='"Pendiente,Comprometido,Firmado,Escalado a jefatura,Excepción validada"', allow_blank=True)
d.add_data_validation(dv); dv.add(f'{L(len(cols)+3)}4:{L(len(cols)+3)}{last}')
d.auto_filter.ref = f'A3:{L(len(cols)+len(man))}{last}'; d.freeze_panes = 'F4'
for j, w in enumerate([18, 30, 30, 30, 32, 13, 8, 28, 13, 18, 24, 13, 15, 12, 10, 55, 18, 13, 18, 30], 1): d.column_dimensions[L(j)].width = w
d.sheet_view.showGridLines = False
wb.save(OUT); print('ok', GEN, emit, firm, len(p), p['Segmento cierre'].value_counts().to_dict(), p.groupby('Segmento cierre')['Número de Documento'].nunique().to_dict())
