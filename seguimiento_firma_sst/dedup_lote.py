"""Deja una copia por persona (RUT + ficha + procedimiento) en un lote del Reporte de Firma.
Conserva la copia firmada si existe; si no, la más reciente. Escribe el export depurado (mismo formato Buk)
y un Excel con las copias sobrantes para que SST las anule en Buk. Uso:
python3 dedup_lote.py <reporte.xlsx> <export_depurado.xlsx> <duplicados.xlsx> <desde AAAA-MM-DD> <hasta AAAA-MM-DD>"""
import sys, re, pandas as pd, openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter as L
SRC, OUT, DUP, D1, D2 = sys.argv[1:6]
rows = list(openpyxl.load_workbook(SRC, read_only=True).worksheets[0].iter_rows(values_only=True))
meta, hdr, data = rows[:5], list(rows[5]), [r for r in rows[6:] if any(v is not None for v in r)]
df = pd.DataFrame(data, columns=hdr)
fc = pd.to_datetime(df['Fecha Creación'], errors='coerce')
lote = df['Nombre de Archivo'].astype(str).str.contains('SST-OR-MR') & (fc >= pd.Timestamp(D1)) & (fc < pd.Timestamp(D2) + pd.Timedelta(days=1))
df['_tpl'] = df['Nombre de Archivo'].astype(str).str.extract(r'(SST-OR-MR-\d+)')[0]
df['_firm'] = (df['Estado Firma Trabajador(a)'] == 'Firmado').astype(int)
df['_fc'] = fc
L_ = df[lote].sort_values(['_firm', '_fc'], ascending=[False, False])
keep = L_.drop_duplicates(['Número de Documento', 'Código de Ficha', '_tpl'], keep='first').index
extra = L_.index.difference(keep)
out = df.drop(index=extra)
wb = Workbook(write_only=True); ws = wb.create_sheet('Reporte de Firma Documentos OK')
for r in meta: ws.append(list(r))
ws.append(hdr)
for r in out[hdr].itertuples(index=False):
    ws.append([None if (not isinstance(v, str) and pd.isna(v)) else (v.to_pydatetime() if isinstance(v, pd.Timestamp) else v) for v in r])
wb.save(OUT)
x = df.loc[extra].copy()
kept = df.loc[keep].set_index(['Número de Documento', 'Código de Ficha', '_tpl'])
x['Copia que se conserva'] = [kept.loc[(a, b, c), 'Nombre de Archivo'] for a, b, c in zip(x['Número de Documento'], x['Código de Ficha'], x['_tpl'])]
x['Estado copia conservada'] = [kept.loc[(a, b, c), 'Estado Firma Trabajador(a)'] for a, b, c in zip(x['Número de Documento'], x['Código de Ficha'], x['_tpl'])]
x = x.sort_values(['Nombre Supervisor', 'Nombre Completo', '_fc'])
cols = ['Nombre Supervisor', 'Nombre Completo', 'Número de Documento', 'Código de Ficha', 'Cargo', 'Estado', 'Nombre de Archivo', 'Fecha Creación', 'Estado Firma Trabajador(a)', 'Copia que se conserva', 'Estado copia conservada']
AZ = "1F4E79"; th = Side(style='thin', color='BFBFBF'); B = Border(left=th, right=th, top=th, bottom=th)
w2 = Workbook(); s = w2.active; s.title = 'Copias a anular'
s['A1'] = f'Procedimientos SST emitidos más de una vez a la misma persona — lote {pd.Timestamp(D1):%d-%m}–{pd.Timestamp(D2):%d-%m-%Y}'; s['A1'].font = Font(bold=True, size=14, color=AZ)
s['A2'] = f'{len(x)} copias sobrantes de {x["Número de Documento"].nunique()} personas. Se conserva la copia firmada o, si ninguna lo está, la más reciente. Las copias de esta lista no cuentan en el control de firma.'
for j, h in enumerate(cols + ['Anulada en Buk (S/N)'], 1):
    z = s.cell(4, j, h); z.font = Font(bold=True, color='FFFFFF'); z.fill = PatternFill('solid', fgColor=AZ if j <= len(cols) else '2E75B6'); z.border = B; z.alignment = Alignment(wrap_text=True, horizontal='center')
for i, (_, r) in enumerate(x.iterrows()):
    for j, c in enumerate(cols, 1):
        v = r[c]; v = v.to_pydatetime() if isinstance(v, pd.Timestamp) else (None if (not isinstance(v, str) and pd.isna(v)) else v)
        s.cell(5 + i, j, v).border = B
    s.cell(5 + i, 8).number_format = 'dd-mm-yyyy hh:mm'
    s.cell(5 + i, len(cols) + 1).fill = PatternFill('solid', fgColor='DDEBF7'); s.cell(5 + i, len(cols) + 1).border = B
s.auto_filter.ref = f'A4:{L(len(cols)+1)}{4+len(x)}'; s.freeze_panes = 'C5'
for j, w in enumerate([30, 32, 13, 8, 26, 9, 60, 16, 14, 60, 14, 14], 1): s.column_dimensions[L(j)].width = w
s.sheet_view.showGridLines = False
w2.save(DUP)
print('lote', int(lote.sum()), 'conservados', len(keep), 'sobrantes', len(extra), 'personas con copias', x['Número de Documento'].nunique(), 'sobrantes firmados', int((x['Estado Firma Trabajador(a)'] == 'Firmado').sum()))
