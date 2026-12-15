"""Generates sample DOCX/XLSX fixtures with independent libraries (python-docx, openpyxl).
Run: .venv-fixtures/bin/python scripts/make_fixtures.py"""
import io, datetime
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from PIL import Image

out = 'fixtures/'

def png_bytes():
    img = Image.new('RGB', (240, 120), (37, 99, 235))
    for x in range(240):
        for y in range(40, 80):
            img.putpixel((x, y), (255, 255 - x, 80))
    b = io.BytesIO(); img.save(b, 'PNG'); b.seek(0); return b

# ---------- DOCX: a realistic shipping document ----------
d = Document()
sec = d.sections[0]
sec.header.paragraphs[0].text = 'Acme Logistics — Commercial Invoice'
sec.footer.paragraphs[0].text = 'Confidential'
d.add_heading('Commercial Invoice', 0)
p = d.add_paragraph('Invoice number: ')
p.add_run('INV-2026-0042').bold = True
p = d.add_paragraph()
r = p.add_run('Italic, '); r.italic = True
r = p.add_run('underlined, '); r.underline = True
r = p.add_run('red 14pt, '); r.font.color.rgb = RGBColor(0xC0, 0x10, 0x10); r.font.size = Pt(14)
r = p.add_run('and Courier.'); r.font.name = 'Courier New'
c = d.add_paragraph('Centered paragraph.'); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
c = d.add_paragraph('Right aligned paragraph.'); c.alignment = WD_ALIGN_PARAGRAPH.RIGHT
d.add_heading('Shipment details', level=1)
for item in ['Port of loading: Jebel Ali', 'Port of discharge: Rotterdam', 'Incoterm: FOB']:
    d.add_paragraph(item, style='List Bullet')
for item in ['Book the container', 'Load cargo', 'Issue bill of lading']:
    d.add_paragraph(item, style='List Number')
d.add_heading('Line items', level=2)
t = d.add_table(rows=1, cols=4); t.style = 'Table Grid'
for i, h in enumerate(['Description', 'HS code', 'Qty', 'Amount (USD)']):
    t.rows[0].cells[i].text = h
for row in [('Steel pipes', '7304.19', '120', '18,400.00'), ('Valves', '8481.80', '40', '6,220.50'), ('Gaskets', '4016.93', '500', '1,150.00')]:
    cells = t.add_row().cells
    for i, v in enumerate(row): cells[i].text = v
d.add_paragraph()
d.add_picture(png_bytes(), width=Inches(2.5))
d.add_heading('Terms', level=1)
lorem = ('Payment is due within thirty days of the invoice date. Goods remain the property of the seller until paid in full. '
         'Any claims for damage or shortage must be made in writing within seven days of delivery. ') * 3
for i in range(40):
    d.add_paragraph(f'{i+1}. ' + lorem)
d.save(out + 'invoice.docx')

# Small doc for quick tests
d = Document(); d.add_paragraph('Hello world'); d.add_paragraph('Second paragraph').runs[0].bold = True; d.save(out + 'simple.docx')

# ---------- XLSX ----------
wb = Workbook()
ws = wb.active; ws.title = 'Shipments'
hdr = ['Ref', 'Origin', 'Destination', 'Date', 'Weight (kg)', 'Rate', 'Amount', 'Status']
ws.append(hdr)
for c in ws[1]:
    c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E79'); c.alignment = Alignment(horizontal='center')
origins = ['Dubai', 'Shanghai', 'Mumbai', 'Hamburg', 'Singapore']
for i in range(2, 202):
    ws.append([f'SHP-{1000+i}', origins[i % 5], origins[(i+2) % 5], datetime.date(2026, 1 + i % 12, 1 + i % 28), 500 + (i * 37) % 4000, round(1.5 + (i % 7) * 0.25, 2), f'=E{i}*F{i}', 'Delivered' if i % 3 else 'In transit'])
    ws[f'D{i}'].number_format = 'yyyy-mm-dd'; ws[f'G{i}'].number_format = '#,##0.00'; ws[f'F{i}'].number_format = '0.00'
ws['J1'] = 'Total'; ws['J1'].font = Font(bold=True)
ws['K1'] = '=SUM(G2:G201)'; ws['K1'].number_format = '#,##0.00'
ws['J2'] = 'Average weight'; ws['K2'] = '=AVERAGE(E2:E201)'
ws['J3'] = 'Delivered'; ws['K3'] = '=COUNTIF(H2:H201,"Delivered")'
ws['J4'] = 'Max rate'; ws['K4'] = '=MAX(F2:F201)'
ws['J5'] = 'Lookup SHP-1010'; ws['K5'] = '=VLOOKUP("SHP-1010",A2:G201,7,FALSE)'
ws['J6'] = 'If'; ws['K6'] = '=IF(K1>100000,"High","Low")'
ws.merge_cells('J8:K9'); ws['J8'] = 'Merged cell'; ws['J8'].alignment = Alignment(horizontal='center', vertical='center')
thin = Side(style='thin', color='999999')
for r in ws['J1:K6']:
    for c in r: c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
ws.freeze_panes = 'B2'
ws.column_dimensions['A'].width = 12; ws.column_dimensions['J'].width = 18; ws.column_dimensions['K'].width = 16
ws.auto_filter.ref = 'A1:H201'
ch = BarChart(); ch.title = 'Weight'; ch.add_data(Reference(ws, min_col=5, min_row=1, max_row=11), titles_from_data=True); ws.add_chart(ch, 'M2')
s2 = wb.create_sheet('Rates')
s2.append(['Lane', 'Q1', 'Q2', 'Q3', 'Q4', 'Total'])
for i, lane in enumerate(['DXB-RTM', 'SHA-LAX', 'BOM-HAM', 'SIN-NYC'], start=2):
    s2.append([lane, 100 + i, 110 + i, 120 + i, 130 + i, f'=SUM(B{i}:E{i})'])
s2['A7'] = 'Cross-sheet'; s2['B7'] = "=Shipments!K1/1000"
s2['A8'] = 'Text'; s2['B8'] = '=CONCATENATE(A2," / ",A3)'
s2['A9'] = 'Round'; s2['B9'] = '=ROUND(PI()*1000,2)'
wb.save(out + 'shipments.xlsx')

# Large sheet for performance: 100k rows x 10 cols
wb = Workbook(write_only=True); ws = wb.create_sheet('Big')
ws.append([f'Col{c}' for c in range(10)])
for r in range(100000):
    ws.append([r, r * 2, f'text {r}', r % 97, r / 3, f'=A{r+2}+B{r+2}' if r % 10 == 0 else r, 'x', r % 2 == 0, 3.14, 'end'])
wb.save(out + 'big.xlsx')
print('ok')
