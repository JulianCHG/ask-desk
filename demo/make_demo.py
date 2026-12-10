# Builds the made-up demo folder (demo\files) for "Northwind Assembly", a fictional factory.
# Every name, ID and number here is invented. Needs: openpyxl, python-pptx, python-docx.
# Usage: python demo\make_demo.py
import random
from pathlib import Path
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches, Pt
from docx import Document

random.seed(7)
OUT = Path(__file__).resolve().parent / 'files'
FIRST = ['Alex', 'Bella', 'Chen', 'Dina', 'Eli', 'Farah', 'Gus', 'Hana', 'Ivan', 'Jia', 'Kofi', 'Lena', 'Mo', 'Nina', 'Omar', 'Priya', 'Quinn', 'Rui', 'Sara', 'Tom']
LAST = ['Tan', 'Lim', 'Ng', 'Rahman', 'Kumar', 'Lee', 'Wong', 'Ong', 'Ho', 'Goh']
DEPTS = ['Production', 'Quality', 'Warehouse']

def people(n):
    out = []
    for i in range(n):
        dept = random.choices(DEPTS, [7, 2, 1])[0]
        out.append({'id': f'NW{1000 + i}', 'name': f'{random.choice(FIRST)} {random.choice(LAST)}', 'dept': dept,
                    'type': 'IDL' if random.random() < 0.15 else 'DL'})
    return out

STAFF = people(240)
WEEKS = [  # week, period, approved, last week HC, onboarded, attrition, pending
    (48, '22 Nov - 28 Nov 2026', 220, 198, 6, 3, 9),
    (49, '29 Nov - 5 Dec 2026', 220, 201, 5, 2, 7),
]

def dashboard():
    wb = Workbook(); ws = wb.active; ws.title = 'Weekly report'
    w, period, appr, last, onb, att, pend = WEKS_LAST()
    hc = last + onb - att
    ws.append(['Headcount dashboard - Northwind Assembly (demo data)'])
    ws.append([])
    ws.append(['DL', 'Approved HC', 'Current HC', 'Vacancy', 'Pending onboard', 'Onboarded last week', 'Left last week'])
    ws.append(['', appr, hc + 2, appr - hc - 2, pend - 2, onb, att])
    ws.append([])
    ws.append(['Note: Current HC is live (includes 2 people who started on Monday); the weekly deck is as at Saturday.'])
    ws2 = wb.create_sheet('Roster')
    ws2.append(['Employee ID', 'Name', 'Department', 'DL/IDL', 'Status'])
    for p in STAFF: ws2.append([p['id'], p['name'], p['dept'], p['type'], 'Active'])
    path = OUT / 'Dashboard' / 'Headcount dashboard v2.3.xlsx'; path.parent.mkdir(parents=True, exist_ok=True); wb.save(path)

def WEKS_LAST(): return WEEKS[-1]

def table_slide(prs, title, header, rows):
    s = prs.slides.add_slide(prs.slide_layouts[5]); s.shapes.title.text = title
    t = s.shapes.add_table(len(rows) + 1, len(header), Inches(0.4), Inches(1.5), Inches(9.2), Inches(0.4 * (len(rows) + 1))).table
    for j, h in enumerate(header): t.cell(0, j).text = str(h)
    for i, r in enumerate(rows, 1):
        for j, v in enumerate(r): t.cell(i, j).text = str(v)
    for row in t.rows:
        for c in row.cells:
            for para in c.text_frame.paragraphs:
                for run in para.runs: run.font.size = Pt(12)
    return s

def weekly_decks():
    for w, period, appr, last, onb, att, pend in WEEKS:
        prs = Presentation(); hc = last + onb - att
        table_slide(prs, f'Workforce overview ({period})',
                    ['', 'Approved (A)', 'Last week (B)', 'Onboarded (C)', 'Attrition (D)', 'This week (F=B+C-D)', 'Pending onboard (G)', 'To hire (A-F-G)'],
                    [['DL', appr, last, onb, att, hc, pend, appr - hc - pend]])
        rates = {d: round(random.uniform(3, 9), 1) for d in DEPTS}
        sched = {'Production': 150, 'Quality': 30, 'Warehouse': 20}
        absent = {d: round(sched[d] * 6 * rates[d] / 100) for d in DEPTS}
        tot_s, tot_a = sum(sched[d] * 6 for d in DEPTS), sum(absent.values())
        table_slide(prs, f'Unplanned absence by department - DL ({period})', ['Department', 'Absent / scheduled shifts', 'Rate'],
                    [[d, f'{absent[d]} / {sched[d] * 6}', f'{absent[d] / (sched[d] * 6) * 100:.1f}%'] for d in DEPTS] +
                    [['All DL', f'{tot_a} / {tot_s}', f'{tot_a / tot_s * 100:.1f}%']])
        s = prs.slides.add_slide(prs.slide_layouts[1]); s.shapes.title.text = 'Notes'
        s.placeholders[1].text = 'Unplanned = absent without leave + no-pay leave. Target: under 5% for every department.'
        path = OUT / 'Weekly report' / f'W{w}' / f'Weekly_HR_report_WK{w}.pptx'; path.parent.mkdir(parents=True, exist_ok=True); prs.save(path)

def ot_report():
    wb = Workbook(); ws = wb.active; ws.title = 'Summary'
    ws.append(['Month', 'Group', 'Weekday + Saturday OT hours', 'Sunday + public holiday OT hours', 'Total OT hours'])
    for grp, a, b in [('Direct labour', 1830.5, 212.0), ('Indirect labour', 410.25, 18.5)]:
        ws.append(['2026-11', grp, a, b, round(a + b, 2)])
    ws2 = wb.create_sheet('By person'); ws2.append(['Employee ID', 'Name', 'DL/IDL', 'Department', 'OT hours'])
    for p in STAFF[:120]: ws2.append([p['id'], p['name'], p['type'], p['dept'], round(random.uniform(0, 30), 1)])
    path = OUT / 'OT' / 'OT report Nov 2026.xlsx'; path.parent.mkdir(parents=True, exist_ok=True); wb.save(path)

def policy():
    d = Document(); d.add_heading('Leave policy (demo)', 1)
    d.add_paragraph('1. Annual leave: 14 working days per calendar year, plus 1 day for every completed year of service, up to 18 days.')
    d.add_paragraph('2. Medical leave: 14 working days of outpatient sick leave per year; up to 60 days including the 14 if hospitalised. A medical certificate is required.')
    d.add_paragraph('3. No-pay leave needs the department head\'s approval and counts as unplanned absence in the weekly report.')
    path = OUT / 'Policies' / 'Leave policy.docx'; path.parent.mkdir(parents=True, exist_ok=True); d.save(path)
    (OUT / 'Policies' / 'How we calculate rates.md').write_text(
        '# How we calculate rates (demo)\n\n- **Unplanned absence rate** = shifts absent without leave or on no-pay leave / scheduled shifts, DL only, for the week.\n'
        '- **Attrition rate** = leavers in the month / headcount at month end.\n- **Current headcount** = last week headcount + onboarded - attrition.\n', encoding='utf-8')

if __name__ == '__main__':
    dashboard(); weekly_decks(); ot_report(); policy()
    print('demo files:', sorted(str(p.relative_to(OUT)) for p in OUT.rglob('*') if p.is_file()))
