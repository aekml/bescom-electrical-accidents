import re
import json
import html as he
from datetime import datetime
from collections import defaultdict, OrderedDict

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────

INPUT_FILE   = 'chat.txt'                    # path to your WhatsApp export .txt file
OUTPUT_FILE  = 'accident_dashboard.html'
EXCEL_FILE   = 'accident_data.xlsx'          # extracted accident data for the dashboard

# ─────────────────────────────────────────────────────────────────────────────
# 1. PARSE WHATSAPP CHAT
# ─────────────────────────────────────────────────────────────────────────────

MSG_PATTERN = re.compile(
    r'\[(\d{2}/\d{2}/\d{2}),\s*(\d{1,2}:\d{2}:\d{2}\s*[AP]M)\]\s*([^:]+):\s*(.*)',
    re.IGNORECASE
)

def parse_chat(filepath):
    """Parse WhatsApp export into list of message dicts."""
    messages = []
    current  = None
    with open(filepath, encoding='utf-8', errors='ignore') as f:
        for line in f:
            line = line.rstrip('\n')
            m = MSG_PATTERN.match(line)
            if m:
                if current:
                    messages.append(current)
                date_str, time_str, sender, text = m.groups()
                try:
                    dt = datetime.strptime(
                        f"{date_str} {time_str.strip()}", "%d/%m/%y %I:%M:%S %p"
                    )
                except ValueError:
                    dt = None
                current = {
                    'date'    : dt,
                    'date_str': date_str,
                    'sender'  : sender.strip(),
                    'text'    : text.strip(),
                }
            else:
                # continuation line — append to current message
                if current:
                    current['text'] += ' ' + line.strip()
    if current:
        messages.append(current)
    return messages

# ─────────────────────────────────────────────────────────────────────────────
# 2. ACCIDENT DETECTION
# ─────────────────────────────────────────────────────────────────────────────

# Keywords that strongly indicate a human/animal was harmed
STRICT_KEYWORDS = [
    r'\baccident\b',
    r'\bfatal accident\b',
    r'\bnon.?fatal\b',
    r'\belectrocuted\b',
    r'\belectric shock\b',
    r'\bdeath occur',
    r'\bfatally\b',
    r'\bcasualty\b',
    r'\bvictim\b',
    r'\bbone fractured\b',
    r'\binjur(?:ed|y|ies)\b',
    r'\bregret(?:ted)? to inform\b',
    r'\badmitted to hospital\b',
    r'\bshifted to hospital\b',
    r'\banimal fatal\b',
    r'\bsheep(?:s)? electro',
    r'\bcow electro',
]

# Equipment/network fault terms that generate false positives
EQUIPMENT_DISQUALIFIERS = [
    r'\bflash.?over\b',
    r'\bstation\b.*\btripp?ed?\b',
    r'\btransformer\b.*\btripp?ed?\b',
    r'\bbreaker\b',
    r'\bfeeder\b.*\btripp?ed?\b',
    r'\bpower supply interrupted\b',
    r'\bload shedding\b',
    r'\b220\s*kv\b',
    r'\b66\s*kv\b',
    r'\bstation interruption\b',
    r'\binterruption details\b',
    r'\bpot head burnt\b',
    r'\bstructure\s*(collapsed|damaged)\b',
    r'\bpoles?\s*(damaged|fallen|broken|replaced)\b',
    r'\bLT pole\b',
    r'\bHT pole\b',
    r'\btree\s*(fallen|branch|uprooted)\b',
    r'\b(Wind|Rain)\s*Damages?\b',
    r'\bDTC structure\b',
    r'\bbank\s*\d+\s*(tripped|flashed)\b',
]

# If equipment terms fire, these strong injury signals can still rescue the message
STRONG_INJURY_KEYWORDS = [
    r'\belectrocuted\b',
    r'\bbone fractured\b',
    r'\badmitted to hospital\b',
    r'\bshifted to hospital\b',
    r'\bfatally\b',
    r'\bdeath occur\b',
    r'\bvictim\b',
]

# Noise messages to skip outright (checked on first 50 chars)
EXCLUDE_PREFIXES = [
    r'^good morning',
    r'^good evening',
    r'^good afternoon',
    r'^power supply is normal',
    r'^ok$',
    r'image omitted',
    r'video omitted',
    r'security code',
    r'this message was deleted',
    r'^abstract of',
]

STRICT_RE       = re.compile('|'.join(STRICT_KEYWORDS),       re.IGNORECASE)
EQUIP_RE        = re.compile('|'.join(EQUIPMENT_DISQUALIFIERS), re.IGNORECASE)
STRONG_INJURY_RE= re.compile('|'.join(STRONG_INJURY_KEYWORDS), re.IGNORECASE)
EXCLUDE_RE      = re.compile('|'.join(EXCLUDE_PREFIXES),       re.IGNORECASE)

def is_accident(text):
    """Return True only if the message is a genuine accident/injury report."""
    # 1. Skip noise messages
    if EXCLUDE_RE.search(text[:50]):
        return False
    # 2. Must contain at least one strong accident keyword
    if not STRICT_RE.search(text):
        return False
    # 3. If it looks like an equipment fault, require a strong human-injury signal
    if EQUIP_RE.search(text) and not STRONG_INJURY_RE.search(text):
        return False
    return True

# ─────────────────────────────────────────────────────────────────────────────
# 3. CLASSIFIERS
# ─────────────────────────────────────────────────────────────────────────────

def classify_severity(text):
    t = text.lower()
    if re.search(r'\bfatal\b', t) and not re.search(r'\bnon.?fatal\b', t):
        return 'Fatal'
    if re.search(r'\bnon.?fatal\b', t):
        return 'Non-Fatal'
    if re.search(r'\bdeath\b|\bdied\b|\bdead\b|\bkilled\b|\belectrocuted\b', t):
        return 'Fatal'
    if re.search(r'\binjur\b|\bfractured\b|\bhospital\b|\bshock\b|\bhurt\b', t):
        return 'Non-Fatal'
    return 'Unknown'

def classify_type(text):
    t = text.lower()
    if re.search(r'\bmechanical\b', t):
        return 'Mechanical'
    if re.search(r'\bfire\b|\bexplosion\b|\bblast\b', t):
        return 'Fire/Explosion'
    if re.search(r'\bfell\b|\bfell down\b|\bfalling from\b|\bclimbed\b.*\bpole\b', t):
        return 'Fall/Physical'
    return 'Electrical'   # default — most BESCOM accidents are electrical

def classify_victim(text):
    t = text.lower()
    animal_re = r'\bsheep\b|\bcow\b|\bbull\b|\bcalf\b|\bdog\b|\bgoat\b|\bhorse\b|\bbuffalo\b|\bbird\b|\banimal\b'
    if re.search(animal_re, t):
        if re.search(r'\bperson\b|\bman\b|\bwoman\b|\bworker\b|\bstaff\b|\bvictim\b', t):
            return 'Human + Animal'
        return 'Animal'
    if re.search(r'\bdepartmental\b', t) and not re.search(r'\bnon.?departmental\b', t):
        return 'Human (Dept)'
    if re.search(r'\bnon.?departmental\b', t):
        return 'Human (Non-Dept)'
    return 'Human'

def classify_dept(text):
    t = text.lower()
    if re.search(r'\bdepartmental\b', t) and not re.search(r'\bnon.?departmental\b', t):
        return 'Departmental'
    if re.search(r'\bnon.?departmental\b', t):
        return 'Non-Departmental'
    return 'Unknown'

def extract_division(sender):
    s = re.sub(r'^(EE|SE|AE|CE|GM|DT)\s+', '', sender.strip(), flags=re.IGNORECASE)
    s = re.sub(r'BESCOM$', '', s, flags=re.IGNORECASE).strip()
    return s.title() or sender.title()

# ─────────────────────────────────────────────────────────────────────────────
# 4. PROCESS MESSAGES
# ─────────────────────────────────────────────────────────────────────────────

print(f"Parsing {INPUT_FILE} ...")
all_msgs = parse_chat(INPUT_FILE)
print(f"  Total messages parsed : {len(all_msgs)}")

records = []
for msg in all_msgs:
    if is_accident(msg['text']):
        records.append({
            'date'    : msg['date_str'],
            'dt'      : msg['date'],
            'sender'  : msg['sender'],
            'division': extract_division(msg['sender']),
            'text'    : msg['text'][:600],
            'severity': classify_severity(msg['text']),
            'type'    : classify_type(msg['text']),
            'victim'  : classify_victim(msg['text']),
            'dept'    : classify_dept(msg['text']),
        })

print(f"  Accident messages found: {len(records)}")

# ─────────────────────────────────────────────────────────────────────────────
# 5. AGGREGATE STATISTICS
# ─────────────────────────────────────────────────────────────────────────────

sev_c  = defaultdict(int)
typ_c  = defaultdict(int)
vic_c  = defaultdict(int)
dept_c = defaultdict(int)
div_c  = defaultdict(int)
mon_c  = defaultdict(int)

for r in records:
    sev_c[r['severity']]  += 1
    typ_c[r['type']]      += 1
    vic_c[r['victim']]    += 1
    dept_c[r['dept']]     += 1
    div_c[r['division']]  += 1
    if r['dt']:
        mon_c[r['dt'].strftime('%b %Y')] += 1
    else:
        mon_c['Unknown'] += 1

def month_sort_key(k):
    try: return datetime.strptime(k, '%b %Y')
    except: return datetime.max

mon_sorted = OrderedDict(sorted(mon_c.items(), key=lambda x: month_sort_key(x[0])))
top_divs   = sorted(div_c.items(), key=lambda x: x[1], reverse=True)[:12]
sev_order  = [('Fatal', sev_c.get('Fatal',0)), ('Non-Fatal', sev_c.get('Non-Fatal',0)), ('Unknown', sev_c.get('Unknown',0))]
typ_order  = sorted(typ_c.items(), key=lambda x: x[1], reverse=True)
vic_order  = sorted(vic_c.items(), key=lambda x: x[1], reverse=True)
dept_order = sorted(dept_c.items(), key=lambda x: x[1], reverse=True)

total    = len(records)
fatal    = sev_c.get('Fatal', 0)
nonfatal = sev_c.get('Non-Fatal', 0)
unknown  = sev_c.get('Unknown', 0)
animal   = sum(v for k, v in vic_c.items() if 'Animal' in k)
human    = total - animal

print(f"\n  Summary:")
print(f"    Fatal     : {fatal}")
print(f"    Non-Fatal : {nonfatal}")
print(f"    Unknown   : {unknown}")
print(f"    Human     : {human}  |  Animal: {animal}")
print(f"    Divisions : {len(div_c)}")

# ─────────────────────────────────────────────────────────────────────────────
# 5B. EXPORT ACCIDENT DATA TO EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def export_excel(records, sev_order, typ_order, vic_order, dept_order,
                  top_divs, mon_sorted, filepath):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    FONT       = 'Arial'
    HEADER_BG  = PatternFill('solid', start_color='2471A3', end_color='2471A3')
    HEADER_FT  = Font(name=FONT, bold=True, color='FFFFFF', size=11)
    TITLE_FT   = Font(name=FONT, bold=True, size=14, color='111111')
    SECTION_FT = Font(name=FONT, bold=True, size=11, color='2471A3')
    LABEL_FT   = Font(name=FONT, size=10)
    VALUE_FT   = Font(name=FONT, bold=True, size=10)
    SEV_FILL   = {
        'Fatal'    : PatternFill('solid', start_color='FDECEA', end_color='FDECEA'),
        'Non-Fatal': PatternFill('solid', start_color='EAF4FB', end_color='EAF4FB'),
        'Unknown'  : PatternFill('solid', start_color='F4F4F4', end_color='F4F4F4'),
    }

    wb = Workbook()

    # ---- Sheet 1: Incidents (raw extracted accident records) ----
    ws = wb.active
    ws.title = 'Incidents'
    headers  = ['Date', 'Month', 'Sender', 'Division', 'Severity',
                'Type', 'Victim Category', 'Department', 'Message']
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col)
        c.font = HEADER_FT
        c.fill = HEADER_BG
        c.alignment = Alignment(horizontal='center', vertical='center')

    rows_sorted = sorted(records, key=lambda x: x['dt'] or datetime.min, reverse=True)
    for i, r in enumerate(rows_sorted, start=2):
        if r['dt']:
            dcell = ws.cell(row=i, column=1, value=r['dt'].date())
            dcell.number_format = 'dd-mmm-yyyy'
        else:
            ws.cell(row=i, column=1, value=r['date'])
        ws.cell(row=i, column=2,
                 value=f'=IF(ISNUMBER(A{i}),TEXT(A{i},"mmm yyyy"),"Unknown")')
        ws.cell(row=i, column=3, value=r['sender'])
        ws.cell(row=i, column=4, value=r['division'])
        sev_cell = ws.cell(row=i, column=5, value=r['severity'])
        if r['severity'] in SEV_FILL:
            sev_cell.fill = SEV_FILL[r['severity']]
        ws.cell(row=i, column=6, value=r['type'])
        ws.cell(row=i, column=7, value=r['victim'])
        ws.cell(row=i, column=8, value=r['dept'])
        ws.cell(row=i, column=9, value=r['text'])

    last_row = len(rows_sorted) + 1
    for row in ws.iter_rows(min_row=2, max_row=last_row, min_col=1, max_col=9):
        for cell in row:
            cell.font = LABEL_FT
            cell.alignment = Alignment(vertical='top',
                                        wrap_text=(cell.column == 9))

    for col, w in zip(range(1, 10), [12, 12, 22, 22, 11, 14, 16, 16, 75]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:I{last_row}'

    # ---- Sheet 2: Summary (formula-driven, mirrors the HTML dashboard) ----
    ws2 = wb.create_sheet('Summary')
    ws2.sheet_view.showGridLines = False
    ws2['A1'] = 'Accident Incident Dashboard — Summary'
    ws2['A1'].font = TITLE_FT
    ws2.merge_cells('A1:D1')

    def section(row, title, col=1):
        ws2.cell(row=row, column=col, value=title).font = SECTION_FT
        return row + 1

    def kv(row, label, formula, col=1):
        ws2.cell(row=row, column=col, value=label).font = LABEL_FT
        c = ws2.cell(row=row, column=col + 1, value=formula)
        c.font = VALUE_FT
        c.alignment = Alignment(horizontal='right')
        return row + 1

    r = 3
    r = section(r, 'KPIs')
    r_total = r
    r = kv(r, 'Total incidents',     f'=COUNTA(Incidents!D2:D{last_row})')
    r = kv(r, 'Fatal',               f'=COUNTIF(Incidents!E2:E{last_row},"Fatal")')
    r = kv(r, 'Non-Fatal',           f'=COUNTIF(Incidents!E2:E{last_row},"Non-Fatal")')
    r = kv(r, 'Unknown severity',    f'=COUNTIF(Incidents!E2:E{last_row},"Unknown")')
    r_animal = r
    r = kv(r, 'Animal casualties',   f'=COUNTIF(Incidents!G2:G{last_row},"*Animal*")')
    r = kv(r, 'Human victims',       f'=B{r_total}-B{r_animal}')
    r = kv(r, 'Divisions reported',
           f'=SUMPRODUCT(1/COUNTIF(Incidents!D2:D{last_row},Incidents!D2:D{last_row}))')

    r += 1
    r = section(r, 'By severity')
    for label, _ in sev_order:
        r = kv(r, label, f'=COUNTIF(Incidents!E2:E{last_row},"{label}")')

    r += 1
    r = section(r, 'By accident type')
    for label, _ in typ_order:
        r = kv(r, label, f'=COUNTIF(Incidents!F2:F{last_row},"{label}")')

    r += 1
    r = section(r, 'Victim category')
    for label, _ in vic_order:
        r = kv(r, label, f'=COUNTIF(Incidents!G2:G{last_row},"{label}")')

    r += 1
    r = section(r, 'Departmental vs non-departmental')
    for label, _ in dept_order:
        r = kv(r, label, f'=COUNTIF(Incidents!H2:H{last_row},"{label}")')

    # Second column block: top divisions + monthly trend
    r2 = 3
    r2 = section(r2, 'Top divisions by incidents', col=4)
    for label, _ in top_divs:
        safe = label.replace('"', '""')
        r2 = kv(r2, label, f'=COUNTIF(Incidents!D2:D{last_row},"{safe}")', col=4)

    r2 += 1
    r2 = section(r2, 'Monthly trend', col=4)
    for label in mon_sorted.keys():
        r2 = kv(r2, label, f'=COUNTIF(Incidents!B2:B{last_row},"{label}")', col=4)

    ws2.column_dimensions['A'].width = 26
    ws2.column_dimensions['B'].width = 12
    ws2.column_dimensions['C'].width = 4
    ws2.column_dimensions['D'].width = 26
    ws2.column_dimensions['E'].width = 12

    wb.save(filepath)

export_excel(records, sev_order, typ_order, vic_order, dept_order,
             top_divs, mon_sorted, EXCEL_FILE)
print(f"  Excel data export → {EXCEL_FILE}")

# ─────────────────────────────────────────────────────────────────────────────
# 6. HTML HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def pct(val, tot):
    return f"{val/tot*100:.1f}%" if tot else "0%"

def bar_rows(items, color_fn):
    if not items:
        return '<p style="color:#aaa;font-size:13px">No data</p>'
    max_val = max(v for _, v in items) or 1
    out = ''
    for label, val in items:
        width = val / max_val * 100
        bar_color, text_color = color_fn(label)
        out += f'''
        <div style="display:flex;align-items:center;gap:10px;margin-bottom:9px">
          <div style="width:130px;font-size:13px;color:#444;text-align:right;flex-shrink:0;
                      overflow:hidden;text-overflow:ellipsis;white-space:nowrap"
               title="{he.escape(label)}">{he.escape(label)}</div>
          <div style="flex:1;height:20px;background:#f0f0f0;border-radius:4px;overflow:hidden">
            <div style="height:100%;width:{width:.1f}%;background:{bar_color};
                        border-radius:4px;min-width:4px"></div>
          </div>
          <div style="width:36px;font-size:13px;font-weight:600;color:{text_color}">{val}</div>
        </div>'''
    return out

# Color maps
def sev_color(label):
    return {
        'Fatal'    : ('#c0392b', '#c0392b'),
        'Non-Fatal': ('#2471a3', '#2471a3'),
        'Unknown'  : ('#b0b8c1', '#7f8c8d'),
    }.get(label, ('#aaa', '#666'))

def typ_color(label):
    return {
        'Electrical'    : ('#2471a3', '#2471a3'),
        'Mechanical'    : ('#1a5276', '#1a5276'),
        'Fire/Explosion': ('#c0392b', '#c0392b'),
        'Fall/Physical' : ('#a04000', '#a04000'),
    }.get(label, ('#888', '#555'))

def vic_color(label):
    return {
        'Human'          : ('#2471a3', '#2471a3'),
        'Human (Non-Dept)': ('#1a5276', '#1a5276'),
        'Human (Dept)'   : ('#5dade2', '#1a6fa0'),
        'Human + Animal' : ('#884ea0', '#884ea0'),
        'Animal'         : ('#c0392b', '#c0392b'),
    }.get(label, ('#888', '#555'))

def dept_color(label):
    return {
        'Departmental'    : ('#1a5276', '#1a5276'),
        'Non-Departmental': ('#2471a3', '#2471a3'),
        'Unknown'         : ('#b0b8c1', '#7f8c8d'),
    }.get(label, ('#aaa', '#666'))

def div_color(label):
    return ('#2471a3', '#2471a3')

def severity_badge(s):
    styles = {
        'Fatal'    : 'background:#fdecea;color:#c0392b;border:1px solid #f5b7b1',
        'Non-Fatal': 'background:#eaf4fb;color:#1a5276;border:1px solid #aed6f1',
        'Unknown'  : 'background:#f4f4f4;color:#666;border:1px solid #ddd',
    }
    st = styles.get(s, styles['Unknown'])
    return (f'<span style="font-size:11px;font-weight:600;padding:2px 9px;'
            f'border-radius:10px;white-space:nowrap;{st}">{he.escape(s)}</span>')

def type_badge(t):
    styles = {
        'Electrical'    : 'background:#eaf4fb;color:#1a5276;border:1px solid #aed6f1',
        'Mechanical'    : 'background:#eaf4fb;color:#1a5276;border:1px solid #aed6f1',
        'Fire/Explosion': 'background:#fdecea;color:#c0392b;border:1px solid #f5b7b1',
        'Fall/Physical' : 'background:#fef9e7;color:#7d4800;border:1px solid #f9e79f',
    }
    st = styles.get(t, 'background:#f4f4f4;color:#555;border:1px solid #ddd')
    return (f'<span style="font-size:11px;padding:2px 9px;border-radius:10px;'
            f'white-space:nowrap;{st}">{he.escape(t)}</span>')

# ─────────────────────────────────────────────────────────────────────────────
# 7. BUILD CHART / BAR DATA
# ─────────────────────────────────────────────────────────────────────────────

sev_bars  = bar_rows(sev_order,  sev_color)
typ_bars  = bar_rows(typ_order,  typ_color)
vic_bars  = bar_rows(vic_order,  vic_color)
dept_bars = bar_rows(dept_order, dept_color)
div_bars  = bar_rows(top_divs,   div_color)

mon_labels = json.dumps(list(mon_sorted.keys()))
mon_vals   = json.dumps(list(mon_sorted.values()))

# Table rows (latest 50 incidents)
table_rows = ''
for r in sorted(records, key=lambda x: x['dt'] or datetime.min, reverse=True)[:50]:
    snippet = he.escape(r['text'][:130]) + ('…' if len(r['text']) >= 130 else '')
    table_rows += f'''
        <tr>
          <td style="white-space:nowrap;color:#555;font-size:12px">{he.escape(r["date"])}</td>
          <td style="color:#333;font-size:12px">{he.escape(r["division"])}</td>
          <td>{severity_badge(r["severity"])}</td>
          <td>{type_badge(r["type"])}</td>
          <td style="font-size:12px;color:#555;white-space:nowrap">{he.escape(r["victim"])}</td>
          <td style="font-size:12px;color:#444;max-width:300px">{snippet}</td>
        </tr>'''

# ─────────────────────────────────────────────────────────────────────────────
# 8. RENDER HTML DASHBOARD
# ─────────────────────────────────────────────────────────────────────────────

html_out = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Accident Incident Dashboard</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.0/chart.umd.min.js"></script>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{background:#f4f6f8;color:#1a1a1a;font-family:'Segoe UI',Arial,sans-serif;font-size:14px;line-height:1.5}}
.topbar{{background:#fff;border-bottom:1px solid #dde1e7;padding:14px 28px;display:flex;align-items:center;gap:12px}}
.topbar-icon{{width:36px;height:36px;background:#2471a3;color:#fff;border-radius:7px;display:flex;align-items:center;justify-content:center;font-size:17px;flex-shrink:0}}
.topbar-title{{font-size:16px;font-weight:700;color:#111}}
.topbar-sub{{font-size:12px;color:#999;margin-top:2px}}
.wrap{{padding:20px 24px;max-width:1280px;margin:0 auto}}
.cards{{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:12px;margin-bottom:20px}}
.card{{background:#fff;border:1px solid #dde1e7;border-radius:10px;padding:14px 16px}}
.card-num{{font-size:30px;font-weight:700;line-height:1;color:#111}}
.card-num.red{{color:#c0392b}}
.card-num.blue{{color:#2471a3}}
.card-num.orange{{color:#d35400}}
.card-num.purple{{color:#6c3483}}
.card-lbl{{font-size:12px;color:#777;margin-top:5px}}
.card-sub{{font-size:11px;color:#aaa;margin-top:2px}}
.grid2{{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px}}
.grid3{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:16px;margin-bottom:16px}}
@media(max-width:860px){{.grid2,.grid3{{grid-template-columns:1fr}}}}
.panel{{background:#fff;border:1px solid #dde1e7;border-radius:10px;padding:16px 18px}}
.panel-title{{font-size:12px;font-weight:700;color:#555;text-transform:uppercase;letter-spacing:.7px;margin-bottom:12px;padding-bottom:10px;border-bottom:1px solid #f0f0f0}}
.chart-wrap{{height:210px;position:relative}}
.table-wrap{{overflow-x:auto}}
table{{width:100%;border-collapse:collapse}}
th{{background:#f7f8fa;color:#666;padding:9px 11px;text-align:left;font-weight:600;font-size:11px;text-transform:uppercase;letter-spacing:.6px;border-bottom:2px solid #e4e8ed;white-space:nowrap}}
td{{padding:8px 11px;border-bottom:1px solid #f0f2f5;vertical-align:top}}
tr:last-child td{{border-bottom:none}}
tr:hover td{{background:#fafbfc}}
.note{{font-size:11px;color:#bbb;margin-top:10px;font-style:italic;padding-top:8px;border-top:1px solid #f0f0f0}}
.divider{{height:1px;background:#f0f0f0;margin:16px 0}}
</style>
</head>
<body>

<div class="topbar">
  <div class="topbar-icon">⚡</div>
  <div>
    <div class="topbar-title">Accident Incident Dashboard</div>
    <div class="topbar-sub">
      BESCOM WhatsApp group &nbsp;·&nbsp;
      Electrical &amp; Mechanical accidents only &nbsp;·&nbsp;
      Equipment faults / network outages excluded
    </div>
  </div>
</div>

<div class="wrap">

  <!-- KPI CARDS -->
  <div class="cards" style="margin-top:6px">
    <div class="card">
      <div class="card-num">{total}</div>
      <div class="card-lbl">Total incidents</div>
    </div>
    <div class="card">
      <div class="card-num red">{fatal}</div>
      <div class="card-lbl">Fatal</div>
      <div class="card-sub">{pct(fatal, total)} of total</div>
    </div>
    <div class="card">
      <div class="card-num blue">{nonfatal}</div>
      <div class="card-lbl">Non-fatal</div>
      <div class="card-sub">{pct(nonfatal, total)} of total</div>
    </div>
    <div class="card">
      <div class="card-num">{human}</div>
      <div class="card-lbl">Human victims</div>
    </div>
    <div class="card">
      <div class="card-num orange">{animal}</div>
      <div class="card-lbl">Animal casualties</div>
    </div>
    <div class="card">
      <div class="card-num purple">{len(div_c)}</div>
      <div class="card-lbl">Divisions reported</div>
    </div>
  </div>

  <!-- ROW 1: Severity | Type | Victim -->
  <div class="grid3">
    <div class="panel">
      <div class="panel-title">By severity</div>
      {sev_bars}
    </div>
    <div class="panel">
      <div class="panel-title">By accident type</div>
      {typ_bars}
    </div>
    <div class="panel">
      <div class="panel-title">Victim category</div>
      {vic_bars}
    </div>
  </div>

  <!-- ROW 2: Monthly trend | Top divisions -->
  <div class="grid2">
    <div class="panel">
      <div class="panel-title">Monthly trend</div>
      <div class="chart-wrap"><canvas id="monthChart"></canvas></div>
    </div>
    <div class="panel">
      <div class="panel-title">Top 12 divisions by incidents</div>
      {div_bars}
    </div>
  </div>

  <!-- ROW 3: Dept breakdown + Summary | Severity donut -->
  <div class="grid2">
    <div class="panel">
      <div class="panel-title">Departmental vs non-departmental</div>
      {dept_bars}
      <div class="divider"></div>
      <div class="panel-title">Quick summary</div>
      <table style="font-size:13px;width:100%">
        <tr><td style="color:#777;padding:4px 0">Most reported division</td>
            <td style="font-weight:600;text-align:right">{top_divs[0][0] if top_divs else "N/A"}</td></tr>
        <tr><td style="color:#777;padding:4px 0">Electrical accidents</td>
            <td style="font-weight:600;text-align:right">{typ_c.get("Electrical", 0)}</td></tr>
        <tr><td style="color:#777;padding:4px 0">Mechanical accidents</td>
            <td style="font-weight:600;text-align:right">{typ_c.get("Mechanical", 0)}</td></tr>
        <tr><td style="color:#777;padding:4px 0">Fire / explosion</td>
            <td style="font-weight:600;text-align:right">{typ_c.get("Fire/Explosion", 0)}</td></tr>
        <tr><td style="color:#777;padding:4px 0">Fall / physical</td>
            <td style="font-weight:600;text-align:right">{typ_c.get("Fall/Physical", 0)}</td></tr>
        <tr><td style="color:#777;padding:4px 0">Fatal rate (known severity)</td>
            <td style="font-weight:600;color:#c0392b;text-align:right">{pct(fatal, fatal + nonfatal)}</td></tr>
      </table>
    </div>
    <div class="panel">
      <div class="panel-title">Severity split</div>
      <div class="chart-wrap"><canvas id="donutChart"></canvas></div>
    </div>
  </div>

  <!-- INCIDENT TABLE -->
  <div class="panel">
    <div class="panel-title">Recent incident messages — latest 50</div>
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th>Date</th>
            <th>Division</th>
            <th>Severity</th>
            <th>Type</th>
            <th>Victim</th>
            <th>Message snippet</th>
          </tr>
        </thead>
        <tbody>{table_rows}</tbody>
      </table>
    </div>
    <p class="note">
      Auto-classified by keyword matching &nbsp;·&nbsp;
      Equipment faults, flashovers and network outages excluded &nbsp;·&nbsp;
      Manual review recommended for edge cases
    </p>
  </div>

</div><!-- /wrap -->

<script>
(function() {{
  const fontColor = '#666';
  const gridColor = '#eee';
  Chart.defaults.font.family = "'Segoe UI', Arial, sans-serif";
  Chart.defaults.font.size   = 11;
  const tooltipStyle = {{
    backgroundColor: '#fff',
    titleColor: '#333',
    bodyColor: '#555',
    borderColor: '#ddd',
    borderWidth: 1,
  }};

  // Monthly bar chart
  new Chart(document.getElementById('monthChart'), {{
    type: 'bar',
    data: {{
      labels: {mon_labels},
      datasets: [{{
        label: 'Incidents',
        data: {mon_vals},
        backgroundColor: '#aed6f1',
        borderColor: '#2471a3',
        borderWidth: 1,
        borderRadius: 3,
      }}]
    }},
    options: {{
      responsive: true,
      maintainAspectRatio: false,
      plugins: {{
        legend: {{ display: false }},
        tooltip: tooltipStyle,
      }},
      scales: {{
        x: {{
          ticks: {{ color: fontColor, font: {{ size: 10 }}, maxRotation: 45, autoSkip: true, maxTicksLimit: 18 }},
          grid: {{ display: false }},
        }},
        y: {{
          ticks: {{ color: fontColor }},
          grid: {{ color: gridColor }},
          beginAtZero: true,
        }},
      }},
    }},
  }});

  // Severity donut
  new Chart(document.getElementById('donutChart'), {{
    type: 'doughnut',
    data: {{
      labels: ['Fatal', 'Non-Fatal', 'Unknown'],
      datasets: [{{
        data: [{fatal}, {nonfatal}, {unknown}],
        backgroundColor: ['#e74c3c', '#2471a3', '#c8d0d8'],
        borderColor: ['#fff', '#fff', '#fff'],
        borderWidth: 3,
        hoverOffset: 5,
      }}]
    }},
    options: {{
      responsive: true,
      maintainAspectRatio: false,
      cutout: '62%',
      plugins: {{
        legend: {{
          position: 'bottom',
          labels: {{ color: fontColor, padding: 16 }},
        }},
        tooltip: tooltipStyle,
      }},
    }},
  }});
}})();
</script>
</body>
</html>"""

# ─────────────────────────────────────────────────────────────────────────────
# 9. WRITE OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

with open(OUTPUT_FILE, 'w', encoding='utf-8') as f:
    f.write(html_out)

print(f"\nDashboard saved → {OUTPUT_FILE}")
print("Open the file in any browser to view.\n")
