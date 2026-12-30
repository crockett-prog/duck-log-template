#!/usr/bin/env python3
"""Duck Log builder.  Needs: pip install openpyxl pillow

  python3 build.py CONFIG_DIR            builds CONFIG_DIR/out from CONFIG_DIR/config.json
                                         and, if it is there, CONFIG_DIR/history.csv

Output:
  out/site/            the phone page and icons. This is all that goes in the public repository.
  out/form script.txt  pasted once into the Sheet's Apps Script editor
  out/duck-log.xlsx    upload to Google Drive as a Google Sheet
history.csv and everything outside out/site/ stay private.
"""
import csv, datetime as dt, json, re, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
DAY_TYPES = ['Regular hunt', 'Youth hunt', 'Not hunted']
WINDS = ['N', 'NE', 'E', 'SE', 'S', 'SW', 'W', 'NW']


def stop(msg):
    sys.exit('STOPPED: ' + msg)


# ---------------------------------------------------------------- settings
def load_config(folder):
    cfg = json.loads((HERE / 'config.json').read_text())
    mine = json.loads((folder / 'config.json').read_text())
    unknown = set(mine) - set(cfg) - {'choices', 'weatherModel'}
    if unknown: stop(f'unknown settings: {sorted(unknown)}')
    for k, v in mine.items():
        cfg[k] = {**cfg[k], **v} if k in ('features', 'colors', 'form') else v
    f = cfg['features']
    if set(f) != {'flocks', 'ice', 'pond', 'well', 'dam', 'youth'}: stop(f'unknown feature in {sorted(f)}')
    if not re.fullmatch(r'[a-z0-9-]+', cfg['slug']): stop('slug must be lowercase letters, numbers and dashes')
    if cfg['location'] and len(cfg['location']) != 2: stop('location must be [latitude, longitude]')
    cfg.setdefault('weatherModel', 'ecmwf_ifs')
    cfg['north'] = cfg['north'] or []
    if not cfg['location']: cfg['north'], cfg['river'] = [], None
    cfg['choices'] = {
        'reason': ['Low water', 'Ice', 'Few birds', 'Resting the spot', 'Weather', 'No crew'],
        'ice': ['Open', 'Partly iced'] + (['Open at well only'] if f['well'] else []) + ['Frozen over'],
        'sky': ['Clear', 'Partly cloudy', 'Cloudy', 'Fog', 'Rain', 'Snow'],
        'flow': ['Ditch to pond', 'Pond to ditch', 'No flow'], **cfg.get('choices', {})}
    for x in cfg['extras']:
        if x.get('type') not in ('text', 'number', 'pick'): stop(f'extra field {x} needs type text, number or pick')
        if x['type'] == 'pick' and not x.get('choices'): stop(f'extra field {x["title"]} needs choices')
    return cfg


def columns(cfg):
    """[(group, title, type)] in Hunt Log order."""
    f = cfg['features']; out = []
    def add(group, *items): out.extend((group, t, k) for t, k in items)
    add('Every hunt', ('Date', 'date'), ('Day type', 'dayType'), ('Ducks recovered', 'whole'), ('Hunters', 'whole'),
        ('Who hunted', 'text'), ('Start time', 'time'), ('Stop time', 'time'))
    if f['flocks']: add('Every hunt', ('Groups seen', 'whole'), ('Groups committed', 'whole'))
    add('Every hunt', ('Cripples lost', 'whole'), ('Reason not hunted', 'pick'), ('Notes', 'paragraph'))
    add('Ducks by species', *[(s, 'whole') for s in cfg['species']])
    if f['pond']: add('Water', ('Pond level (ft)', 'number'))
    if f['dam']: add('Water', ('Dam, pond side (ft)', 'number'), ('Dam, ditch side (ft)', 'number'), ('Water direction', 'pick'))
    if f['well']: add('Water', ('Well hours', 'number'))
    if f['ice']: add('Water', ('Ice cover', 'pick'))
    add('Weather', ('Sky', 'pick'), ('Wind shifts', 'text'))
    if cfg['location']:
        add('Weather', ('7 am temp (°F)', 'any'), ('7 am wind', 'text'), ('Wind speed (mph)', 'any'), ('Rain, prior 7 days (in)', 'any'))
        if cfg['river']: add('Weather', ('River stage (ft)', 'any'), ('3-day stage change (ft)', 'any'))
        add('Weather', *[(g['label'] + ' 3-day high (°F)', 'any') for g in cfg['north']])
    add('Extra', *[(x['title'], x['type']) for x in cfg['extras']])
    titles = [t for _, t, _ in out]
    dupes = {t for t in titles if titles.count(t) > 1}
    if dupes: stop(f'two columns share a name: {sorted(dupes)}')
    return out


def pages(cfg, cols):
    kinds = {t: k for _, t, k in cols}
    picks = {'Reason not hunted': 'reason', 'Water direction': 'flow', 'Ice cover': 'ice', 'Sky': 'sky'}
    extra = {x['title']: x for x in cfg['extras']}
    def q(title, required=False):
        item = {'title': title, 'type': kinds[title]}
        if required: item['required'] = True
        if kinds[title] == 'dayType': item['choices'] = [d for d in DAY_TYPES if d != 'Youth hunt' or cfg['features']['youth']]
        if kinds[title] == 'pick': item['choices'] = extra[title]['choices'] if title in extra else cfg['choices'][picks[title]]
        return item
    first = ['Ducks recovered', 'Hunters', 'Start time', 'Stop time']
    skip = {'Date', 'Day type', 'Reason not hunted', 'Notes', *first, *cfg['species']}
    return [
        {'title': '', 'items': [q('Date', True), q('Day type', True)]},
        {'title': 'The hunt', 'items': [q(t, True) for t in first]},
        {'title': 'Ducks by species', 'items': [q(t) for t in cfg['species']]},
        {'title': 'Details', 'items': [q(t) for _, t, _ in cols if t not in skip] + [q('Notes')]},
        {'title': 'Day not hunted', 'items': [q('Reason not hunted', True)] +
            [q(t) for t in ('Pond level (ft)', 'Well hours') if t in kinds] + [q('Notes')]}]


# ---------------------------------------------------------------- page and icons
def drawn_duck(size=1024):
    """A plain placeholder mark, used until the group sends a logo."""
    im = Image.new('RGB', (size, size), '#1c2418'); d = ImageDraw.Draw(im); u = size / 100
    def e(x0, y0, x1, y1, c): d.ellipse([x0*u, y0*u, x1*u, y1*u], fill=c)
    d.polygon([(p[0]*u, p[1]*u) for p in [(15, 44), (34, 56), (22, 68)]], fill='#d9a441')
    e(18, 46, 74, 78, '#d9a441'); e(54, 22, 80, 48, '#4f6b3a')
    d.polygon([(p[0]*u, p[1]*u) for p in [(56, 38), (72, 46), (70, 64), (50, 58)]], fill='#4f6b3a')
    d.polygon([(p[0]*u, p[1]*u) for p in [(78, 32), (93, 38), (78, 42)]], fill='#eef1e6')
    e(68, 29, 72, 33, '#eef1e6')
    d.rounded_rectangle([12*u, 80*u, 88*u, 83*u], radius=1.5*u, fill='#a7b09a')
    return im


def icons(cfg, folder, site):
    if cfg['logo']:
        im = Image.open(folder / cfg['logo']).convert('RGBA')
        corner = im.getpixel((0, 0))
        bg = cfg['logoBackground'] or ('#%02x%02x%02x' % corner[:3] if corner[3] == 255 else cfg['colors']['bg'])
        side = max(im.size); sq = Image.new('RGBA', (side, side), bg)
        sq.alpha_composite(im, ((side - im.width) // 2, (side - im.height) // 2)); sq = sq.convert('RGB')
    else:
        sq = drawn_duck(); bg = '#1c2418'
    for name, px in (('icon-512', 512), ('icon-192', 192), ('apple-touch-icon', 180), ('favicon', 64)):
        sq.resize((px, px), Image.LANCZOS).save(site / f'{name}.png', optimize=True)
    m = Image.new('RGB', (512, 512), bg); m.paste(sq.resize((400, 400), Image.LANCZOS), (56, 56))
    m.save(site / 'icon-maskable-512.png', optimize=True)


def site(cfg, folder, out):
    out.mkdir(parents=True, exist_ok=True)
    esc = cfg['name'].replace('&', '&amp;').replace('<', '&lt;').replace('"', '&quot;')
    keep = ('name', 'slug', 'timezone', 'location', 'weatherModel', 'sheetUrl', 'form', 'features', 'river', 'north', 'species', 'extras', 'choices')
    blob = json.dumps({k: cfg[k] for k in keep}, ensure_ascii=False).replace('<', '\\u003c')
    html = (HERE / 'app.html').read_text()
    for a, b in (('__NAME__', esc), ('__BG__', cfg['colors']['bg']),
                 ('__COLORS__', ' '.join(f'--{k}:{v};' for k, v in cfg['colors'].items())), ('__CONFIG__', blob)):
        html = html.replace(a, b)
    (out / 'index.html').write_text(html)
    icon = lambda n, s, p: {'src': n, 'sizes': f'{s}x{s}', 'type': 'image/png', 'purpose': p}
    (out / 'manifest.webmanifest').write_text(json.dumps({
        'name': cfg['name'], 'short_name': cfg['name'], 'start_url': './', 'scope': './', 'display': 'standalone',
        'background_color': cfg['colors']['bg'], 'theme_color': cfg['colors']['bg'],
        'icons': [icon('icon-192.png', 192, 'any'), icon('icon-512.png', 512, 'any'), icon('icon-maskable-512.png', 512, 'maskable')]},
        indent=2, ensure_ascii=False))
    icons(cfg, folder, out)


# ---------------------------------------------------------------- history
def season(d):
    y = d.year if d.month >= 8 else d.year - 1
    return f'{y}–{(y + 1) % 100:02d}'


def read_history(path, cols, cfg):
    """history.csv uses the Hunt Log column names. Dates are YYYY-MM-DD, times are 24-hour HH:MM. Unknown is blank, never 0."""
    if not path.exists(): return []
    kinds = {t: k for _, t, k in cols}; rows, errors, seen = [], [], {}
    with open(path, newline='', encoding='utf-8-sig') as fh:
        rd = csv.DictReader(fh)
        bad = [h for h in rd.fieldnames if h not in kinds]
        if bad: stop(f'history.csv has columns the log does not: {bad}')
        for n, raw in enumerate(rd, 2):
            row = {}
            for t, v in raw.items():
                v = (v or '').strip()
                if not v: continue
                try:
                    k = kinds[t]
                    if k == 'date': row[t] = dt.date.fromisoformat(v)
                    elif k == 'time': row[t] = dt.datetime.strptime(v, '%H:%M').time()
                    elif k == 'whole':
                        if not v.isdigit(): raise ValueError
                        row[t] = int(v)
                    elif k in ('number', 'any'): row[t] = float(v)
                    else: row[t] = v
                except ValueError: errors.append(f'line {n}: {t} "{v}" is not valid')
            if 'Date' not in row: errors.append(f'line {n}: no date'); continue
            if row.get('Day type') not in DAY_TYPES: errors.append(f'line {n}: Day type must be one of {DAY_TYPES}')
            if row.get('Day type') == 'Youth hunt' and not cfg['features']['youth']: errors.append(f'line {n}: a youth hunt needs the youth feature turned on')
            if row['Date'] in seen: errors.append(f'line {n}: {row["Date"]} is already on line {seen[row["Date"]]}. Combine them into one row per day.')
            seen[row['Date']] = n
            if row['Date'] > dt.date.today(): errors.append(f'line {n}: {row["Date"]} is in the future')
            if row.get('Day type') != 'Not hunted' and 'Ducks recovered' not in row: errors.append(f'line {n}: no duck total')
            birds = sum(row.get(s, 0) for s in cfg['species'])
            if birds > row.get('Ducks recovered', 0): errors.append(f'line {n}: species add up to {birds}, more than the total')
            rows.append(row)
    if errors: stop('history.csv needs fixing:\n  ' + '\n  '.join(errors))
    return sorted(rows, key=lambda r: r['Date'])


# ---------------------------------------------------------------- the Sheet
HEAD, SUB = PatternFill('solid', fgColor='1C2418'), PatternFill('solid', fgColor='E9EFE0')
def head(ws, r, c, v):
    x = ws.cell(r, c, v); x.fill = HEAD; x.font = Font(bold=True, color='FFFFFF'); x.alignment = Alignment(wrap_text=True, vertical='center')
def title(ws, r, v, size=13): ws.cell(r, 1, v).font = Font(bold=True, size=size)


def sheet(cfg, cols, rows, out):
    wb = Workbook(); su = wb.active; su.title = 'Summary'; lg = wb.create_sheet('Hunt Log'); pace = wb.create_sheet('Season Pace'); gd = wb.create_sheet('Guide')
    titles = [t for _, t, _ in cols]; col = {t: L(i) for i, t in enumerate(titles, 1)}
    n = len(titles); calc = ['Season', 'Hours', 'Hunter-hours', 'Ducks per hunter-hour', 'Commit rate', 'Ducks missing a species']
    if not cfg['features']['flocks']: calc.remove('Commit rate')
    for i, t in enumerate(calc, n + 1): col[t] = L(i)
    formulas = []                    # Google-only, so the form script puts them in: [tab, cell, formula]
    R = lambda t: f"'Hunt Log'!${col[t]}:${col[t]}"

    # Hunt Log
    last = None
    for i, (g, t, k) in enumerate(cols, 1):
        if g != last: lg.cell(1, i, g).font = Font(bold=True); last = g
        lg.cell(1, i).fill = SUB; head(lg, 2, i, t)
        lg.column_dimensions[L(i)].width = {'date': 13, 'dayType': 13, 'text': 16, 'paragraph': 34, 'pick': 15}.get(k, 11)
        fmt = {'date': 'mmm d, yyyy', 'time': 'h:mm AM/PM', 'whole': '0', 'number': '0.0#', 'any': '0.0#'}.get(k)
        if fmt:
            for r in range(3, 1001): lg.cell(r, i).number_format = fmt
    lg.cell(1, n + 1, 'Calculated, do not type here').font = Font(bold=True)
    for i, t in enumerate(calc, n + 1): lg.cell(1, i).fill = SUB; head(lg, 2, i, t); lg.column_dimensions[L(i)].width = 13
    for r, row in enumerate(rows, 3):
        for i, t in enumerate(titles, 1):
            if t in row: lg.cell(r, i, row[t])
    lg.freeze_panes = 'B3'; lg.row_dimensions[2].height = 45
    dv = DataValidation(type='list', formula1='"' + ','.join(DAY_TYPES) + '"', allow_blank=True); lg.add_data_validation(dv); dv.add('B3:B1000')
    c = lambda t: f'{col[t]}3:{col[t]}'
    sp = [c(s) for s in cfg['species']]
    body = {
        'Season': f'IF({c("Date")}="",,IF(MONTH({c("Date")})>=8,YEAR({c("Date")})&"–"&RIGHT(YEAR({c("Date")})+1,2),(YEAR({c("Date")})-1)&"–"&RIGHT(YEAR({c("Date")}),2)))',
        'Hours': f'IF(({c("Start time")}="")+({c("Stop time")}=""),,({c("Stop time")}-{c("Start time")})*24)',
        'Hunter-hours': f'IF(({c("Hours")}="")+({c("Hunters")}=""),,{c("Hours")}*{c("Hunters")})',
        'Ducks per hunter-hour': f'IF(({c("Hunter-hours")}="")+({c("Ducks recovered")}=""),,IF({c("Hunter-hours")}=0,,{c("Ducks recovered")}/{c("Hunter-hours")}))',
        'Ducks missing a species': f'IF(LEN({"&".join(sp)})=0,,{c("Ducks recovered")}-({"+".join(sp)}))'}
    if 'Commit rate' in calc:
        body['Commit rate'] = f'IF(({c("Groups seen")}="")+({c("Groups committed")}=""),,IF({c("Groups seen")}=0,,{c("Groups committed")}/{c("Groups seen")}))'
    formulas += [['Hunt Log', f'{col[t]}2', '={"' + t + '";ARRAYFORMULA(' + body[t] + ')}'] for t in calc]
    for i, t in enumerate(calc, n + 1):
        for r in range(3, 1001): lg.cell(r, i).number_format = '0%' if t == 'Commit rate' else 'General' if t == 'Season' else '0.0#'

    # Seasons: every one from the first hunt through two more to come
    today = dt.date.today(); now = today.year if today.month >= 8 else today.year - 1
    first = min([int(season(r['Date'])[:4]) for r in rows] + [now])
    seasons = [f'{y}–{(y + 1) % 100:02d}' for y in range(first, now + 3)]
    months = sorted({(r['Date'].month - 8) % 12 for r in rows if r.get('Ducks recovered') is not None} | {3, 4, 5})
    names = ['Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul']
    D, T, K = R('Date'), R('Day type'), R('Ducks recovered')
    A = lambda r: f'{D},">="&DATE(VALUE(LEFT($A{r},4)),8,1),{D},"<"&DATE(VALUE(LEFT($A{r},4))+1,8,1)'
    REG = f'{T},"Regular hunt"'
    title(su, 1, cfg['name'] + ' duck log', 18)
    su['A2'] = 'Averages and hunt counts use regular hunts, including zero days.' + (' Youth ducks are counted separately.' if cfg['features']['youth'] else '')
    su['A3'] = 'Latest hunt logged'; su['C3'] = f'=IF(COUNT({D})=0,"",MAX({D}))'; su['C3'].number_format = 'mmm d, yyyy'; su['C3'].alignment = Alignment(horizontal='left')
    r = 5; title(su, r, 'Ducks by season'); r += 1
    youth = cfg['features']['youth']
    hdr = ['Season'] + [names[m] for m in months] + (['Regular ducks', 'Youth ducks'] if youth else []) + ['Total ducks', 'Hunts', 'Ducks per hunt', 'Zero-duck hunts', 'Best day']
    for i, h in enumerate(hdr, 1): head(su, r, i, h)
    at = {h: L(i) for i, h in enumerate(hdr, 1)}
    def put(r, i, v, fmt='#,##0;-#,##0;"-"'): su.cell(r, i, v).number_format = fmt
    for s in seasons:
        r += 1; su.cell(r, 1, s); v = {}
        for m in months:
            v[names[m]] = f'=SUMIFS({K},{REG},{D},">="&DATE(VALUE(LEFT($A{r},4)),{8 + m},1),{D},"<"&DATE(VALUE(LEFT($A{r},4)),{9 + m},1))'
        reg = f'SUMIFS({K},{REG},{A(r)})'
        v['Regular ducks'] = '=' + reg; v['Youth ducks'] = f'=SUMIFS({K},{T},"Youth hunt",{A(r)})'
        v['Total ducks'] = f'={at["Regular ducks"]}{r}+{at["Youth ducks"]}{r}' if youth else '=' + reg
        v['Hunts'] = f'=COUNTIFS({REG},{K},">=0",{A(r)})'
        v['Ducks per hunt'] = f'=IF({at["Hunts"]}{r}=0,0,{reg}/{at["Hunts"]}{r})'
        v['Zero-duck hunts'] = f'=COUNTIFS({REG},{K},0,{A(r)})'
        v['Best day'] = f'=SUMPRODUCT(MAX((\'Hunt Log\'!$A$3:$A$1000>=DATE(VALUE(LEFT($A{r},4)),8,1))*(\'Hunt Log\'!$A$3:$A$1000<DATE(VALUE(LEFT($A{r},4))+1,8,1))*(\'Hunt Log\'!$C$3:$C$1000)))'
        for i, h in enumerate(hdr[1:], 2): put(r, i, v[h], '#,##0.0;-#,##0.0;"-"' if h == 'Ducks per hunt' else '#,##0;-#,##0;"-"')
    r += 3; title(su, r, 'Effort (fills in as hunts are logged with hunters and times)'); r += 1
    HH = R('Hunter-hours')
    eff = [('Hunts with effort', lambda r: f'=COUNTIFS({REG},{HH},">0",{A(r)})', 0), ('Hunter-hours', lambda r: f'=SUMIFS({HH},{REG},{A(r)})', 1),
           ('Ducks per hunter-hour', lambda r: f'=IF(C{r}=0,0,SUMIFS({K},{REG},{HH},">0",{A(r)})/C{r})', 2),
           ('Cripples lost', lambda r: f'=SUMIFS({R("Cripples lost")},{A(r)})', 0),
           ('Days not hunted', lambda r: f'=COUNTIFS({T},"Not hunted",{A(r)})', 0)]
    if cfg['features']['flocks']:
        S, C = R('Groups seen'), R('Groups committed')
        eff += [('Groups seen', lambda r: f'=SUMIFS({S},{C},">=0",{A(r)})', 0), ('Groups committed', lambda r: f'=SUMIFS({C},{S},">=0",{A(r)})', 0),
                ('Commit rate', lambda r: f'=IF(G{r}=0,0,H{r}/G{r})', '%')]
    if cfg['features']['well']: eff.append(('Well hours', lambda r: f'=SUMIFS({R("Well hours")},{A(r)})', 1))
    for i, h in enumerate(['Season'] + [e[0] for e in eff], 1): head(su, r, i, h)
    for s in seasons:
        r += 1; su.cell(r, 1, s)
        for i, (_, f, p) in enumerate(eff, 2):
            z = '0%' if p == '%' else '#,##0' + ('.' + '0' * p if p else ''); put(r, i, f(r), f'{z};-{z};"-"')
    def split(heading, first_head, items):
        nonlocal r
        r += 3; title(su, r, heading); r += 1
        for i, h in enumerate([first_head, 'Hunts', 'Ducks per hunt', 'Median ducks'], 1): head(su, r, i, h)
        for label, crit, filt in items:
            r += 1; su.cell(r, 1, label)
            put(r, 2, f'=COUNTIFS({REG},{K},">=0",{crit})'); put(r, 3, f'=IF(B{r}=0,0,SUMIFS({K},{REG},{crit})/B{r})', '0.0;-0.0;"-"'); su.cell(r, 4).number_format = '0.0'
            formulas.append(['Summary', f'D{r}', f"=IF(B{r}=0,,MEDIAN(FILTER('Hunt Log'!$C$3:$C,{filt},'Hunt Log'!$B$3:$B=\"Regular hunt\",'Hunt Log'!$C$3:$C<>\"\")))"])
    if cfg['location']:
        w = "'Hunt Log'!$%s$3:$%s" % (col['7 am wind'], col['7 am wind'])
        split('Ducks by 7 am wind, all seasons', '7 am wind', [(d, f'{R("7 am wind")},"{d}"', f'{w}="{d}"') for d in WINDS])
        if cfg['river']:
            b = cfg['river'].get('bins') or [5, 10, 15, 20]; q = R('River stage (ft)'); w = "'Hunt Log'!$%s$3:$%s" % ((col['River stage (ft)'],) * 2)
            items = [(f'{b[0]} ft or less', f'{q},"<={b[0]}"', f'{w}<>"",{w}<={b[0]}')]
            items += [(f'Over {x} to {y} ft', f'{q},">{x}",{q},"<={y}"', f'{w}>{x},{w}<={y}') for x, y in zip(b, b[1:])]
            items += [(f'Above {b[-1]} ft', f'{q},">{b[-1]}"', f'{w}<>"",{w}>{b[-1]}')]
            split(f'Ducks by river stage at {cfg["river"]["name"]}, all seasons', 'Stage', items)
    r += 3; title(su, r, 'Ducks by species'); r += 1
    for i, h in enumerate(['Species'] + seasons, 1): head(su, r, i, h)
    for s in cfg['species']:
        r += 1; su.cell(r, 1, s)
        for i, se in enumerate(seasons, 2):
            y = int(se[:4]); put(r, i, f'=SUMIFS({R(s)},{D},">="&DATE({y},8,1),{D},"<"&DATE({y + 1},8,1))')
    su.column_dimensions['A'].width = 20; su.sheet_view.showGridLines = False
    for i in range(2, 16): su.column_dimensions[L(i)].width = 12

    # Season Pace: running total by calendar day
    shown = seasons[:-1]; head(pace, 1, 1, 'Date')
    for i, s in enumerate(shown, 2): head(pace, 1, i, s)
    d0 = dt.date(2023, 8, 1); lo = min([(r_['Date'].month - 8) % 12 * 31 + r_['Date'].day for r_ in rows] + [3 * 31 + 20])
    hi = max([(r_['Date'].month - 8) % 12 * 31 + r_['Date'].day for r_ in rows] + [5 * 31 + 31])
    r = 1
    for k in range(366):
        d = d0 + dt.timedelta(days=k); key = (d.month - 8) % 12 * 31 + d.day
        if not lo <= key <= hi: continue
        r += 1; pace.cell(r, 1, d).number_format = 'mmm d'
        for i, s in enumerate(shown, 2):
            y = int(s[:4]); day = f'DATE({y}+YEAR($A{r})-2023,MONTH($A{r}),DAY($A{r}))'
            pace.cell(r, i, f'=IF({day}>MAX({D}),"",SUMIFS({K},{REG},{D},">="&DATE({y},8,1),{D},"<="&{day}))')
    ch = LineChart(); ch.title = 'Running duck total by date'; ch.height, ch.width = 11, 22
    ch.add_data(Reference(pace, min_col=2, max_col=len(shown) + 1, min_row=1, max_row=r), titles_from_data=True)
    ch.set_categories(Reference(pace, min_col=1, min_row=2, max_row=r)); ch.x_axis.number_format = 'mmm d'; ch.x_axis.delete = ch.y_axis.delete = False
    pace.add_chart(ch, f'{L(len(shown) + 3)}2'); pace.freeze_panes = 'B2'

    # Guide
    title(gd, 1, 'How this log works', 18)
    lines = ['Log hunts from the phone page. Each entry lands in Hunt Log, one row per day for the whole group.',
             'A second entry for the same day fills in blanks only. Anything that disagrees goes in Notes.',
             'Leave a field blank if nobody knows. Enter 0 only when it was really zero.',
             'Do not rename a column in Hunt Log. The phone page finds columns by name.',
             'Do not type in the calculated columns at the right end of Hunt Log.',
             'Groups seen: separate flocks seen from the blind. Groups committed: flocks that finished over the decoys.' if cfg['features']['flocks'] else '',
             'Weather is the 7 am reading for the hunt date. Rain is the total for the seven days before it.' if cfg['location'] else '']
    for i, t in enumerate([t for t in lines if t], 3): gd.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
    gd.column_dimensions['A'].width = 100; gd.sheet_view.showGridLines = False
    wb.save(out / 'duck-log.xlsx')
    return formulas


# ---------------------------------------------------------------- main
def main():
    if len(sys.argv) != 2: stop('usage: python3 build.py CONFIG_DIR')
    folder = Path(sys.argv[1]).resolve(); out = folder / 'out'; out.mkdir(exist_ok=True)
    cfg = load_config(folder); cols = columns(cfg); pg = pages(cfg, cols)
    ids = cfg['form']['entries']
    if cfg['form']['action']:
        want = {('off:' if n == 4 else '') + q['title'] for n, p in enumerate(pg) for q in p['items']}
        if want != set(ids): stop(f'form entry IDs do not match the questions. Missing {sorted(want - set(ids))}, extra {sorted(set(ids) - want)}')
        if not re.fullmatch(r'https://docs\.google\.com/forms/d/e/[\w-]+/formResponse', cfg['form']['action']): stop('form action must end in /formResponse')
    site(cfg, folder, out / 'site')
    rows = read_history(folder / 'history.csv', cols, cfg); formulas = sheet(cfg, cols, rows, out)
    gs = (HERE / 'script.gs').read_text()
    for a, b in (('__NAME_JSON__', json.dumps(cfg['name'], ensure_ascii=False)), ('__NAME__', cfg['name'].replace('*/', '')),
                 ('__TZ__', json.dumps(cfg['timezone'])), ('__PAGES__', json.dumps(pg, ensure_ascii=False, indent=1)),
                 ('__FORMULAS__', json.dumps(formulas, ensure_ascii=False, indent=1))): gs = gs.replace(a, b)
    (out / 'form script.txt').write_text(gs)

    print(f'Built {out}')
    print('Phone page is ' + ('connected to a form.' if cfg['form']['action'] else 'NOT connected to a form yet.'))
    if rows:
        print('\nHistory loaded. Check these against the original sheet:')
        for s in sorted({season(r['Date']) for r in rows}):
            for t in DAY_TYPES:
                got = [r for r in rows if season(r['Date']) == s and r['Day type'] == t]
                if got: print(f'  {s}  {t:13} {len(got):4} days  {sum(r.get("Ducks recovered", 0) for r in got):6} ducks')
        print(f'  All: {len(rows)} days, {sum(r.get("Ducks recovered", 0) for r in rows)} ducks')


if __name__ == '__main__': main()
