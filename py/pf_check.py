#!/usr/bin/env python3
"""MSCA Postdoctoral Fellowship proposal checker (Part B-1 / B-2 / ESR).

Deterministic, offline, standard library only (PDF input needs PyMuPDF if you have it).
It never sends the proposal anywhere and never says "eligible" or "admissible":
it lists format, structure and consistency issues against the official Part B template
(HE MSCA PF application form V5.0, 27.03.2026, call 2026). Check your own call's template.

Usage:
  pf_check.py b1 PartB1.docx [--months 24] [--json]      Part B-1 (sections 1-3, 10-page limit)
  pf_check.py b2 PartB2.docx [--json]                    Part B-2 (CV, capacity, ethics, Green Charter)
  pf_check.py esr ESR.txt [--draft PartB1.docx] [--json] Map last year's evaluation weaknesses to your new draft
  pf_check.py auto FILE                                  Guess b1/b2 from the content
Input: .docx, .md, .txt, or .pdf (PDF only if PyMuPDF is installed).
"""
import json
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
EP = '{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}'
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

TEMPLATE = 'HE MSCA PF application form V5.0 (27.03.2026)'
PAGE_LIMIT = 10
MIN_BODY_PT = 11.0
MIN_OTHER_PT = 8.0
MIN_MARGIN_MM = 15.0
A4_MM = (210.0, 297.0)
REFERENCE_FONTS = {'times new roman', 'times', 'nimbus roman no9 l', 'nimbus roman no. 9 l', 'nimbus roman'}
WEIGHTS = {'Excellence': 0.5, 'Impact': 0.3, 'Implementation': 0.2}
WORDS_PER_PAGE = 620  # rough: Times New Roman 11 pt, single spacing, 15 mm margins, some tables

# ---------------------------------------------------------------- document model


class Para:
    def __init__(self, text, style='', heading=False, in_table=False, runs=None, page=None):
        self.page = page
        self.text = text
        self.style = style
        self.heading = heading
        self.in_table = in_table
        self.runs = runs or []  # (text, size_pt or None, font or None, condensed bool)


class Doc:
    def __init__(self, kind):
        self.kind = kind        # docx / text / pdf
        self.paras = []         # body paragraphs incl. table cell paragraphs (in_table=True)
        self.tables = []        # list of rows, row = list of cell texts
        self.pages = None       # page count if known
        self.pages_source = ''
        self.page_size_mm = []  # list of (w, h)
        self.margins_mm = []    # list of (top, bottom, left, right)
        self.line_spacing_issues = []
        self.links = 0
        self.format_known = False

    @property
    def text(self):
        return '\n'.join(p.text for p in self.paras)


def _int(v, d=None):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return d


def _styles(z):
    """style id -> dict(basedOn, sz, font, name, type); plus docDefaults and theme fonts."""
    st = {}
    defaults = {'sz': None, 'font': None}
    theme = {}
    try:
        th = ET.fromstring(z.read('word/theme/theme1.xml'))
        for tag, key in (('majorFont', 'major'), ('minorFont', 'minor')):
            el = th.find(f'.//{A}{tag}/{A}latin')
            if el is not None:
                theme[key] = el.get('typeface')
    except KeyError:
        pass
    try:
        root = ET.fromstring(z.read('word/styles.xml'))
    except KeyError:
        return st, defaults, theme
    dd = root.find(f'{W}docDefaults/{W}rPrDefault/{W}rPr')
    if dd is not None:
        defaults['sz'], defaults['font'], _ = _rpr(dd, theme)
    for s in root.findall(f'{W}style'):
        sid = s.get(f'{W}styleId')
        name_el = s.find(f'{W}name')
        based = s.find(f'{W}basedOn')
        rpr = s.find(f'{W}rPr')
        sz = font = None
        if rpr is not None:
            sz, font, _ = _rpr(rpr, theme)
        ppr = s.find(f'{W}pPr')
        line = None
        if ppr is not None:
            sp = ppr.find(f'{W}spacing')
            if sp is not None and sp.get(f'{W}line') and sp.get(f'{W}lineRule', 'auto') == 'auto':
                line = _int(sp.get(f'{W}line'))
        st[sid] = {'basedOn': based.get(f'{W}val') if based is not None else None, 'sz': sz, 'font': font,
                   'name': (name_el.get(f'{W}val') if name_el is not None else sid) or '', 'type': s.get(f'{W}type'),
                   'line': line, 'default': s.get(f'{W}default') in ('1', 'true')}
    return st, defaults, theme


def _rpr(rpr, theme):
    sz = font = None
    condensed = False
    el = rpr.find(f'{W}sz')
    if el is not None and el.get(f'{W}val'):
        sz = _int(el.get(f'{W}val')) / 2.0
    f = rpr.find(f'{W}rFonts')
    if f is not None:
        font = f.get(f'{W}ascii') or f.get(f'{W}hAnsi')
        if not font:
            t = f.get(f'{W}asciiTheme') or f.get(f'{W}hAnsiTheme') or ''
            if t:
                font = theme.get('major' if 'major' in t.lower() else 'minor')
    sp = rpr.find(f'{W}spacing')
    if sp is not None and _int(sp.get(f'{W}val'), 0) < 0:
        condensed = True
    w = rpr.find(f'{W}w')
    if w is not None and _int(w.get(f'{W}val'), 100) < 100:
        condensed = True
    return sz, font, condensed


def _style_attr(st, sid, key, default_para=None, depth=0):
    while sid and depth < 20:
        s = st.get(sid)
        if not s:
            break
        if s.get(key) is not None:
            return s[key]
        sid = s['basedOn']
        depth += 1
    return None


def load_docx(path):
    d = Doc('docx')
    d.format_known = True
    with zipfile.ZipFile(path) as z:
        st, defaults, theme = _styles(z)
        normal = next((k for k, v in st.items() if v['type'] == 'paragraph' and v['default']), 'Normal')
        root = ET.fromstring(z.read('word/document.xml'))
        try:
            app = ET.fromstring(z.read('docProps/app.xml'))
            pg = app.find(f'{EP}Pages')
            if pg is not None and _int(pg.text):
                d.pages = _int(pg.text)
                d.pages_source = 'Word page count saved in the file (may be stale: re-save or export to PDF)'
        except KeyError:
            pass
    body = root.find(f'{W}body')

    def para(p, in_table):
        ppr = p.find(f'{W}pPr')
        sid = None
        line = None
        if ppr is not None:
            ps = ppr.find(f'{W}pStyle')
            sid = ps.get(f'{W}val') if ps is not None else None
            sp = ppr.find(f'{W}spacing')
            if sp is not None and sp.get(f'{W}line'):
                rule = sp.get(f'{W}lineRule', 'auto')
                if rule == 'auto':
                    line = _int(sp.get(f'{W}line'))
                elif rule == 'exact':
                    line = ('exact', _int(sp.get(f'{W}line')))
        sid = sid or normal
        if line is None:
            line = _style_attr(st, sid, 'line') or _style_attr(st, normal, 'line')
        sname = st.get(sid, {}).get('name', sid or '')
        heading = bool(re.match(r'(heading|title|berschrift|titre|kop)', sname, re.I))
        p_sz = _style_attr(st, sid, 'sz') or _style_attr(st, normal, 'sz') or defaults['sz'] or 10.0
        p_font = _style_attr(st, sid, 'font') or _style_attr(st, normal, 'font') or defaults['font'] or theme.get('minor')
        runs = []
        texts = []
        for r in p.iter(f'{W}r'):
            t = ''.join((x.text or '') if x.tag == f'{W}t' else ('\t' if x.tag == f'{W}tab' else '')
                        for x in r if x.tag in (f'{W}t', f'{W}tab'))
            if not t:
                continue
            rpr = r.find(f'{W}rPr')
            sz, font, cond = (None, None, False)
            if rpr is not None:
                sz, font, cond = _rpr(rpr, theme)
                rs = rpr.find(f'{W}rStyle')
                if rs is not None:
                    sz = sz or _style_attr(st, rs.get(f'{W}val'), 'sz')
                    font = font or _style_attr(st, rs.get(f'{W}val'), 'font')
            runs.append((t, sz or p_sz, font or p_font, cond))
            texts.append(t)
        d.links += len(p.findall(f'.//{W}hyperlink'))
        text = ''.join(texts).strip()
        if isinstance(line, int) and line < 240 and text:
            d.line_spacing_issues.append((f'{line / 240:.2f} lines', text[:60]))
        elif isinstance(line, tuple) and text:
            # exact spacing: below 1.0 x the font size (pt*20 twips) is tighter than single
            if line[1] < p_sz * 20 * 1.0:
                d.line_spacing_issues.append((f'exactly {line[1] / 20:.1f} pt with {p_sz:g} pt text', text[:60]))
        return Para(text, sname, heading, in_table, runs)

    def walk(el):
        for ch in el:
            if ch.tag == f'{W}p':
                pa = para(ch, False)
                if pa.text:
                    d.paras.append(pa)
            elif ch.tag == f'{W}tbl':
                rows = []
                for tr in ch.findall(f'{W}tr'):
                    cells = []
                    for tc in tr.findall(f'{W}tc'):
                        ctext = []
                        for p in tc.iter(f'{W}p'):
                            pa = para(p, True)
                            if pa.text:
                                d.paras.append(pa)
                                ctext.append(pa.text)
                        cells.append(' '.join(ctext))
                    rows.append(cells)
                d.tables.append(rows)
            elif ch.tag in (f'{W}sdt', f'{W}sdtContent', f'{W}customXml'):
                walk(ch)
    walk(body)
    for sp in root.iter(f'{W}sectPr'):
        pz = sp.find(f'{W}pgSz')
        pm = sp.find(f'{W}pgMar')
        if pz is not None:
            w, h = _int(pz.get(f'{W}w')), _int(pz.get(f'{W}h'))
            if w and h:
                d.page_size_mm.append((round(w / 56.6929, 1), round(h / 56.6929, 1)))
        if pm is not None:
            d.margins_mm.append(tuple(round(abs(_int(pm.get(f'{W}{k}'), 0)) / 56.6929, 1)
                                      for k in ('top', 'bottom', 'left', 'right')))
    return d


def load_text(path):
    d = Doc('text')
    with open(path, encoding='utf-8', errors='replace') as f:
        raw = f.read()
    rows = []
    for line in raw.splitlines() + ['']:
        s = line.strip()
        if s.startswith('|') and s.endswith('|'):
            cells = [c.strip() for c in s.strip('|').split('|')]
            if not all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c):
                rows.append(cells)
                d.paras.append(Para(' '.join(cells), in_table=True))
            continue
        if rows:
            d.tables.append(rows)
            rows = []
        if not s:
            continue
        heading = s.startswith('#')
        d.paras.append(Para(s.lstrip('#').strip(), 'Heading' if heading else '', heading))
    d.links = len(re.findall(r'https?://', raw))
    return d


def load_pdf(path):
    try:
        import pymupdf  # noqa
    except ImportError:
        try:
            import fitz as pymupdf  # noqa
        except ImportError:
            sys.exit('PDF input needs PyMuPDF (pip install pymupdf). Or give the .docx.')
    d = Doc('pdf')
    d.format_known = True
    doc = pymupdf.open(path)
    # lines repeated at the same height on most pages are running headers/footers
    seen = {}
    for page in doc:
        for b in page.get_text('dict')['blocks']:
            for ln in b.get('lines', []):
                t = re.sub(r'\d+', '#', ''.join(sp['text'] for sp in ln['spans'])).strip()
                if t:
                    seen.setdefault((t, round(ln['bbox'][1] / 6)), set()).add(page.number)
    running = {k for k, v in seen.items() if len(v) >= max(2, 0.5 * len(doc))}
    d.pages = len(doc)
    d.pages_source = 'PDF page count (what the portal counts)'
    for pno, page in enumerate(doc, 1):
        r = page.rect
        top_zone, bottom_zone = 15 / 25.4 * 72, r.height - 12 / 25.4 * 72
        d.page_size_mm.append((round(r.width / 72 * 25.4, 1), round(r.height / 72 * 25.4, 1)))
        x0 = y0 = 1e9
        x1 = y1 = 0
        data = page.get_text('dict')
        for b in data['blocks']:
            if b.get('type') != 0:
                continue
            for ln in b['lines']:
                key = (re.sub(r'\d+', '#', ''.join(sp['text'] for sp in ln['spans'])).strip(), round(ln['bbox'][1] / 6))
                edge = ln['bbox'][3] <= top_zone or ln['bbox'][1] >= bottom_zone or key in running
                runs = []
                for s in ln['spans']:
                    if not s['text'].strip():
                        continue
                    runs.append((s['text'], round(s['size'] * 2) / 2, s['font'].split('+')[-1], False))
                    bx = s['bbox']
                    if edge:
                        continue
                    x0, y0, x1, y1 = min(x0, bx[0]), min(y0, bx[1]), max(x1, bx[2]), max(y1, bx[3])
                text = ''.join(t for t, *_ in runs).strip()
                if text:
                    d.paras.append(Para(text, 'header/footer' if edge else '', runs=runs, page=pno))
        d.links += len([l for l in page.get_links() if l.get('uri')])
        if x1 > 0:
            # text extent stands in for margins; headers/footers are excluded by the template rule,
            # so we only report the body extent, as a warning.
            mm = lambda v: round(v / 72 * 25.4, 1)
            d.margins_mm.append((mm(y0), mm(r.height - y1), mm(x0), mm(r.width - x1)))
    return d


def load(path):
    p = path.lower()
    if p.endswith('.docx'):
        return load_docx(path)
    if p.endswith('.pdf'):
        return load_pdf(path)
    return load_text(path)

# ---------------------------------------------------------------- template knowledge


B1_SECTIONS = [
    ('1', 'Excellence', r'excellence'),
    ('1.1', 'Objectives and beyond the state of the art', r'objectives|state.of.the.art|pertinence'),
    ('1.2', 'Methodology', r'methodolog'),
    ('1.3', 'Supervision, training and two-way transfer of knowledge', r'supervision|transfer of knowledge|training'),
    ('1.4', "Researcher's professional experience, competences and skills", r'professional experience|competences|researcher.s'),
    ('2', 'Impact', r'impact'),
    ('2.1', 'Career perspectives and employability', r'career|employability'),
    ('2.2', 'Dissemination, exploitation and communication', r'dissemination|exploitation|communication'),
    ('2.3', 'Magnitude and importance of expected impacts', r'magnitude|importance|expected .*impacts|scientific, societal'),
    ('3', 'Quality and efficiency of the implementation', r'implementation'),
    ('3.1', 'Work plan, risks and effort', r'work ?plan|risk'),
    ('3.2', 'Host institutions and hosting arrangements', r'host|participating organisation'),
]

# aspect: (label, regex that shows the aspect is addressed, what the template asks)
ASPECTS = {
    '1.1': [('measurable objectives', r'objective', 'objectives that are measurable, verifiable and realistic'),
            ('measurable/verifiable', r'measurab|verifiab|indicator|KPI|success criteri', 'say how each objective is measured or verified'),
            ('beyond the state of the art', r'state.of.the.art|beyond|novel|first time|ground-?breaking', 'how the project goes beyond the state of the art')],
    '1.2': [('overall methodology', r'method', 'concepts, models, assumptions; challenges and how to overcome them'),
            ('interdisciplinarity', r'interdisciplin|multidisciplin|disciplines|cross-disciplin', 'integration of disciplines, or a justification if not needed'),
            ('gender dimension / diversity', r'\bgender|\bsex\b|diversity', 'gender dimension in the research content, or a justification'),
            ('open science practices', r'open science|open access|\bFAIR\b|pre-?print|repositor|zenodo|open data|open-source|open source', 'open science practices adapted to the work, or a justification')],
    '1.3': [('supervisor experience', r'supervis', "supervisor's experience, track record, collaborations and supervision record"),
            ('training activities', r'training|course|workshop|school', 'planned training: scientific, management, transferable skills'),
            ('transfer of knowledge', r'transfer of knowledge|knowledge transfer|two-way|three-way|bring to the host|benefit (to|for) the host', 'two-way (EF) or three-way (GF) transfer of knowledge')],
    '1.4': [('existing experience', r'experience|expertise|track record|publication', "researcher's experience in relation to the project")],
    '2.1': [('career measures', r'career', 'specific measures for career perspectives inside and/or outside academia'),
            ('employability', r'employab|job market|independen|position|industry|non-academic', 'employability'),
            ('skills development', r'skill', 'how new skills feed the future career')],
    '2.2': [('dissemination', r'dissemina|publication|conference|journal', 'dissemination measures and target groups'),
            ('exploitation', r'exploit|uptake|reuse|re-use|patent|licen|spin-?off|commerciali', 'exploitation measures'),
            ('communication / public engagement', r'communicat|public engagement|outreach|citizens|general public|European Researchers', 'communication: messages, tools, channels per target group'),
            ('target groups', r'target group|audience|stakeholder|end.users|policy.?makers|community', 'named target groups'),
            ('intellectual property (if relevant)', r'intellectual property|\bIPR?\b|patent|copyright|licen|trade secret', 'IP strategy, if relevant')],
    '2.3': [('scientific impact', r'scientific', 'scientific impacts'),
            ('economic/technological impact', r'econom|technolog|industr|market|cost', 'economic/technological impacts (if relevant)'),
            ('societal impact', r'societ|citizens|health|policy|environment|climate', 'societal impacts (if relevant)'),
            ('target groups who benefit', r'target group|benefit|patients|users|stakeholder', 'which target groups benefit')],
    '3.1': [('work packages', r'work package|\bWP\s?\d', 'overall structure with work packages'),
            ('deliverables', r'deliverable|\bD\s?\d', 'deliverables'),
            ('milestones', r'milestone|\bMS\s?\d', 'milestones'),
            ('Gantt chart', r'gantt', 'a Gantt chart (WPs, deliverables, milestones, secondments, placements), in months not dates'),
            ('risks and mitigation', r'risk', 'risks of research and/or administrative nature'),
            ('mitigation measures', r'mitigat|contingenc|fallback|fall-back|alternative', 'mitigation measures')],
    '3.2': [('hosting arrangements', r'hosting|integrat|welcome|onboard|induction', 'hosting arrangements and integration in the team'),
            ('support services', r'support|services|HR|EURAXESS|career (centre|center|service)|housing|visa|language course', 'support services available to the researcher'),
            ('infrastructure and facilities', r'infrastructure|facilit|equipment|laborator|computing|librar', 'quality and capacity of the host: infrastructure, logistics, facilities')],
}

INSTRUCTION_LEFTOVERS = [
    r'At a minimum, address the following aspects',
    r'Example, not to be completed',
    r'Start of page count',
    r'End of page count',
    r'Instructions for Drafting Part B',
    r'Please remove all instruction pages',
    r'Describe the quality and pertinence of the R&I objectives',
    r'Remember that this question relates to the content',
    r'Provide a narrative explaining how the project',
    r'\[insert|\[Full name \+ Legal Entity',
]

COMMON_ACRONYMS = set('''EU EC MSCA PF EF GF WP WPS MS PHD PHDS IP IPR DMP FAIR CV CVS AI ERC UK US USA PI HR SME SMES KPI KPIS OA PIC
ESR REA NCP R&D R&I ORCID DOI ID PDF COVID NGO NGOS UN OECD ETH CNRS NIH DNA RNA GDPR ISO TBD N/A OK EUR EURAXESS STEM
ICT IT GPU CPU HPC ML NLP LLM RQ RQS EOSC MOOC II III IV VI VII VIII IX XI XII'''.split())

MONTHS_RE = r'\b(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|jun(e)?|jul(y)?|aug(ust)?|sep(t(ember)?)?|oct(ober)?|nov(ember)?|dec(ember)?)\b'

# ---------------------------------------------------------------- helpers


def issue(level, where, what, fix=''):
    return {'level': level, 'where': where, 'what': what, 'fix': fix}


def find_sections(doc, specs):
    """Return {num: index of heading para}. Number match first, then keywords on heading-like lines."""
    found = {}
    for i, p in enumerate(doc.paras):
        if p.in_table:
            continue
        t = p.text.strip()
        if len(t) > 220:
            continue
        m = re.match(r'^(?:section\s+)?(\d(?:\.\d)?)\.?\s*[\).:\-–]?\s*(.*)$', t, re.I)
        if not m:
            continue
        num, rest = m.group(1), m.group(2)
        for snum, _, kw in specs:
            if snum == num and snum not in found and (re.search(kw, rest, re.I) or len(rest.split()) <= 12 or p.heading):
                found[snum] = i
    # keyword fallback for headings without visible numbers (Word auto-numbering)
    for snum, _, kw in specs:
        if snum in found:
            continue
        lo = max([found[k] for k in found if k < snum] or [-1])
        hi = min([found[k] for k in found if k > snum] or [len(doc.paras)])
        for i in range(lo + 1, hi):
            p = doc.paras[i]
            if p.in_table or len(p.text.split()) > 25:
                continue
            if (p.heading or len(p.text.split()) <= 14) and re.search(kw, p.text, re.I) and not re.search(r'[.;]\s+\w', p.text[:-1]):
                found[snum] = i
                break
    return found


def section_text(doc, found, specs):
    """num -> text from its heading to the next found heading (subsections only get their own span)."""
    order = sorted(found.items(), key=lambda kv: kv[1])
    out = {}
    for k, (num, idx) in enumerate(order):
        end = order[k + 1][1] if k + 1 < len(order) else len(doc.paras)
        out[num] = '\n'.join(p.text for p in doc.paras[idx + 1:end])
    # a top-level section also owns its subsections' text
    for num, _, _ in specs:
        if '.' not in num and num in found:
            out[num] = '\n'.join(out.get(n, '') for n, _, _ in specs if n == num or n.startswith(num + '.'))
    return out


def snippet(t, n=70):
    t = re.sub(r'\s+', ' ', t).strip()
    return t if len(t) <= n else t[:n - 1] + '…'


def word_count(t):
    return len(re.findall(r"[\w'’-]+", t))

# ---------------------------------------------------------------- checks


def check_format(doc, issues):
    if not doc.format_known:
        issues.append(issue('INFO', 'format', 'Fonts, margins and page count cannot be read from plain text.',
                            'Run the checker on the .docx or the exported PDF as well.'))
        return
    for w, h in set(doc.page_size_mm):
        if abs(w - A4_MM[0]) > 2 or abs(h - A4_MM[1]) > 2:
            issues.append(issue('FORMAT', 'page size', f'Page size {w}×{h} mm is not A4 (210×297 mm).',
                                'Set the paper size to A4 (US Letter is a common slip).'))
    if doc.margins_mm:
        worst = [min(m[i] for m in doc.margins_mm) for i in range(4)]
        names = ('top', 'bottom', 'left', 'right')
        small = [f'{n} {v} mm' for n, v in zip(names, worst) if v + 0.3 < MIN_MARGIN_MM]
        if small:
            src = 'text reaches' if doc.kind == 'pdf' else 'margin'
            issues.append(issue('FORMAT' if doc.kind == 'docx' else 'WARN', 'margins',
                                f'{src} below 15 mm: ' + ', '.join(small) + '.',
                                'All margins must be at least 15 mm (headers/footers excluded).'))
    # fonts and sizes
    small_body, tiny, fonts = [], [], {}
    condensed = []
    for p in doc.paras:
        other = bool(re.search(r'caption|footnote|endnote|header|footer|toc|title', p.style or '', re.I))
        for t, sz, font, cond in p.runs:
            n = len(t.strip())
            if not n:
                continue
            if font:
                fonts[font] = fonts.get(font, 0) + n
            if sz is not None and sz < MIN_OTHER_PT:
                tiny.append((sz, p.text + (f' (page {p.page})' if p.page else '')))
            elif sz is not None and sz < MIN_BODY_PT and not other and not p.heading:
                if doc.kind == 'pdf' and (re.fullmatch(r'[\d\s,;\[\]–-]+', t.strip()) or n < 4):
                    continue  # superscripts, footnote marks, page numbers
                small_body.append((sz, p.text, p.in_table, p.page))
            if cond:
                condensed.append(p.text)
    if small_body:
        ex = small_body[0]
        fix = 'Body text, including text in tables, must be at least 11 pt. Only headers, footnotes, captions, formulas may go down to 8 pt.'
        if doc.kind == 'pdf':
            pages = sorted({pg for *_, pg in small_body if pg})
            issues.append(issue('WARN', 'font size',
                                f'{len(small_body)} text line(s) between 8 and 11 pt on page(s) {", ".join(map(str, pages[:12]))}, e.g. {ex[0]:g} pt in "{snippet(ex[1], 50)}".',
                                'Fine if these are footnotes, captions or formulas; not fine for body text or table text (Gantt, risk table). ' + fix))
        else:
            in_tables = sum(1 for *_, tb, _ in small_body if tb)
            issues.append(issue('FORMAT', 'font size',
                                f'{len(small_body)} body text run(s) below 11 pt ({in_tables} in tables), e.g. {ex[0]:g} pt in "{snippet(ex[1], 50)}".', fix))
    if tiny:
        ex = tiny[0]
        issues.append(issue('FORMAT', 'font size', f'{len(tiny)} run(s) below 8 pt, e.g. {ex[0]:g} pt in "{snippet(ex[1], 50)}".',
                            'Nothing may be smaller than 8 pt, including captions and footnotes; check figure labels too.'))
    if condensed:
        issues.append(issue('FORMAT', 'character spacing', f'{len(condensed)} paragraph(s) use condensed or scaled characters, e.g. "{snippet(condensed[0], 50)}".',
                            'Standard character spacing is required.'))
    if doc.line_spacing_issues:
        v, t = doc.line_spacing_issues[0]
        issues.append(issue('FORMAT', 'line spacing', f'{len(doc.line_spacing_issues)} paragraph(s) below single line spacing ({v}), e.g. "{snippet(t, 50)}".',
                            'Use at least single line spacing.'))
    if fonts:
        total = sum(fonts.values())
        main = max(fonts, key=fonts.get)
        base = re.sub(r'[,-](bold|italic|regular|roman|mt|psmt).*$', '', main, flags=re.I).lower()
        base = re.sub(r'(psmt|mt|-?bold|-?italic)$', '', base.replace('timesnewroman', 'times new roman'), flags=re.I).strip()
        if base not in REFERENCE_FONTS and not base.startswith('times'):
            issues.append(issue('WARN', 'body font', f'Main font is {main} ({round(100 * fonts[main] / total)} % of the text), not Times New Roman.',
                                'Another font is allowed only if legible and not shorter than Times New Roman; evaluators are told to check. Safer: Times New Roman 11 pt.'))


def check_pages(doc, issues, limit=PAGE_LIMIT):
    words = word_count(doc.text)
    est = round(words / WORDS_PER_PAGE + 0.25 * len(doc.tables), 1)
    if doc.pages:
        if doc.pages > limit:
            issues.append(issue('FORMAT', 'page limit', f'{doc.pages} pages ({doc.pages_source}); limit is {limit}.',
                                f'Pages after {limit} are made invisible to evaluators. Cut, do not shrink fonts or margins.'))
        elif doc.kind == 'docx':
            issues.append(issue('INFO', 'page limit', f'{doc.pages} pages per the file ({doc.pages_source}).',
                                'Confirm on the PDF you upload: the portal counts the PDF.'))
    elif doc.kind == 'text':
        lvl = 'WARN' if est > limit else 'INFO'
        issues.append(issue(lvl, 'page limit', f'{words} words ≈ {est} pages at Times New Roman 11 pt (rough estimate); limit is {limit}.',
                            'Only the exported PDF tells; check it there.'))
    return words, est


def check_leftovers(doc, issues):
    hits = []
    for pat in INSTRUCTION_LEFTOVERS:
        for p in doc.paras:
            if re.search(pat, p.text, re.I):
                hits.append(p.text)
                break
    if hits:
        issues.append(issue('FORMAT', 'template text', f'{len(hits)} template instruction line(s) still in the document, e.g. "{snippet(hits[0], 60)}".',
                            'Remove instruction pages and guidance text: they count towards the page limit.'))


def check_structure(doc, issues, specs, aspects=True):
    found = find_sections(doc, specs)
    missing = [f'{n} {name}' for n, name, _ in specs if n not in found]
    if missing:
        issues.append(issue('MISSING', 'structure', 'Section heading(s) not found: ' + '; '.join(missing) + '.',
                            'Keep the template numbering and titles: evaluators score sub-criterion by sub-criterion.'))
    order = [n for n, _, _ in specs if n in found]
    positions = [found[n] for n in order]
    if positions != sorted(positions):
        issues.append(issue('WARN', 'structure', 'Sections are not in the template order.', 'Follow the template order 1.1 → 3.2.'))
    texts = section_text(doc, found, specs)
    if aspects:
        for num, items in ASPECTS.items():
            if num not in found:
                continue
            t = texts.get(num, '')
            if num == '3.1':  # tables after the heading belong to 3.1 in most drafts
                t += '\n' + '\n'.join(' '.join(' '.join(r) for r in tb) for tb in doc.tables)
            for label, rx, ask in items:
                if not re.search(rx, t, re.I):
                    lvl = 'INFO' if '(if relevant)' in label else 'MISSING'
                    issues.append(issue(lvl, num, f'No sign of "{label}" in {num}.', f'The template asks for: {ask}.'))
    return found, texts


def check_impact_numbers(texts, issues):
    t = texts.get('2.3', '')
    if not t:
        return
    nums = re.findall(r'\b\d[\d,.]*\s?(%|percent|million|thousand|k\b|people|patients|users|researchers|students|€|EUR|tonnes|years?)', t, re.I)
    if len(nums) < 2:
        issues.append(issue('WARN', '2.3', f'Only {len(nums)} quantified estimate(s) in 2.3.',
                            'The template asks for "credible quantified estimates where possible": size of the target group, share that benefits, value of the benefit.'))


IDRX = {
    'D': re.compile(r'\bD\s?(\d{1,2})(?:\.(\d{1,2}))?\b'),
    'MS': re.compile(r'\bMS\s?(\d{1,2})\b'),
    'WP': re.compile(r'\bWP\s?(\d{1,2})\b'),
}


def _month_vals(s):
    out = []
    for m in re.finditer(r'\b(?:M|Month\s?)(\d{1,2})\b', s):
        out.append(int(m.group(1)))
    return out


def detect_months(doc, given):
    if given:
        return given, 'given'
    t = doc.text
    if re.search(r'global fellowship|\bGF\b', t, re.I) and not re.search(r'european fellowship|\bEF\b', t):
        return 36, 'Global Fellowship detected (12–24 months outgoing + 12 return); pass --months'
    m = re.search(r'\b(1[2-9]|2[0-4]|3[0-6])[- ]months?\b', t, re.I)
    if m:
        return int(m.group(1)), f'"{m.group(0)}" found in the text; pass --months if wrong'
    return 24, 'default for a European Fellowship (12–24 months); pass --months'


def check_workplan(doc, issues, months):
    text = doc.text
    table_text = '\n'.join(' | '.join(r) for tb in doc.tables for r in tb)
    # ids defined in tables (a row whose first cells hold the id)
    defined = {'D': {}, 'MS': {}, 'WP': {}}
    for tb in doc.tables:
        for row in tb:
            head = ' '.join(row[:2])
            for kind, rx in IDRX.items():
                m = rx.search(head)
                if m and m.start() < 12:
                    key = m.group(0).replace(' ', '')
                    title = ' '.join(c for c in row[1:3] if c and not rx.fullmatch(c.strip()))
                    defined[kind].setdefault(key, []).append((snippet(title, 50), _month_vals(' '.join(row))))
    used = {k: sorted(set(m.group(0).replace(' ', '') for m in rx.finditer(text))) for k, rx in IDRX.items()}
    for kind in ('D', 'MS'):
        if defined[kind]:
            ghost = [x for x in used[kind] if x not in defined[kind]]
            if ghost:
                issues.append(issue('CHECK', '3.1', f'{", ".join(ghost[:8])} mentioned but not in any {"deliverable" if kind == "D" else "milestone"} table.',
                                    'Every deliverable/milestone named in the text should appear in the table with its month.'))
        for key, defs in defined[kind].items():
            titles = {t for t, _ in defs if t}
            if len(titles) > 1:
                issues.append(issue('CHECK', '3.1', f'{key} appears with different titles: {" / ".join(sorted(titles)[:3])}.',
                                    'Use the same title for an item everywhere (template: consistent naming and numbering).'))
    wps = {int(re.sub(r'\D', '', w)) for w in used['WP']}
    for key in used['D']:
        m = re.match(r'D(\d+)\.(\d+)', key)
        if m and wps and int(m.group(1)) not in wps:
            issues.append(issue('CHECK', '3.1', f'{key} points to WP{m.group(1)}, which is never described.', 'Check the deliverable numbering D<WP>.<n>.'))
    if wps:
        gaps = sorted(set(range(1, max(wps) + 1)) - wps)
        if gaps:
            issues.append(issue('CHECK', '3.1', f'Work package numbering skips WP{", WP".join(map(str, gaps))}.', 'Renumber or add the missing work package.'))
    allm = _month_vals(table_text) + _month_vals(text)
    late = sorted({m for m in allm if m > months})
    if late:
        issues.append(issue('CHECK', '3.1', f'Month(s) {", ".join(f"M{m}" for m in late)} fall after the project end (M{months}).',
                            'Move them inside the duration, or pass --months with the real duration.'))
    if any(m == 0 for m in allm):
        issues.append(issue('CHECK', '3.1', 'An item is set at M0.', 'The action starts at Month 1.'))
    # DMP deliverable: template says by month 6 if funded
    for tb in doc.tables:
        for row in tb:
            r = ' '.join(row)
            if re.search(r'data management plan|\bDMP\b', r, re.I):
                ms = _month_vals(r) or [int(x) for x in re.findall(r'(?<![\d.])(\d{1,2})(?![\d.])', ' '.join(row[2:]))]
                if ms and min(ms) > 6:
                    issues.append(issue('CHECK', '3.1', f'Data management plan dated M{min(ms)}.',
                                        'If funded, the DMP is due by month 6 (template, open science note).'))
    # Gantt: months, not dates
    gantt = [tb for tb in doc.tables if re.search(r'gantt', ' '.join(' '.join(r) for r in tb[:2]), re.I)
             or sum(1 for c in (tb[0] if tb else []) if re.fullmatch(r'(M|Month\s?)?\d{1,2}', c.strip())) >= 6]
    has_gantt_word = re.search(r'gantt', text, re.I)
    if not gantt and not has_gantt_word:
        issues.append(issue('MISSING', '3.1', 'No Gantt chart found (no table with month columns, no "Gantt").',
                            'A Gantt chart is mandatory, inside the 10 pages. If it is an image, ignore this line.'))
    for tb in gantt:
        head = ' '.join(' '.join(r) for r in tb[:2])
        if re.search(MONTHS_RE + r'|\b20\d\d\b', head, re.I):
            issues.append(issue('CHECK', '3.1', 'The Gantt chart shows calendar dates.',
                                'Use months elapsed from the start (Month 1, Month 2…), no actual dates.'))
    if re.search(r'\brisk', text, re.I):
        if not re.search(r'likelihood|probability', text, re.I) or not re.search(r'severity|impact', text, re.I):
            issues.append(issue('WARN', '3.1', 'Risks are named but not rated for likelihood and severity.',
                                'The template defines critical risks with a likelihood and a severity (low/medium/high).'))
    return defined, used


def check_acronyms(doc, issues):
    def mostly_upper(t):
        letters = [c for c in t if c.isalpha()]
        return letters and sum(c.isupper() for c in letters) > 0.5 * len(letters)
    text = '\n'.join(p.text for p in doc.paras if not mostly_upper(p.text) and p.style != 'header/footer')
    defined = set(re.findall(r'\(([A-Z][A-Za-z0-9&-]{1,9}s?)\)', text))
    for tb in doc.tables:  # abbreviation tables
        for row in tb:
            if len(row) >= 2 and re.fullmatch(r'[A-Z][A-Za-z0-9&-]{1,9}', row[0].strip()):
                defined.add(row[0].strip())
    undefined = []
    seen = set()
    counts = {}
    for m in re.finditer(r'\b([A-Z][A-Z0-9&]{1,8})s?\b', text):
        counts[m.group(1)] = counts.get(m.group(1), 0) + 1
    for m in re.finditer(r'\b([A-Z][A-Z0-9&]{1,8})s?\b', text):
        a = m.group(1)
        before, after = text[max(0, m.start() - 12):m.start()], text[m.end():m.end() + 12]
        if re.search(r'\b[A-Z]{2,}[\s:,-]*$', before) or re.match(r'[\s:,-]*[A-Z]{2,}\b', after) or counts[a] < 2:
            continue
        if a in seen or a.upper() in COMMON_ACRONYMS or a in defined or a.rstrip('S') in defined or re.fullmatch(r'[A-Z]\d+|\d+', a):
            continue
        if re.fullmatch(r'(WP|MS|D|M)\d*', a):
            continue
        seen.add(a)
        undefined.append(a)
    if undefined:
        issues.append(issue('INFO', 'acronyms', f'{len(undefined)} acronym(s) never spelled out: {", ".join(undefined[:15])}.',
                            'Spell each out at first use: evaluators come from neighbouring fields.'))


def check_links(doc, issues):
    if doc.links > 5:
        issues.append(issue('INFO', 'links', f'{doc.links} hyperlinks.',
                            'Evaluators are told to ignore links meant to extend the proposal: put what matters in the text.'))


def run_b1(path, months=None):
    doc = load(path)
    issues = []
    check_format(doc, issues)
    words, est = check_pages(doc, issues)
    check_leftovers(doc, issues)
    found, texts = check_structure(doc, issues, B1_SECTIONS)
    check_impact_numbers(texts, issues)
    m, why = detect_months(doc, months)
    defined, used = check_workplan(doc, issues, m)
    check_acronyms(doc, issues)
    check_links(doc, issues)
    share = {}
    for n, name, _ in B1_SECTIONS:
        if '.' not in n:
            share[f'{n} {name}'] = word_count(texts.get(n, ''))
    return {'part': 'B-1', 'file': path, 'template': TEMPLATE, 'words': words, 'pages': doc.pages,
            'pages_estimate': None if doc.pages else est, 'months': m, 'months_from': why,
            'sections_found': sorted(found), 'words_per_criterion': share,
            'weights': {f'{n} {name}': w for (n, name, _), w in zip([x for x in B1_SECTIONS if '.' not in x[0]], (50, 30, 20))},
            'ids': {k: sorted(v) for k, v in used.items()}, 'issues': issues}

# ---------------------------------------------------------------- B-2


B2_SECTIONS = [
    ('4', 'CV of the researcher', r'\bCV\b|curriculum'),
    ('5', 'Capacity of the participating organisations', r'capacity|participating organi'),
    ('6', 'Additional ethics information', r'ethic'),
    ('7', 'Additional information on security screening', r'security'),
    ('8', 'Environmental considerations (MSCA Green Charter)', r'green charter|environmental'),
]


def run_b2(path):
    doc = load(path)
    issues = []
    check_format(doc, issues)
    check_leftovers(doc, issues)
    found, texts = check_structure(doc, issues, B2_SECTIONS, aspects=False)
    cv = texts.get('4', '')
    if cv:
        bad = []
        for m in re.finditer(r'(?<![\d/.-])(\d{1,2}[./-](?:19|20)\d{2}(?![\d/])|' + MONTHS_RE[2:-2] + r'\.?\s+(?:19|20)\d{2}|(?:19|20)\d{2}\s?[–-]\s?((?:19|20)\d{2}|present|now|today)|\d{1,2}/\d{1,2}/\d{2}(?!\d))',
                             cv, re.I):
            bad.append(m.group(0))
        good = re.findall(r'\b\d{2}/\d{2}/\d{4}\b', cv)
        if bad:
            issues.append(issue('CHECK', '4 CV', f'{len(bad)} date(s) not in dd/mm/yyyy, e.g. {bad[0]}' +
                                (f' (and {len(set(bad)) - 1} more)' if len(set(bad)) > 1 else '') + '.',
                                'The template asks for full consecutive dates as dd/mm/yyyy, matching Part A.'))
        if not good:
            issues.append(issue('CHECK', '4 CV', 'No date in dd/mm/yyyy format found in the CV.', 'Experience and education need exact dates dd/mm/yyyy.'))
        if not re.search(r'ph\.?\s?d|doctora|viva|defen[cs]e', cv, re.I):
            issues.append(issue('MISSING', '4 CV', 'No PhD award (or viva) date found.', 'State the PhD award date, or the date of the successful viva.'))
        if re.search(r'impact factor|\bJIF\b|\bIF\s?[=:]', cv, re.I):
            issues.append(issue('CHECK', '4 CV', 'Journal Impact Factor mentioned.',
                                'The template asks for a short qualitative note on each output\'s significance, not the Journal Impact Factor.'))
        if not re.search(r'open access|zenodo|arxiv|biorxiv|hal\b|repositor|doi', cv, re.I):
            issues.append(issue('INFO', '4 CV', 'No sign that outputs are open access (no DOI/repository links).',
                                'Publications and outputs are expected to be open access.'))
    gc = texts.get('8', '')
    if gc and word_count(gc) > 330:
        issues.append(issue('CHECK', '8 Green Charter', f'{word_count(gc)} words: likely more than half a page.', 'The template sets max 1/2 page.'))
    if '8' in found and gc and not re.search(r'travel|train|energy|waste|digital|virtual|carbon|CO2|emission|recycl', gc, re.I):
        issues.append(issue('WARN', '8 Green Charter', 'No concrete action found (travel, energy, waste, virtual meetings…).',
                            'List concrete actions for a sustainable implementation.'))
    t5 = texts.get('5', '') + '\n' + '\n'.join(' '.join(r) for tb in doc.tables for r in tb)
    for m in re.finditer(r'\bPIC\b[^0-9]{0,20}(\d{6,12})', t5):
        if len(m.group(1)) != 9:
            issues.append(issue('CHECK', '5', f'PIC "{m.group(1)}" is not nine digits.', 'A PIC has nine digits.'))
    if re.search(r'global fellowship|\bGF\b', doc.text, re.I) and not re.search(r'letter of commitment|commitment letter', doc.text, re.I):
        issues.append(issue('MISSING', '9', 'Global Fellowship but no letter of commitment found.',
                            'GF needs the outgoing partner\'s letter: letterhead, dated after the call opened, precise role.'))
    return {'part': 'B-2', 'file': path, 'template': TEMPLATE, 'sections_found': sorted(found), 'issues': issues}

# ---------------------------------------------------------------- ESR


CRIT_RX = [('Excellence', r'excellence'), ('Impact', r'impact'), ('Implementation', r'implementation')]
STOP = set('''the a an and or of to in for on with is are was were be been by this that these those as at from it its not no
proposal project researcher host which their there than more less also well very some any only but into such clearly
sufficiently adequately described details detail provided convincing convincingly lack lacks lacking limited insufficient
insufficiently aspects aspect regarding concerning terms how what while however although whether presented proposed plan
addressed address addresses described describe generically generic detailed elaborated explained explanation demonstrated
missing unclear remains partially partly only should could would will given provide does sufficient enough properly'''.split())


ESR_JUNK = re.compile(r'Ares\(|^\d+\s*/\s*\d+$|^\d{6,}/|^page \d+ of \d+$', re.I)


def parse_esr(text):
    crits = {}
    cur = None
    mode = None
    for raw in text.splitlines():
        bullet = bool(re.match(r'^\s*[•\-*–·]', raw))
        line = raw.strip(' \t•-*–·')
        if not line:
            continue
        low = line.lower()
        hit = None
        if not bullet:
            for name, rx in CRIT_RX:
                if (low.startswith('criterion') and re.search(rx, low)) or re.match(
                        r'^(quality and efficiency of the )?' + rx + r'\b\s*[:\-–]?\s*(score\s*[:=]?\s*)?(\d([.,]\d+)?)?\s*(/\s*5)?\s*$', low):
                    hit = name
                    break
        if hit:
            cur = crits.setdefault(hit, {'score': None, 'strengths': [], 'weaknesses': []})
            mode = None
            m = re.search(r'(\d(?:[.,]\d+)?)\s*(?:/\s*5)?\s*$', line)
            if m and float(m.group(1).replace(',', '.')) <= 5:
                cur['score'] = float(m.group(1).replace(',', '.'))
            continue
        if re.match(r'^(scope of the proposal|operational capacity|overall comments|use of human embryonic|exceptional funding|ethics|evaluation result|form information)\b', low):
            cur, mode = None, None
            continue
        if cur is None:
            continue
        m = re.match(r'^score\s*[:=]?\s*(\d(?:[.,]\d+)?)', low)
        if m:
            cur['score'] = float(m.group(1).replace(',', '.'))
            continue
        if re.match(r'^strengths?\s*:?$', low):
            mode = 'strengths'
            continue
        if re.match(r'^(weakness(es)?|shortcomings?)\s*:?$', low):
            mode = 'weaknesses'
            continue
        if not mode or ESR_JUNK.search(line):
            continue
        if bullet or not cur[mode]:
            cur[mode].append(line)
        else:
            cur[mode][-1] += ' ' + line
    return crits


def _terms(s):
    return {w[:6] for w in re.findall(r'[a-z][a-z-]{3,}', s.lower()) if w not in STOP}


GENERIC = _terms(' '.join(n + ' ' + ' '.join(x[0] + ' ' + x[2] for x in ASPECTS.get(k, []))
                           for k, n, _ in B1_SECTIONS))
SECTION_OF = {'Excellence': ['1.1', '1.2', '1.3', '1.4'], 'Impact': ['2.1', '2.2', '2.3'], 'Implementation': ['3.1', '3.2']}


def run_esr(path, draft=None):
    if path.lower().endswith(('.pdf', '.docx')):
        crits = parse_esr(load(path).text)
    else:
        with open(path, encoding='utf-8', errors='replace') as f:
            crits = parse_esr(f.read())
    issues = []
    if not crits:
        issues.append(issue('CHECK', 'ESR', 'No criterion headings (Excellence / Impact / Implementation) found.',
                            'Paste the ESR text as shown in the portal, with the three criterion headings.'))
    total = None
    if crits and all(crits.get(c, {}).get('score') is not None for c in WEIGHTS):
        total = round(sum(crits[c]['score'] * w for c, w in WEIGHTS.items()) / 5 * 100, 1)
    texts = {}
    if draft:
        ddoc = load(draft)
        found = find_sections(ddoc, B1_SECTIONS)
        texts = section_text(ddoc, found, B1_SECTIONS)
    plan = []
    k = 0
    for name, _ in CRIT_RX:
        c = crits.get(name)
        if not c:
            continue
        for w in c['weaknesses']:
            k += 1
            item = {'id': f'W{k}', 'criterion': name, 'weakness': w, 'section': None, 'overlap': None}
            terms = _terms(w)
            best = None
            for num in SECTION_OF[name]:
                title = next(n for k, n, _ in B1_SECTIONS if k == num)
                asp = title + ' ' + ' '.join(a[0] + ' ' + a[2] for a in ASPECTS.get(num, []))
                score = len(terms & _terms(asp)) * 4
                if texts:
                    score += 3 * len(terms & _terms(texts.get(num, ''))) / max(1, len(terms))
                if best is None or score > best[0]:
                    best = (score, num)
            item['section'] = best[1] if best else SECTION_OF[name][0]
            if texts:
                st = _terms(texts.get(item['section'], ''))
                specific = (terms - GENERIC) or terms  # words like "impact" or "gender" are in every draft
                item['overlap'] = round(len(specific & st) / max(1, len(specific)), 2)
            plan.append(item)
    if draft:
        for it in plan:
            if it['overlap'] is not None and it['overlap'] < 0.25:
                issues.append(issue('CHECK', it['section'], f'{it["id"]} ({it["criterion"]}) seems unaddressed in {it["section"]}: "{snippet(it["weakness"], 80)}"',
                                    'Few of its key words appear there. Check by reading; this is a word match, not a judgment.'))
    return {'part': 'ESR', 'file': path, 'draft': draft, 'scores': {c: crits[c]['score'] for c in crits},
            'weighted_total_pct': total, 'weights': {k: int(v * 100) for k, v in WEIGHTS.items()},
            'strengths': {c: len(crits[c]['strengths']) for c in crits}, 'plan': plan, 'issues': issues}

# ---------------------------------------------------------------- output


ORDER = {'FORMAT': 0, 'MISSING': 1, 'CHECK': 2, 'WARN': 3, 'INFO': 4}


def render(res):
    out = [f"# MSCA PF check: Part {res['part']} — {res['file']}"]
    if res['part'] == 'B-1':
        pg = f"{res['pages']} pages" if res['pages'] else f"≈{res['pages_estimate']} pages (estimate)"
        out.append(f"{res['words']} words, {pg}, limit {PAGE_LIMIT}. Duration used: {res['months']} months ({res['months_from']}).")
        out.append('Words per criterion (weight): ' + ', '.join(
            f"{k} {v} ({res['weights'].get(k, '?')} %)" for k, v in res['words_per_criterion'].items()))
        ids = res['ids']
        out.append(f"IDs seen: {len(ids['WP'])} WP, {len(ids['D'])} deliverables, {len(ids['MS'])} milestones.")
    if res['part'] == 'ESR':
        sc = ', '.join(f'{c} {s}' for c, s in res['scores'].items())
        out.append(f"Scores: {sc or 'none found'}" + (f" → weighted {res['weighted_total_pct']} % (50/30/20)" if res['weighted_total_pct'] is not None else ''))
        out.append('')
        out.append('## Revision plan')
        for it in res['plan']:
            tail = f" — key words found there: {int(it['overlap'] * 100)} %" if it['overlap'] is not None else ''
            out.append(f"- [ ] {it['id']} {it['criterion']} → {it['section']}: {it['weakness']}{tail}")
    issues = sorted(res['issues'], key=lambda i: ORDER.get(i['level'], 9))
    out.append('')
    out.append(f"## Issues ({len(issues)})" if issues else '## Issues: none found by the checker')
    for i in issues:
        out.append(f"- **{i['level']}** [{i['where']}] {i['what']}" + (f" → {i['fix']}" if i['fix'] else ''))
    out.append('')
    out.append(f"Checked against {TEMPLATE}. A clean report is not an admissibility or eligibility verdict; "
               'the call documents and the portal decide.')
    return '\n'.join(out)


def guess(path):
    t = load(path).text
    return 'b2' if re.search(r'CV of the researcher|Capacity of the Participating|Green Charter', t, re.I) and \
        not re.search(r'1\.1\s', t) else 'b1'


def main(argv):
    if len(argv) < 2 or argv[0] not in ('b1', 'b2', 'esr', 'auto'):
        print(__doc__)
        return 2
    mode, path = argv[0], argv[1]
    as_json = '--json' in argv
    months = None
    if '--months' in argv:
        months = int(argv[argv.index('--months') + 1])
    draft = argv[argv.index('--draft') + 1] if '--draft' in argv else None
    if mode == 'auto':
        mode = guess(path)
    res = run_b1(path, months) if mode == 'b1' else run_b2(path) if mode == 'b2' else run_esr(path, draft)
    print(json.dumps(res, ensure_ascii=False, indent=1) if as_json else render(res))
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
