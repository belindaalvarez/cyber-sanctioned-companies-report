"""ENB-INV-2026-001 · check_figures.py

Reproduces from the dataset's CSV files counts, shares, intervals and dates that the report
ENB-INV-2026-001 draws from the census of cyber-sanctioned companies, checks each against the text
of the report, and writes the file of types and groups that Annex A of the report reproduces.

Usage:
    python3 -I check_figures.py <folder of the dataset's CSV files> <path of the Annex A file to write> <report .docx>

The folder is data/csv of the dataset: the sheets companies, events, persons, links, outside, frame,
lists, sources and readme. The identifier file (cyber-sanctioned-companies-v1.0-identifiers.csv) is
read from the folder above it, and the dataset's README.md from the folder above that.

The report is read from its Word file with python-docx: the text of every paragraph, in the body
and in table cells, with Word's non-breaking hyphen read as "-" and its optional hyphen dropped.
Some tables are also read cell by cell.

Annex A: the typing and grouping of the 136 companies are set out below, under "Types" and
"Groups". The script writes them to the Annex A file (columns company_id, type, group) and checks
that they agree with Table A.1 of the report.

Output: numbered sections, each headed by the chapter, section or table of the report whose figures
it reproduces. Each check states what is counted and from which sheet and columns, the figure, and
the phrases of the report that carry it. Every check is an assertion: the script stops at the first
one that fails. The output ends with the number of checks made.

The phrases are kept short and written beside the figure they carry, in each call of check(), so that
they can be updated when the wording of the report changes. A statement of the report that the
dataset does not bear out is entered in PENDING: its check is printed as DIFFERS, with the dataset's
figure beside the report's, and is not counted as passed; the run fails if the two come to agree, so
that the entry is then removed.

Dates are printed dd/mm/yyyy. Individuals appear only as their P- codes. Domains and addresses of
designated entities are printed only defanged, as the dataset writes them.

Requires Python 3.9 or later and python-docx.
"""

import csv, sys, re, statistics, collections as C, datetime as D
import docx
from docx.oxml.ns import qn

if len(sys.argv) != 4:
    sys.exit(__doc__)
CSV_DIR, ANNEX_A, REPORT = sys.argv[1:4]


# ================================================================ dataset
def load(name, folder=CSV_DIR):
    with open(f'{folder}/{name}.csv', encoding='utf-8', newline='') as f:
        return list(csv.DictReader(f))

co, ev, pe, li = load('companies'), load('events'), load('persons'), load('links')
out, fr, ls, so, rm = load('outside'), load('frame'), load('lists'), load('sources'), load('readme')
IDF = load('cyber-sanctioned-companies-v1.0-identifiers', f'{CSV_DIR}/..')
with open(f'{CSV_DIR}/../../README.md', encoding='utf-8') as f:
    README = f.read()
CO = {r['company_id']: r for r in co}
EV = {r['event_id']: r for r in ev}
PE = {r['person_code']: r for r in pe}
LI = {r['link_id']: r for r in li}
OUT = {r['entity_id']: r for r in out}
FR = {r['frame_id']: r for r in fr}
RM = {(r['section'], r['item']): r['description'] for r in rm}


# ================================================================ report
doc = docx.Document(REPORT)
_T, _NB, _SH = qn('w:t'), qn('w:noBreakHyphen'), qn('w:softHyphen')

def para_text(p):
    """Text of a w:p element: w:t text, non-breaking hyphens as '-', optional hyphens dropped."""
    return ''.join('-' if e.tag == _NB else ('' if e.tag == _SH else (e.text or '')) for e in p.iter(_T, _NB, _SH))

TEXT = '\n'.join(para_text(p) for p in doc.element.body.iter(qn('w:p')))

def cell_text(cell):
    return '\n'.join(para_text(p) for p in cell._tc.iter(qn('w:p')))

def table(*head):
    """The rows (lists of cell texts) of the one table whose first header cells are those given."""
    found = [t for t in doc.tables if [cell_text(c) for c in t.rows[0].cells][:len(head)] == list(head)]
    assert len(found) == 1, ('table not found once in the report', head)
    return [[cell_text(c) for c in r.cells] for r in found[0].rows]


# ================================================================ helpers
iso = D.date.fromisoformat
def ddmm(s):
    """ISO date to dd/mm/yyyy."""
    return iso(s).strftime('%d/%m/%Y')
def dmy(s):
    """dd/mm/yyyy to an ISO date."""
    return D.datetime.strptime(s, '%d/%m/%Y').date().isoformat()
def days(a, b):
    """Calendar days from date a to date b (ISO strings)."""
    return (iso(b) - iso(a)).days
def rng(a, b):
    return ['C-%03d' % i for i in range(a, b + 1)]
def ids(s):
    return re.findall(r'C-\d{3}', s)
def year(c):
    return CO[c]['date_first_designated'][:4]
def govs(c):
    return CO[c]['designating_governments']
def gov_set(c):
    return set(govs(c).split('; '))

CUT = '2026-10-04'                                        # data cut-off
WORDS = {1: 'one', 2: 'two', 3: 'three', 4: 'four', 5: 'five', 6: 'six', 7: 'seven', 8: 'eight', 9: 'nine', 10: 'ten'}

N = 0
NDIFF = 0
# Statements of the report that the dataset does not bear out at this version. A check named here is not asserted:
# the output prints the figure from the dataset beside the report's, and the run fails if the two have come to agree,
# so that the entry is then removed and the check asserted.
PENDING = {}

def show(v):
    if isinstance(v, bool): return 'yes' if v else 'no'
    if isinstance(v, (list, tuple)): return ', '.join(show(x) for x in v) if v else 'none'
    if isinstance(v, set): return ', '.join(sorted(show(x) for x in v)) if v else 'none'
    if isinstance(v, dict): return '; '.join(f'{k} {show(x)}' for k, x in v.items())
    return str(v)

NON_US_EMAIL = {'X-06': 2}  # Table D.5: e-mail addresses in contact_details that come from the UK and EU entries

def check(what, value, expected, *phrases, pending=None):
    """Assert that the figure computed from the dataset equals the one the report gives, and that
    each phrase carrying it is in the report."""
    global N, NDIFF
    for p in phrases:
        assert p in TEXT, ('phrase not in the report', what, p)
    if pending:
        assert pending in PENDING and value != expected, ('the report and the dataset now agree; remove from PENDING', pending)
        NDIFF += 1
        print(f'   --  DIFFERS: {what}: dataset {show(value)}; report {show(expected)}')
        print(f'       {PENDING[pending]}')
        if phrases: print('       report: ' + ' | '.join(f'“{p}”' for p in phrases))
        return
    assert value == expected, ('figure differs', what, value, expected)
    N += 1
    print(f'  {N:3d}. {what}: {show(expected)}')
    if phrases:
        print('       report: ' + ' | '.join(f'“{p}”' for p in phrases))

def has(row_text, *needles, what=''):
    """Assert that each needle is in the cell text given (a dataset cell, not the report)."""
    for n in needles:
        assert n in row_text, ('not in the dataset cell', what, n)
    return True

def note(*a):
    print('       ' + ' '.join(str(x) for x in a))

def head(n, title):
    print(f'\n=== {n}. {title}')


# ================================================================ types (Annex A; Annex D.2)
# Key, name in the Annex A file and Table A.1, name in Table 4.1.
TYPES = [('state', 'State-linked', 'State-linked contractors and institutes'),
         ('procurement', 'Procurement intermediary', 'Procurement intermediaries for state-linked suppliers'),
         ('cybercrime', 'Cybercrime', 'Cybercrime groups and their businesses'),
         ('finance', 'Exchange, payment', 'Crypto exchanges and payment services'),
         ('infrastructure', 'Hosting, network', 'Hosting and network infrastructure'),
         ('spyware', 'Spyware, exploits', 'Commercial spyware and exploit brokers'),
         ('scam', 'Tied to scam compounds', 'Companies tied to scam compounds'),
         ('financier', 'Financier’s network', 'Business network of an influence-operation financier'),
         ('influence', 'Influence operation', 'Influence-operation outlets and their funders')]
SHORT = {k: s for k, s, _ in TYPES}
LONG = {k: l for k, _, l in TYPES}
SUPPLIER = ['finance', 'infrastructure', 'spyware', 'scam']   # the supplier types of section 2.7
TYPE = {}
def put(t, cs):
    for c in cs:
        assert c not in TYPE, c
        TYPE[c] = t
put('state', rng(1, 3) + ['C-006', 'C-008', 'C-009', 'C-010', 'C-013', 'C-016', 'C-020', 'C-036', 'C-041', 'C-044', 'C-045',
                         'C-046', 'C-052', 'C-066', 'C-067', 'C-076', 'C-084', 'C-086', 'C-087', 'C-090', 'C-115', 'C-143'])
put('procurement', ['C-014', 'C-015', 'C-037', 'C-038', 'C-042', 'C-043', 'C-063'])
put('spyware', rng(71, 75) + ['C-080'] + rng(116, 118))            # developing, selling or trading in spyware or exploits
put('influence', ['C-004', 'C-005', 'C-007', 'C-017', 'C-018', 'C-019', 'C-047', 'C-048', 'C-049', 'C-050', 'C-051', 'C-055', 'C-062', 'C-085'])
put('financier', rng(21, 23) + rng(31, 35) + ['C-039', 'C-040', 'C-053', 'C-054', 'C-056'])
put('cybercrime', ['C-024'] + rng(26, 30) + ['C-082', 'C-083'] + rng(77, 79))   # C-077 to C-079: the businesses of P-135 (Annex D.2)
put('finance', ['C-057', 'C-059', 'C-060', 'C-061', 'C-064', 'C-081', 'C-091', 'C-097', 'C-098', 'C-100', 'C-102'])
put('infrastructure', ['C-088', 'C-089', 'C-092'] + rng(93, 96) + rng(108, 114))
put('scam', rng(68, 70) + rng(103, 107) + rng(119, 142))
assert sorted(TYPE) == sorted(CO), 'every company typed once'


# ================================================================ groups (Annex A; Annex D.2)
# The group of a company is the group label of the events that name it. Five events cover several groups
# (E-004, E-012, E-031, E-035, E-133); a company first designated in one of them takes the group to which it
# belongs within that event.
G_P006 = 'P-006 sanctions-evasion network (Sudan, Hong Kong, Thailand)'
G_TECH = 'technology-sector companies supporting the Russian intelligence services'
G_CAM1 = 'Cambodian scam-compound network (Bavet and Sihanoukville)'
G_CAM2 = 'Cambodian scam-compound network (Crown Resorts and associates)'
G_DKBA = 'Democratic Karen Benevolent Army scam-compound network'
GROUP = {}
def grp(g, cs):
    for c in cs:
        assert c not in GROUP, c
        GROUP[c] = g
grp('ANO PO KSI', ['C-001']); grp('Special Technology Center', ['C-002']); grp('ZORSecurity', ['C-003'])
grp('Internet Research Agency', ['C-004', 'C-005', 'C-007', 'C-017', 'C-018', 'C-019', 'C-049', 'C-050'])
grp('ITSec Team', ['C-006']); grp('Mabna Institute', ['C-008'])
grp('Digital Security group (ERPScan, Embedi)', ['C-009']); grp('Kvant', ['C-013'])
grp('Divetechnoservices evasion network', ['C-010', 'C-014', 'C-015'])
grp('Chosun Expo', ['C-016']); grp('Emennet Pasargad', ['C-020'])
grp('P-006 front companies (aircraft and yacht)', rng(21, 23))
grp('Evil Corp', ['C-024'] + rng(26, 30) + ['C-082', 'C-083'])
grp(G_P006, rng(31, 35) + ['C-053', 'C-054', 'C-056'])
grp('Huaying Haitai', ['C-036'])
grp('Optima Freight companies', ['C-037', 'C-038', 'C-042', 'C-043', 'C-063'])
grp('P-006 CAR network', ['C-039', 'C-040']); grp('Okeanos', ['C-041']); grp('TsNIIKhM', ['C-044'])
grp(G_TECH, ['C-045', 'C-046', 'C-052']); grp('InfoRos', ['C-047', 'C-048']); grp('Newsfront', ['C-051'])
grp('Foundation for National Values Protection', ['C-055']); grp('SUEX', ['C-057'])
grp('Chatex network', rng(59, 61)); grp('United World International', ['C-062'])
grp('Garantex', ['C-064', 'C-091', 'C-097', 'C-098', 'C-100', 'C-102'])
grp('Najee Technology and Afkar System', ['C-066', 'C-067'])
grp(G_CAM1, rng(68, 70) + rng(103, 105))
grp('Intellexa Consortium', rng(71, 75) + ['C-080'])
grp('Wuhan Xiaoruizhi', ['C-076']); grp('911 S5 network', rng(77, 79)); grp('Cryptex', ['C-081'])
grp('Sichuan Silence', ['C-084']); grp('Center for Geopolitical Expertise', ['C-085'])
grp('Integrity Technology Group', ['C-086']); grp('Sichuan Juxinhe', ['C-087'])
grp('Zservers', ['C-088', 'C-089']); grp('Shanghai Heiying', ['C-090']); grp('Funnull', ['C-092'])
grp('Aeza Group', rng(93, 96) + ['C-109', 'C-110', 'C-114'])
grp(G_DKBA, ['C-106', 'C-107'])
grp('Media Land', ['C-108'] + rng(111, 113)); grp('Anxun', ['C-115'])
grp('Operation Zero network', rng(116, 118)); grp(G_CAM2, rng(119, 142)); grp('Impuls', ['C-143'])
assert sorted(GROUP) == sorted(CO), 'every company in one group'
GROUPS = sorted(set(GROUP.values()))

def label_groups(label):
    """The groups an events-sheet group label covers."""
    s = label
    for p in ('several groups: ', 'E.O. 13757 Annex entities: '):
        if s.startswith(p): s = s[len(p):]
    parts = [x.strip() for x in re.split(r'; (?![^()]*\))', s)]
    res = []
    for x in parts:
        if x.startswith('Garantex ('): x = 'Garantex'       # E-125: "Garantex (successor Grinex; A7 and A7A5 network)"
        full = [g for g in GROUPS if g == x or g.startswith(x + ' (')]
        res.append(full[0] if len(full) == 1 else x)
    return res

def members(g):
    return sorted(c for c in CO if GROUP[c] == g)

def period(c):
    y = year(c)
    return 'up to 2020' if y <= '2020' else ('2021-2023' if y <= '2023' else '2024-2026')
PERIODS = ['up to 2020', '2021-2023', '2024-2026']


# ================================================================ first cyber designations
# A company's cyber designations: the frame sheet's US-CYB rows "in dataset" that are not removals
# (columns programme, coverage, title_as_printed, companies), and the events sheet's designations
# under E.O. 13694 by US Treasury or under the UK Cyber regime, Regulation (EU) 2019/796 or Australia's
# subregulation 6A(2) (columns event_type, government, legal_authority, companies_named).
cyb = C.defaultdict(list)
for r in fr:
    if r['programme'] == 'US-CYB' and r['coverage'] == 'in dataset' and 'removal' not in r['title_as_printed'].lower():
        for c in ids(r['companies']): cyb[c].append(r['date'])
name2id = {CO[c]['name_as_listed'].upper(): c for c in CO}
for e in ev:
    la = e['legal_authority']
    us_cyber = e['government'].startswith('US Treasury') and '13694' in la
    other_cyber = not e['government'].startswith('US') and ('Cyber (Sanctions)' in la or '2019/796' in la or '6A(2)' in la)
    if e['event_type'] == 'designation' and (us_cyber or other_cyber):
        for n in e['companies_named'].split('; '):
            c = name2id.get(n.strip().upper())
            if c: cyb[c].append(e['date'])
first_cyber = {c: min(v) for c, v in cyb.items()}

def per_end(dt):
    """Year in which the 12-month period ending 04/10 that contains the date ends."""
    x = iso(dt)
    return x.year if (x.month, x.day) <= (10, 4) else x.year + 1

def periods_hit(kind, ends):
    """12-month periods ending 04/10 of the years given in which a company of the kind was first designated
    and held a cyber designation by the end of the period."""
    hit = []
    for y in ends:
        a, b = f'{y - 1}-10-05', f'{y}-10-04'
        if any(kind(c) and a <= CO[c]['date_first_designated'] <= b and c in first_cyber and first_cyber[c] <= b for c in CO):
            hit.append(y)
    return hit

def years_hit(kind, y0, y1, extra=()):
    """Calendar years y0 to y1 in which a company of the kind was first designated and held a cyber
    designation by the end of the year."""
    hit = set(extra)
    for c in CO:
        if kind(c) and c in first_cyber and first_cyber[c] <= f'{year(c)}-12-31':
            hit.add(int(year(c)))
    return [y for y in range(y0, y1 + 1) if y in hit]


# ================================================================ 1
head(1, 'The census and its sheets (section 1.3; section 2.1; Annex C.4; Annex D.1; Annex D.7; dataset README)')
check('Companies (companies sheet, rows)', len(co), 136,
      'designated 136 companies under their cyber-sanctions programmes', 'The census holds 136 companies', 'The 136 companies designated under US, UK, EU and Australian cyber-sanctions programmes')
check('Records of government actions (events sheet, rows)', len(ev), 159, 'The census holds 136 companies and 159 events')
check('Individuals (persons sheet, rows)', len(pe), 221, '221 individuals identified by person code only')
check('Links (links sheet, rows)', len(li), 76, 'and 76 links between the companies', 'links sheet has 76 links that tie companies of the census')
check('Entries outside the census (outside sheet, rows)', len(out), 19,
      'Nineteen US cyber-programme entity entries meet none of the three tests', 'Nineteen US cyber-programme entity entries meet none of these tests and are not counted')
check('Frame sheet, rows', len(fr), 78, 'The dataset’s frame sheet lists these 78 US actions, one per row', 'The census therefore also starts from 78 US actions')
check('Companies removed by OFAC from the SDN List (companies sheet, column date_delisted)', len([c for c in CO if CO[c]['date_delisted']]), 7,
      'records seven companies that OFAC has since removed from the SDN List (section 2.1)')
check('Dated list versions (sources sheet, column source_id)', [r['source_id'] for r in so], ['S-0%d' % i for i in range(1, 9)], 'S-01 to S-08')
check('Ids shared by the companies and outside sheets', set(CO) & set(OUT), set())
SEVEN = ['C-011', 'C-012', 'C-025', 'C-058', 'C-065', 'C-099', 'C-101']
TWELVE = ['X-%02d' % i for i in range(1, 13)]
check('Outside sheet, column entity_id: the seven C- numbers and X-01 to X-12', sorted(OUT), SEVEN + TWELVE,
      '(C-011, C-012, C-025, C-058, C-065, C-099, C-101). The other twelve are numbered X-01 to X-12',
      'Seven have C- numbers that the companies sheet leaves unused (C-011, C-012, C-025, C-058, C-065, C-099, C-101)')
check('X-01 to X-12 numbered in order of first designation, then by name (outside sheet, columns date_first_designated and name_as_listed)',
      sorted(TWELVE, key=lambda x: (OUT[x]['date_first_designated'], OUT[x]['name_as_listed'])), TWELVE, 'The other twelve are numbered X-01 to X-12 in order of first designation, then by name')
first_cited = {}
for e in sorted(ev, key=lambda r: (r['date'], r['event_id'])):
    for x in re.findall(r'C-\d{3}|X-\d{2}', e['summary']):
        if x in OUT: first_cited.setdefault(x, e['event_id'])
check('Outside entities named in events-sheet summaries (column summary)', len(first_cited), 14,
      'Fourteen of the nineteen were designated in actions concerning groups of the census')
check('Outside entities named in no events-sheet summary', sorted(set(OUT) - set(first_cited)), ['X-08', 'X-09', 'X-10', 'X-11', 'X-12'],
      'Blender[.]io, Tornado Cash, Genesis Market, Sinbad and First VPN Service, were designated in')
five_rows = {x: [f['frame_id'] for f in fr if re.search(rf'\({x}[;)]', f['notes'])] for x in ['X-08', 'X-09', 'X-10', 'X-11', 'X-12']}
check('Frame rows that add the five (column notes), all with coverage "no company designated"',
      all(FR[f]['coverage'] == 'no company designated' for v in five_rows.values() for f in v) and all(five_rows.values()), True)
check('E-017 summary: outside entities named', re.findall(r'X-\d{2}', EV['E-017']['summary']), ['X-01'])
check('E-035 summary: outside entities named', sorted(set(re.findall(r'X-\d{2}', EV['E-035']['summary']))), ['X-02', 'X-03', 'X-04', 'X-05', 'X-06', 'X-07'])
check('Events whose summary names SouthFront (X-06)', sorted(e for e in EV if 'SouthFront (X-06)' in EV[e]['summary']), ['E-035', 'E-062', 'E-064', 'E-111'])
for e in ['E-062', 'E-064', 'E-111']:
    check(f'{e} is the first events row of its action (columns date and government)',
          min(x['event_id'] for x in ev if (x['date'], x['government']) == (EV[e]['date'], EV[e]['government'])), e)
check('Identifier file, rows', len(IDF), 387, 'The dataset is published with a file of 387 identifiers')
check('Identifier file, kinds of identifier (column identifier_type)', len({r['identifier_type'] for r in IDF}), 10, 'the type of identifier (one of ten')
check('Identifier file: rows holding an e-mail address or a telephone number (columns identifier_type and value)',
      [r['identifier_id'] for r in IDF if re.fullmatch(r'[^@\s/]+@[^@\s/]+', r['value']) or r['identifier_type'] not in
       ('ipv4_block', 'ipv6_block', 'registration_number', 'domain', 'url', 'actor_operation_or_malware_name', 'ripe_organisation',
        'ripe_maintainer', 'ripe_role', 'autonomous_system')], [],
      'The file holds no telephone numbers, e-mail addresses')
check('Identifier file: rows with more than one source (column source_url)', [r['identifier_id'] for r in IDF if ';' in r['source_url']], [])
check('Identifier file: X- entries of the outside sheet with a row (column company_or_link_id)',
      sorted({r['company_or_link_id'] for r in IDF if r['company_or_link_id'].startswith('X-')}),
      ['X-01', 'X-04', 'X-05', 'X-06', 'X-07', 'X-08', 'X-09', 'X-10', 'X-11', 'X-12'])
check('Identifier file: every id named is a company, an outside-sheet entry or a link (column company_or_link_id)',
      all(x in CO or x in OUT or x in LI for r in IDF for x in r['company_or_link_id'].split('; ')), True)
check('README: rows of the sheets as its table gives them',
      [f'| `{s}` |' in README and f'| {n} |' in README.split(f'| `{s}` |')[1].split('\n')[0] for s, n in
       (('companies', len(co)), ('outside', len(out)), ('events', len(ev)), ('persons', len(pe)), ('links', len(li)), ('frame', len(fr)), ('lists', len(ls)), ('sources', len(so)))],
      [True] * 8)
check('README: identifiers listed', f'lists {len(IDF)} identifiers' in README, True)
m12 = re.search(r'Twelve individuals counted in people_named_count have no row: (.*?)\.', RM[('about', 'individuals')])
pairs12 = [(int({'one': 1, 'two': 2, 'three': 3}[w]), e) for w, e in re.findall(r'(one|two|three) at (E-\d{3})', m12.group(1))]
for n, e in pairs12:
    assert int(EV[e]['people_named_count']) - len(set(re.findall(r'P-\d{3}', EV[e]['summary']))) >= n, (e, n)
check('Individuals counted on the events sheet without a code (readme sheet, "individuals"; each within the event’s '
      'people_named_count less the P- codes its summary names)', sum(n for n, _ in pairs12), 12,
      'Twelve further individuals are counted on the events sheet without a code')
note('by event:', ', '.join(f'{e} {n}' for n, e in pairs12))


# ================================================================ 2
head(2, 'The US cyber-programme list: lists sheet, row 1 (section 2.1; Table D.3, Assumption 1)')
L1 = ls[0]
check('Lists sheet, rows 1 to 4, column companies_total: entity entries on the four cyber lists',
      [r['companies_total'] for r in ls[:4]], ['145', '14', '11', '3'],
      '122 of the US programme’s 145 entity entries, 11 of the UK regime’s 14, eight of the EU regime’s 11 and all three of Australia’s', 'OFAC’s search by programme (145 entries)', 'give the same counts of entity entries as those readings, 14 and 3', '(11 entity entries)')
# The 122: companies whose programmes column holds US-CYB and that have no date_delisted. The programmes column
# keeps a programme from which a company was later removed (readme sheet, companies/programmes).
us_cyb_all = [c for c in CO if 'US-CYB' in CO[c]['programmes'].split('; ')]
us_cyb_listed = [c for c in us_cyb_all if not CO[c]['date_delisted']]
check('Companies of the census among the US entries: programmes holds US-CYB, date_delisted empty (companies sheet)',
      len(us_cyb_listed), 122, '122 of them among its cyber programme’s 145 entity entries', 'The census counts as companies 122 of the US programme’s 145 entity entries')
check('Lists sheet, row 1, column notes: 122 included, 23 excluded',
      'Of the 145, 122 are included as companies' in L1['notes'] and 'The 23 excluded' in L1['notes'], True)
# The 23 excluded: the 18 outside entities with US-CYB and no date_delisted (all but Tornado Cash, X-09), and five
# entries the frame sheet records in its notes: two state organs (F-02), the Iranian ministry (F-31), an armed group
# (F-71) and a sole proprietorship (F-24).
out_listed = [x for x in OUT if 'US-CYB' in OUT[x]['programmes'] and not OUT[x]['date_delisted']]
check('Outside-sheet entries still on the US list: programmes holds US-CYB, date_delisted empty (outside sheet)', len(out_listed), 18)
check('Outside-sheet entry removed from the US list (column date_delisted)', [(x, ddmm(OUT[x]['date_delisted'])) for x in OUT if OUT[x]['date_delisted']],
      [('X-09', '21/03/2025')], 'OFAC had deleted the nineteenth, Tornado Cash’s, on 21/03/2025')
FIVE = {'F-02': ['Federal Security Service', 'Main Intelligence Directorate'], 'F-31': ['Iranian Ministry of Intelligence and Security'],
        'F-71': ['Democratic Karen Benevolent Army'], 'F-24': ['sole proprietorship']}
for f, names in FIVE.items():
    has(FR[f]['notes'], *names, what=f)
check('Other entity entries named in the frame sheet’s notes (F-02, F-24, F-31, F-71)', sum(len(v) for v in FIVE.values()), 5)
note('two state organs (F-02), a sole proprietorship (F-24), the Iranian Ministry of Intelligence and Security (F-31) and an armed group (F-71)')
check('Entity entries on the US list: 122 companies, 18 outside-sheet entries and five others',
      len(us_cyb_listed) + len(out_listed) + 5, int(L1['companies_total']), 'of the US programme’s 145 entity entries',
      'The US programme’s other 23 entity entries are three state bodies, an armed group, a sole proprietorship and 18 of the nineteen entries of the outside sheet')
us_any = [c for c in CO if 'US' in gov_set(c)]
check('Companies designated by the US (companies sheet, column designating_governments)', len(us_any), 132, 'The US has designated 132 of the 136 companies')
ten = sorted(set(us_any) - set(us_cyb_listed))
check('Of the 132, not among the 122', len(ten), 10, 'Of the other ten, OFAC removed seven from the SDN List')
removed = sorted(c for c in ten if CO[c]['date_delisted'])
check('Of the ten, removed by OFAC (column date_delisted), by date',
      {ddmm(d): len([c for c in removed if CO[c]['date_delisted'] == d]) for d in sorted({CO[c]['date_delisted'] for c in removed})},
      {'13/12/2019': 3, '13/03/2026': 4}, 'three on 13/12/2019 (E-025) and four on 13/03/2026 (E-144)')
check('Removal events of those dates (events sheet, event_type delisting)',
      [(e['event_id'], ddmm(e['date'])) for e in ev if e['event_id'] in ('E-025', 'E-144')], [('E-025', '13/12/2019'), ('E-144', '13/03/2026')])
check('E-025 and E-144 summaries name the seven', sorted(set(ids(EV['E-025']['summary'] + EV['E-144']['summary'])) & set(removed)), removed)
other_only = sorted(c for c in ten if not CO[c]['date_delisted'])
check('Of the ten, designated by the US under other programmes only (programmes without US-CYB)', other_only, ['C-016', 'C-020', 'C-044'],
      'It designated the remaining three, Chosun Expo, Emennet Pasargad and TsNIIKhM, only under other programmes', '(C-016, C-020, C-044; companies sheet')
check('The three designated by the US under other programmes only are of the state-linked type (Annex A)', [TYPE[c] for c in other_only], ['state'] * 3, 'It designated the remaining three, Chosun Expo, Emennet Pasargad and TsNIIKhM, only under other programmes')
note('US programmes of the three:', '; '.join(f"{c} {', '.join(p for p in CO[c]['programmes'].split('; ') if p.startswith('US-'))}" for c in other_only))
held = lambda prog: [c for c in CO if prog in CO[c]['programmes'].split('; ') and not (c == 'C-062' and prog == 'GB-CYB')]
check('Lists sheet, row 2: companies included (programmes holding GB-CYB, less C-062, removed on 05/07/2022)', len(held('GB-CYB')), 11, '11 of the UK regime’s 14')
check('Lists sheet, row 2, column notes', 'Eleven of the 14 are included as companies' in ls[1]['notes'], True)
check('Lists sheet, row 3: companies included (programmes holding EU-CYB)', len(held('EU-CYB')), 8, 'eight of the EU regime’s 11')
check('Lists sheet, row 4: companies included (programmes holding AU-CYB)', len(held('AU-CYB')), 3, 'all three of Australia’s (lists sheet, rows 1 to 4)')
check('Lists sheet, row 4, column notes', 'All three entities are included as companies' in ls[3]['notes'], True)
check('The census’s companies outside the US programme’s entries: removed by OFAC, US designation under other programmes only, not designated by the US; and their total',
      (len(removed), len(other_only), len(CO) - len(us_any), len(CO) - len(us_cyb_listed)), (7, 3, 4, 14),
      'The other 14 of the census’s 136 companies are not among those 145 entries (Annex D.1)', 'Seven of them OFAC removed from the SDN List. Three are designated by the US under other programmes only, and the US has not designated the other four')
check('Lists sheet, row 3, column notes', 'Eight of the eleven are included as companies' in ls[2]['notes'], True)


# ================================================================ 3
head(3, 'The nineteen entries outside the census, and what changes if they are counted (section 2.1; Annex D.1)')
# Types and groups the seven C- entries would take (Table D.5, column "Type it would take"; their group labels).
OUT_TYPE = {'C-011': 'state', 'C-012': 'state', 'C-025': 'cybercrime', 'C-058': 'finance', 'C-065': 'cybercrime', 'C-099': 'finance', 'C-101': 'finance',
            'X-01': 'influence', 'X-02': 'influence', 'X-03': 'influence', 'X-04': 'influence', 'X-05': 'influence', 'X-06': 'influence', 'X-07': 'influence',
            'X-08': 'finance', 'X-09': 'finance', 'X-10': 'cybercrime', 'X-11': 'finance', 'X-12': 'infrastructure'}
OUT_GROUP = {'C-011': 'Digital Security group (ERPScan, Embedi)', 'C-012': 'Digital Security group (ERPScan, Embedi)', 'C-025': 'Evil Corp',
             'C-058': 'Chatex network', 'C-065': 'Garantex', 'C-099': 'Garantex', 'C-101': 'Garantex'}
in_labels = [g for g in GROUPS if any(n.lower() in g.lower() for n in ('Evil Corp', 'Chatex', 'ERPScan', 'Embedi', 'Hydra', 'Exved', 'InDeFi',
                                                                          'USA Really', 'AFRIC', 'Anticrisis', 'SouthFront', 'Secondeye', 'Fresh Air', 'OxyTech',
                                                                          'Blender', 'Tornado', 'Genesis', 'Sinbad', 'First VPN'))]
check('Groups of the census whose label carries the name of an outside-sheet entity', in_labels,
      ['Chatex network', 'Digital Security group (ERPScan, Embedi)', 'Evil Corp'])
check('Companies of the Evil Corp group', len(members('Evil Corp')), 8, 'whose group holds eight companies of the census')
check('"Hydra Market" among the groups of the census', 'Hydra Market' in GROUPS, False)
check('Hydra Market (C-065): offerings named in its row (outside sheet, column summary)', 'ransomware-as-a-service, hacking services and software, stolen personal information and illicit drugs' in OUT['C-065']['summary'], True,
      'whose offerings included ransomware-as-a-service')
ALLT = dict(TYPE); ALLT.update({x: OUT_TYPE[x] for x in SEVEN})
ALLG = dict(GROUP); ALLG.update(OUT_GROUP)
ALLY = {c: year(c) for c in CO}; ALLY.update({x: OUT[x]['date_first_designated'][:4] for x in OUT})
per_of = lambda c: 'up to 2020' if ALLY[c] <= '2020' else ('2021-2023' if ALLY[c] <= '2023' else '2024-2026')
sl_alt = [c for c in ALLT if ALLT[c] == 'state']
two_gov, b3 = {'C-016', 'C-076', 'C-143'}, {'C-036', 'C-115'}     # section 3.2: B1 and coordinated B2; B3
advisory = {'C-044', 'C-066', 'C-067', 'C-086', 'C-087'}          # section 3.2: named in joint advisories
alt_gov = lambda c: govs(c) if c in CO else OUT[c]['designating_governments']
check('With the seven C- entries: state-linked companies; of them, tie stated by no second government’s designation or joint advisory',
      (len(sl_alt), len([c for c in sl_alt if c not in two_gov | advisory])), (27, 19),
      'state-linked contractors and institutes would hold 27 companies instead of 25. For 19 of the 27')
check('C-011 and C-012 designated by the US alone (outside sheet, column designating_governments)', [alt_gov(c) for c in ('C-011', 'C-012')], ['US', 'US'])
def grp_count(T, G, P, keys, p):
    g = {G[c] for c in keys if P(c) == p}
    s = {G[c] for c in keys if P(c) == p and T[c] in SUPPLIER}
    return f'{len(s)} of {len(g)}'
seven_keys = list(CO) + SEVEN
check('With the seven C- entries: supplier types by group, by period (Table 4.1 rule)',
      [grp_count(ALLT, ALLG, per_of, seven_keys, p) for p in PERIODS], ['0 of 19', '4 of 13', '11 of 21'],
      'The 13 groups of 2021–2023 would then stay 13, supplier types would remain in four of them', 'no count by group in Table 4.1 would change')
# With all nineteen, typed as Table D.5 gives: years in which the US cyber programme designated an entity of a supplier
# type (first US-CYB designation: the frame sheet for companies; the outside sheet's date_first_designated, all US-CYB).
us_cyb_first = {}
for r in fr:
    if r['programme'] == 'US-CYB' and r['coverage'] == 'in dataset' and 'removal' not in r['title_as_printed'].lower():
        for c in ids(r['companies']): us_cyb_first[c] = min(us_cyb_first.get(c, '9999'), r['date'])
for x in OUT: us_cyb_first[x] = OUT[x]['date_first_designated']
ALLT19 = dict(TYPE); ALLT19.update(OUT_TYPE)
yrs_sup = sorted({int(us_cyb_first[c][:4]) for c in ALLT19 if ALLT19[c] in SUPPLIER and c in us_cyb_first})
check('With all nineteen: years 2021 to 2026 with a US cyber designation of a supplier-type entity',
      [y for y in range(2021, 2027) if y in yrs_sup], list(range(2021, 2027)),
      'would then have designated a supplier in every year from 2021 to 2026')
is_hx = lambda c: TYPE.get(c) in ('finance', 'infrastructure')
out_hx = [x for x in OUT if OUT_TYPE[x] in ('finance', 'infrastructure')]
yrs_out_hx = sorted({int(OUT[x]['date_first_designated'][:4]) for x in out_hx})
check('Hosting, exchange and payment types, calendar years 2022–2025: census alone; with the entries of Table D.5',
      (len(years_hit(is_hx, 2022, 2025)), len(years_hit(is_hx, 2022, 2025, extra=yrs_out_hx))), (2, 4),
      'would become four of the four years 2022–2025 instead of two, 2024 and 2025 (section 11.1)')
note('years of first designation of the outside entries typed as exchanges, payment services or network infrastructure:', ', '.join(map(str, yrs_out_hx)))
check('Frame rows of Blender[.]io, Tornado Cash, Sinbad and First VPN Service (frame sheet, column date)',
      {f: ddmm(FR[f]['date']) for f in ('F-28', 'F-29', 'F-41', 'F-77')}, {'F-28': '06/05/2022', 'F-29': '08/08/2022', 'F-41': '29/11/2023', 'F-77': '13/07/2026'},
      'F-28, 06/05/2022', 'F-29, 08/08/2022', 'F-41, 29/11/2023', 'F-77, 13/07/2026')
check('Mixers of Table D.5 and their years (outside sheet, date_first_designated)',
      [(x, OUT[x]['date_first_designated'][:4]) for x in ('X-08', 'X-09', 'X-11')], [('X-08', '2022'), ('X-09', '2022'), ('X-11', '2023')],
      'The mixers were designated under the US cyber programme in 2022 and 2023')
check('First VPN Service (X-12): first designated (outside sheet)', ddmm(OUT['X-12']['date_first_designated']), '13/07/2026',
      'On 13/07/2026 the US also designated First VPN Service')
check('Evil Corp (C-025) and Hydra Market (C-065): the rows cite Treasury’s releases sm845 and jy0701 (outside sheet, columns summary, official_notice_link and other_sources)',
      ['sm845' in ' '.join(OUT['C-025'][k] for k in ('summary', 'official_notice_link', 'other_sources')),
       'jy0701' in ' '.join(OUT['C-065'][k] for k in ('summary', 'official_notice_link', 'other_sources'))], [True, True],
      'press-releases/sm845', 'press-releases/jy0701')


# ================================================================ 4
head(4, 'Types and groups (section 2.7; Part 1; Annex A, Table A.1; Annex D.2)')
check('Groups of the census', len(GROUPS), 47, 'The census has 47 groups, 26 of them a single company of the census.')
check('Groups holding one company of the census (Table A.1, column Group)', sum(1 for g in GROUPS if list(GROUP.values()).count(g) == 1), 26,
      'The census has 47 groups, 26 of them a single company of the census.')
labels = set(g for e in ev for g in label_groups(e['group']))
check('Groups whose name is the label, or a part of the label, of an event (events sheet, column group)', set(GROUPS) <= labels, True)
named_in = C.defaultdict(set)
for e in ev:
    for c in set(ids(e['summary'])) | {name2id[n.strip().upper()] for n in e['companies_named'].split('; ') if n.strip().upper() in name2id}:
        named_in[c].add(e['event_id'])
check('Companies whose group is among the groups of an event naming them (events sheet, columns summary, companies_named and group)',
      [c for c in CO if not any(GROUP[c] in label_groups(EV[e]['group']) for e in named_in[c])], [])
multi = sorted(e['event_id'] for e in ev if len(label_groups(e['group'])) > 1)
check('Events whose label covers several groups', multi, ['E-004', 'E-012', 'E-031', 'E-035', 'E-133'],
      '(E-004, E-012, E-031, E-035 and E-133)', 'one of the five events that cover several groups',
      'except five actions, each recorded in a single event that covers all its groups')
A1 = table('Id', 'Name as listed', 'Type', 'Group', 'First designated')
TA = {r[0]: r for r in A1[1:]}
check('Table A.1: rows, one per company', (len(A1) - 1, set(TA) == set(CO)), (136, True), 'Table A.1. Type and group of the 136 companies of the census.', 'Part 1 covers all 136 companies')
check('Table A.1: rows whose type, group or date of first designation differ from the script’s typing and grouping and the column date_first_designated',
      [c for c in CO if (TA[c][2], TA[c][3], TA[c][4]) != (SHORT[TYPE[c]], GROUP[c], ddmm(CO[c]['date_first_designated']))], [])
check('Table A.1 lists the companies in the order of the companies sheet', [r[0] for r in A1[1:]] == [r['company_id'] for r in co], True)
check('Influence-operation outlets and their funders; business network of an influence-operation financier (companies by type)',
      (sum(t == 'influence' for t in TYPE.values()), sum(t == 'financier' for t in TYPE.values())), (14, 13),
      'their funders (14 companies)', 'financier identified by person code only as P-006 (13 companies in three groups)')
infl_first = min(us_cyb_first[c] for c in CO if TYPE[c] == 'influence' and c in us_cyb_first)
check('First US cyber designation of an influence-operation company (frame sheet, US-CYB rows, column companies)', ddmm(infl_first), '15/03/2018',
      'Treasury first designated such outlets under the US cyber programme on 15/03/2018')
check('E-009: date and companies named', (ddmm(EV['E-009']['date']), 'C-007' in EV['E-009']['summary'] or 'Internet Research Agency' in EV['E-009']['companies_named']),
      ('15/03/2018', True), '(E-009; A1 for the designations, B2 for the statement)')
check('C-077 to C-079: P-135 named in their summaries (companies sheet, column summary)', all('P-135' in CO[c]['summary'] for c in rng(77, 79)), True,
      'Tulip Biz Pattaya Group Company Limited (C-077 to C-079)', 'P-135, whom it calls the primary administrator of the 911 S5 service')
check('C-077 to C-079: country of registration', {CO[c]['country_of_registration'] for c in rng(77, 79)}, {'TH'})
check('Types', len(TYPES), 9, 'The nine types of company are the report’s own classification')

# The Annex A file
with open(ANNEX_A, 'w', encoding='utf-8', newline='') as f:
    w = csv.writer(f)
    w.writerow(['company_id', 'type', 'group'])
    for r in co:
        w.writerow([r['company_id'], SHORT[TYPE[r['company_id']]], GROUP[r['company_id']]])
with open(ANNEX_A, encoding='utf-8', newline='') as f:
    back = list(csv.DictReader(f))
check(f'Annex A file written: rows (columns company_id, type, group)', len(back), 136)
check('Influence-operation companies that Treasury designated for acting for the GRU or the FSB, typed as influence operations (Annex D.2; companies sheet, column summary)',
      [c for c in ('C-047', 'C-048', 'C-051', 'C-085') if TYPE[c] == 'influence' and re.search(r'GRU|FSB|Main Intelligence Directorate|Federal Security Service', CO[c]['summary'] + ' '.join(EV[e]['summary'] for e in named_in[c]))],
      ['C-047', 'C-048', 'C-051', 'C-085'], '(C-047, C-048, C-051, C-085)')
check('Integrity Technology Group (C-086) keeps the state-linked type', TYPE['C-086'], 'state', 'keeps the state-linked type, as Integrity Technology Group does (C-086)')


# ================================================================ 5
head(5, 'State-linked contractors and institutes (chapter 3, sections 3.0 to 3.2; key judgement KJ-C; Annex B.2; Table D.4)')
SL = sorted(c for c in CO if TYPE[c] == 'state')
check('State-linked companies; their groups', (len(SL), len({GROUP[c] for c in SL})), (25, 22),
      '3.1 Twenty-five companies in 22 groups', 'The report classes 25 companies in 22 groups')
# Country of the state tie: country_of_registration, or for C-016 and C-036, which have none, the country the documents give.
NO_CC = {'C-016': 'KP', 'C-036': 'CN'}
check('State-linked companies without a country_of_registration', sorted(c for c in SL if not CO[c]['country_of_registration']), sorted(NO_CC),
      'Chosun Expo and Huaying Haitai have no recorded country of registration', '(C-016, C-036)')
cc = {c: CO[c]['country_of_registration'] or NO_CC[c] for c in SL}
check('State-linked companies by country (column country_of_registration)', dict(sorted(C.Counter(cc.values()).items())),
      {'CN': 7, 'IR': 5, 'KP': 1, 'RU': 12}, '12 are Russian, seven Chinese, five Iranian and one North Korean')
up20 = [c for c in SL if period(c) == 'up to 2020']
check('State-linked companies first designated up to 2020; of them Russian', (len(up20), sum(cc[c] == 'RU' for c in up20)), (13, 8),
      'eight of the 13 first designated up to 2020 are tied to Russia')
late = [c for c in SL if period(c) == '2024-2026']
check('State-linked companies first designated in 2024–2026: Chinese; the seventh', (sorted(c for c in late if cc[c] == 'CN'), [c for c in late if cc[c] != 'CN']),
      (['C-076', 'C-084', 'C-086', 'C-087', 'C-090', 'C-115'], ['C-143']),
      '(C-076, C-084, C-086, C-087, C-090, C-115) and the seventh to Russia (C-143)', 'Of the seven first designated in 2024–2026, six are tied to China')
# The state tie of each of the 25: sheet, row and column that record it, the phrase asserted there, and its kind:
# a government finding stated directly or through the company's staff, or a charge.
SHEET = {'companies': (CO, 'summary'), 'events': (EV, 'summary'), 'persons': (PE, 'role_description')}
STATE_TIE_ROWS = [
    ('C-001', 'companies', 'C-001', 'says ANO PO KSI "provided specialized training to the GRU"', 'direct'),
    ('C-002', 'companies', 'C-002', 'says the company "assisted the GRU in conducting signals intelligence operations"', 'direct'),
    ('C-003', 'companies', 'C-003', 'says Zorsecurity "provided the GRU with technical research and development"', 'direct'),
    ('C-006', 'companies', 'C-006', 'Treasury\'s release sm0158 says that during that time ITSec Team "performed work on behalf of the Iranian Government, including the IRGC"', 'direct'),
    ('C-008', 'companies', 'C-008', 'Treasury\'s release sm0332 says "The IRGC outsourced cyber intrusions to The Mabna Institute"', 'direct'),
    ('C-009', 'companies', 'C-009', 'for providing material and technological support to the FSB', 'direct'),
    ('C-010', 'companies', 'C-010', 'for providing material and technological support to the FSB', 'direct'),
    ('C-013', 'companies', 'C-013', 'for being owned or controlled by the FSB', 'direct'),
    ('C-016', 'companies', 'C-016', '"an agency, instrumentality, or controlled entity of the Government of North Korea"', 'direct'),
    ('C-020', 'events', 'E-019', 'The company and P-043 were designated "for having materially assisted, sponsored, or provided financial, material, or technological support for, or goods or services to or in support of, the IRGC-EWCD"', 'direct'),
    ('C-036', 'events', 'E-018', "worked for Huaying Haitai (C-036) and acted in association with the Chinese Ministry of State Security's Tianjin State Security Bureau", 'charge'),
    ('C-041', 'companies', 'C-041', 'provided material and technological support to the FSB', 'direct'),
    ('C-044', 'companies', 'C-044', 'a Russian government-controlled research institution', 'direct'),
    ('C-045', 'companies', 'C-045', '"provided technical support to cyber operations conducted by the FSB, GRU, and SVR"', 'direct'),
    ('C-046', 'companies', 'C-046', '"for providing support to the FSB"', 'direct'),
    ('C-052', 'companies', 'C-052', '"for providing material support to the GRU"', 'direct'),
    ('C-066', 'companies', 'C-066', 'are all affiliated with Iran\'s Islamic Revolutionary Guard Corps (IRGC)', 'direct'),
    ('C-067', 'companies', 'C-067', 'are all affiliated with Iran\'s Islamic Revolutionary Guard Corps (IRGC)', 'direct'),
    ('C-076', 'companies', 'C-076', 'established in 2010 by the Hubei State Security Department as a front company', 'direct'),
    ('C-084', 'companies', 'C-084', '"a Chengdu-based cybersecurity government contractor whose core clients are PRC intelligence services"', 'direct'),
    ('C-086', 'companies', 'C-086', 'The same release quotes the Deputy Attorney General: "This network, managed by a PRC government contractor, hijacked hundreds of thousands of private routers"', 'direct'),
    ('C-087', 'companies', 'C-087', 'its release jy2792 says "The MSS has maintained strong ties with multiple computer network exploitation companies, including Sichuan Juxinhe."', 'direct'),
    # C-090: Treasury's "China-backed" is read as backing by the Chinese state; the tie runs through the company's staff.
    ('C-090', 'companies', 'C-090', '"is a Shanghai-based cybersecurity company that has employed numerous known China-backed malicious cyber actors"', 'staff'),
    ('C-115', 'persons', 'P-176', 'Anxun Information Technology Co. Ltd. (C-115), conducted intrusions including "cyber-enabled transnational repression at the direction of the MPS officer defendants"', 'charge'),
    ('C-115', 'persons', 'P-177', 'Anxun Information Technology Co. Ltd. (C-115), conducted intrusions including "cyber-enabled transnational repression at the direction of the MPS officer defendants"', 'charge'),
    ('C-143', 'events', 'E-155', 'The UK states that the company remains associated with GRU Unit 29155', 'direct'),
]
kind = {}
for c, sheet, row, phrase, k in STATE_TIE_ROWS:
    tab, col = SHEET[sheet]
    has(tab[row][col], phrase, what=(c, row))
    if sheet == 'events': has(tab[row][col], f'({c})', what=(c, row))
    if sheet == 'persons': has(tab[row]['linked_companies'], c, what=(c, row))
    kind[c] = k
    note(f'{c}: {sheet} sheet, {row}, [{k}]: {phrase}')
check('State-linked companies with a recorded state tie (companies, events and persons sheets, the rows above)', sorted(kind), SL)
check('Of the 25, ties that are government findings; charges', (sum(k != 'charge' for k in kind.values()), sum(k == 'charge' for k in kind.values())), (23, 2),
      'in a government finding for 23 companies and in a charge for two')
check('Rows of the charges: event type of E-018; P-176 and P-177 first event and its type (persons sheet, column first_event)',
      (EV['E-018']['event_type'], [EV[PE[p]['first_event']]['event_type'] for p in ('P-176', 'P-177')]), ('indictment', ['indictment', 'indictment']))
check('Release dates of the two charges (E-018, E-116)', [ddmm(EV[e]['date']) for e in ('E-018', 'E-116')], ['20/12/2018', '05/03/2025'],
      'the Department of Justice release of 20/12/2018 announcing charges', 'the Department’s release of 05/03/2025')
nonus = [c for c in SL if govs(c) != 'US']
check('State-linked companies designated by a government other than the US (column designating_governments)', len(nonus), 9,
      'Between them, the UK, the EU and Australia designate nine of the 25 state-linked companies, and their entries name the state body for three')
check('Of these, the three whose non-US entries name the state body (section 3.2) are among the nine', two_gov <= set(nonus), True,
      'the UK’s for Chosun Expo and Wuhan Xiaoruizhi, and the UK’s and the EU’s for “Impuls” LLC. For the other five of the eight')
onegov = [c for c in SL if c not in two_gov | b3]
usalone = [c for c in onegov if govs(c) == 'US']
check('Ties by grade: B1, B2 coordinated, B2 one government, B3', (1, 2, len(onegov), len(b3)), (1, 2, 20, 2),
      'Treasury and the UK each tie Chosun Expo to the North Korean state in their own words and in separate actions (B1)', 'Two governments also state the ties of Wuhan Xiaoruizhi and “Impuls” LLC, but in designations coordinated on the same day (B2)', 'US designation documents state 20 (B2)', 'and that of Anxun Information Technology Co. Ltd., known as i-Soon, on the Department’s release of 05/03/2025 (B3)')
check('B2, one government: designated by the US alone; designated by other governments too', (len(usalone), len(onegov) - len(usalone)), (16, 4),
      'Sixteen of these 20 companies are designated by the US and by no other government', 'The other four of the 20 are designated by other governments too')
check('B2, one government, designated by other governments too', sorted(c for c in onegov if govs(c) != 'US'), ['C-020', 'C-044', 'C-045', 'C-086'])
check('Ties resting on US designation or charge documents alone; graded B2 in all', (len(onegov) + len(b3), 2 + len(onegov)), (22, 22),
      'For the other 22, the US is the only government whose designation and charge documents state it', 'US designation documents state 20 (B2) and Department of Justice releases announcing charges state two (B3)', 'The state tie of Huaying Haitai rests on the Department of Justice release of 20/12/2018 announcing charges')
check('B3 companies: designating governments', [govs(c) for c in sorted(b3)], ['UK; EU', 'UK; EU'],
      'The US has not designated them, and the UK and the EU, which do, name no state body for them')
check('Of the 16 designated by the US alone, the tie names a state body for the company itself; through its staff',
      (sum(kind[c] == 'direct' for c in usalone), [c for c in usalone if kind[c] == 'staff']), (15, ['C-090']),
      'for the company itself in 15 of the 16', 'For Shanghai Heiying it runs through its staff')
check('The White House fact sheet of 29/12/2016: companies (E-004)', (ddmm(EV['E-004']['date']), sorted(set(ids(EV['E-004']['summary'])))),
      ('29/12/2016', ['C-001', 'C-002', 'C-003']), 'The White House fact sheet of 29/12/2016', '(C-001 to C-003)')
check('The 16 less the three of the fact sheet', len(usalone) - 3, 13, 'For the other 13 of the 16, Treasury’s releases state it')
check('B1: Chosun Expo, designated by Treasury (C-016, date_first_designated)', ddmm(CO['C-016']['date_first_designated']), '06/09/2018',
      'Treasury designated it on 06/09/2018')
check('Coordinated designations: E-084 and E-085; E-154 and E-155 (events sheet, column date)',
      [ddmm(EV[e]['date']) for e in ('E-084', 'E-085', 'E-154', 'E-155')], ['25/03/2024', '25/03/2024', '13/07/2026', '13/07/2026'],
      'The US and the UK designated Wuhan Xiaoruizhi on 25/03/2024', 'designated “Impuls” LLC on 13/07/2026')
ADV5 = sorted(advisory)     # named in joint advisories: taken from section 3.2 (the advisories are not in the dataset)
check('Companies named in joint advisories are among the 20', set(ADV5) <= set(onegov), True,
      'Five of the 20 companies whose tie rests on US designation documents are named')
check('Emennet Pasargad (C-020) is among the 20, outside the five', 'C-020' in onegov and 'C-020' not in ADV5, True, 'A sixth company, Emennet Pasargad')
check('The 20 less the five and Emennet Pasargad', len(onegov) - len(ADV5) - 1, 14, 'names the other 14 of the 20')
single = [c for c in SL if c not in two_gov | advisory]
check('State ties that no second government’s designation or joint advisory states; of them US alone',
      (len(single), sum(govs(c) == 'US' for c in single)), (17, 13),
      'The 17 are therefore the two companies whose tie rests on charges and 15 of the 20 whose tie rests on US designation documents: the 14 that no joint advisory names, and Emennet Pasargad. Thirteen of the 17 are designated by the US and by no other government',
      'Only the United States states the tie for 17 of the 25 state-linked companies in the designation and charge documents and joint advisories that the report reviewed', 'Thirteen of the 17 are designated by the US and by no other government', 'For 17 of the 25 state-linked companies, only the United States states the tie', 'Thirteen of these 17 are designated by the US and by no other government')
check('Najee Technology and Afkar System Yazd: date of US designation', [ddmm(CO[c]['date_first_designated']) for c in ('C-066', 'C-067')], ['14/09/2022', '14/09/2022'],
      'AA22-257A, of 14/09/2022, the day of their US designation')
check('Companies only the US designated among those of the advisories (C-066, C-067, C-087)', [govs(c) for c in ('C-066', 'C-067', 'C-087')], ['US'] * 3,
      'Three of these five, Najee Technology Hooshmand Fater, Afkar System Yazd and Sichuan Juxinhe, are designated by the US and by no other government')
check('TsNIIKhM (C-044): designating governments', govs('C-044'), 'US; UK; AU', 'For TsNIIKhM, the UK’s and Australia’s entries name none either')
check('Integrity Technology Group: UK and EU designations (E-138, E-146)', [(EV[e]['government'], ddmm(EV[e]['date'])) for e in ('E-138', 'E-146')],
      [('UK FCDO / OFSI', '09/12/2025'), ('Council of the European Union', '16/03/2026')], 'neither the UK’s entry of 09/12/2025 nor the EU’s of 16/03/2026', 'The EU’s entry for Integrity Technology Group names no state body, but')
check('Emennet Pasargad and AO AST: designated by more than one government', [govs(c) != 'US' for c in ('C-020', 'C-045')], [True, True],
      'For Emennet Pasargad and AO AST, which the EU also designates')
check('Forms of tie: state-controlled enterprises (C-013, C-044), from their summaries',
      ('owned or controlled by the FSB' in CO['C-013']['summary'], 'government-controlled' in CO['C-044']['summary']), (True, True), 'State-controlled enterprises: Kvant Scientific Research Institute (C-013) and the Central Scientific Research Institute of Chemistry and Mechanics (TsNIIKhM, C-044)')
check('Release links of the ties quoted in section 3.1 and Table 3.1 (columns official_notice_link and other_sources)',
      ['sm0332' in CO['C-008']['official_notice_link'], 'sm0158' in CO['C-006']['official_notice_link'],
       'court-authorized-operation-disrupts-worldwide-botnet' in CO['C-086']['other_sources'], 'jy2792' in CO['C-087']['official_notice_link']], [True] * 4,
      'Treasury release (E-106)')
check('E-155 (UK) and E-154 (EU) name C-143', all('C-143' in EV[e]['summary'] for e in ('E-154', 'E-155')), True, '(C-143, E-154, E-155;')


# ================================================================ 6
head(6, 'Actor, operation and malware names (section 3.3; Table 3.1; Annex B, Table B.1)')
T31 = table('Name in designation and charge documents', 'Legal person (country)')
t31 = {re.search(r'C-\d{3}', r[1]).group(): r for r in T31[1:]}
check('Table 3.1: companies', len(t31), 11, 'For eleven of the 25 state-linked companies,', 'tie eleven of the 25 state-linked companies to actor, operation or malware names', 'tie eleven of the 25 to actor, operation or malware names')
check('Table 3.1: companies of the state-linked type', all(TYPE[c] == 'state' for c in t31), True)
check('Table 3.1: rows with no ATT&CK entry', sum(r[4] == 'No entry' for r in t31.values()), 4)
check('Table 3.1: state-controlled in Treasury’s descriptions (C-016, C-044; companies sheet, column summary), typed state-linked, in the table',
      [c for c in ('C-016', 'C-044') if c in t31 and TYPE[c] == 'state'] +
      ['an agency, instrumentality, or controlled entity of the Government of North Korea' in CO['C-016']['summary'], 'Treasury describes it as a Russian government-controlled research institution' in CO['C-044']['summary']],
      ['C-016', 'C-044', True, True], 'not all eleven companies are commercial firms. In Treasury’s descriptions, two are state-controlled: Chosun Expo (section 3.2) and TsNIIKhM, a Russian government-controlled research institution',
      'an agency, instrumentality, or controlled entity of the Government of North Korea', 'a Russian government-controlled research institution')
# Grade column of Table 3.1. A cell holds one grade for all the names of its row (e.g. "B2"), or grades per name
# ("B1 for WannaCry and APT38; B2 for Lazarus Group"). Names are compared without spaces, so that "APT38" in the grade
# cell covers both "APT 38" and "APT38" of the first column.
def t31_names(cell):
    return [n.strip(' “”"') for n in re.split(r'; |\(|\)|, | and ', cell) if n.strip(' “”"') and n.strip(' “”"') not in ('and',)]
def t31_grades(row):
    """{name without spaces: grade} for the names of the row's first column, or None if the grade cell does not parse."""
    names = {n.replace(' ', '') for n in t31_names(row[0])}
    if re.fullmatch(r'[A-E][1-6]', row[3]):
        return {n: row[3] for n in names}
    per = {}
    for part in row[3].split('; '):
        m = re.fullmatch(r'([A-E][1-6]) for (.+)', part)
        if not m: return None
        for n in re.split(r', | and ', re.sub(r' \([^)]*\)', '', m.group(2))):
            per[n.replace(' ', '')] = m.group(1)
    return per if set(per) == names else None
G31 = {c: t31_grades(r) for c, r in t31.items()}
check('Table 3.1: grade cells that give one grade, or grades per name for exactly the names of the first column', [c for c in t31 if G31[c] is None], [])
note('rows graded per name:', '; '.join(f'{c}: {t31[c][3]}' for c in t31 if G31[c] and not re.fullmatch(r'[A-E][1-6]', t31[c][3])) or 'none')
check('Table 3.1: rows graded B1 (for every name, or where the cell grades per name, for at least one)', sorted(c for c in t31 if G31[c] and 'B1' in G31[c].values()), ['C-016', 'C-086', 'C-115'])
check('Table 3.1: the companies of the identifier file’s actor, operation and malware names, with C-025 (identifier file, columns identifier_type and company_or_link_id)',
      sorted({r['company_or_link_id'] for r in IDF if r['identifier_type'] == 'actor_operation_or_malware_name'}), sorted(list(t31) + ['C-025']))
# Each name of Table 3.1 in the dataset: the company's aliases and summary, the events its row cites, and the
# identifier file. Ragnarok rests on Treasury's release jy2742 (E-102), as the table's caption states.
for c, r in t31.items():
    rows_cited = re.findall(r'E-\d{3}', r[2])
    pool = ' '.join([CO[c]['aliases'], CO[c]['summary']] + [EV[e]['summary'] + ' ' + EV[e]['companies_named'] for e in rows_cited if e in EV] +
                    [x['value'] for x in IDF if x['company_or_link_id'] == c]).lower()
    names = [n.strip(' “”"') for n in re.split(r'; |\(|\)|, | and ', r[0]) if n.strip(' “”"') and n.strip(' “”"') not in ('and',)]
    missing = [n for n in names if n.lower() not in pool]
    if c == 'C-084':
        missing = [n for n in missing if n != 'Ragnarok']
        has(EV['E-102']['link'] + EV['E-102']['other_sources'] + CO['C-084']['official_notice_link'] + CO['C-084']['other_sources'], 'jy2742', what='C-084')
    check(f'Table 3.1, {c}: names of the first column found in the dataset', missing, [])
check('Table B.1: rows', len(table('Company', 'Name in designation and charge documents', 'Associated in ATT&CK')) - 1, 12)
check('Evil Corp (C-025) on the outside sheet; Dridex in its summary', 'Dridex' in OUT['C-025']['summary'], True,
      'the malware name Dridex to Evil Corp', 'eight companies of the census belong to the group named after it')


# ================================================================ 7
head(7, 'Companies by type and period of first designation (Table 4.1; section 2.7)')
T41 = table('Type of company', 'Total')
t41 = {r[0]: r[1:] for r in T41[1:]}
for k, _, l in TYPES:
    cs = [c for c in CO if TYPE[c] == k]
    check(f'Table 4.1, {l}: total and by period (column date_first_designated)', t41[l],
          [str(len(cs))] + [str(sum(period(c) == p for c in cs)) for p in PERIODS])
check('Table 4.1, all companies: total and by period', t41['All companies'], ['136', '41', '24', '71'])
check('Table 4.1, all companies, recomputed', t41['All companies'], [str(len(CO))] + [str(sum(period(c) == p for c in CO)) for p in PERIODS])
def grp_sup(p, types=SUPPLIER):
    g = {GROUP[c] for c in CO if period(c) == p}
    s = {GROUP[c] for c in CO if period(c) == p and TYPE[c] in types}
    return f'{len(s)} of {len(g)}'
check('Groups with a supplier-type company first designated in the period, of the groups with a company first designated in it',
      [grp_sup(p) for p in PERIODS], ['0 of 19', '4 of 13', '11 of 21'],
      'Suppliers were in none of the 19 groups with a company first designated up to 2020', 'They were in four of the 13 groups of 2021–2023 and in 11 of the 21 groups of 2024–2026')
check('Table 4.1, row "Supplier types, groups"', t41['Supplier types, groups'][1:], [grp_sup(p) for p in PERIODS])
SUPC = [c for c in CO if TYPE[c] in SUPPLIER]
sp = [f'{sum(period(c) == p for c in SUPC)} of {sum(period(c) == p for c in CO)}' for p in PERIODS]
check('Table 4.1, row "Supplier types, companies": total and by period', t41['Supplier types, companies'], [str(len(SUPC))] + sp)
check('Supplier-type companies first designated in 2024–2026', sp[2], '58 of 71', 'Companies tied to scam compounds account for 29 of the 58')
# The 20 Cambodian companies designated under section 1(a)(iii)(D) of E.O. 13694 (E-127: C-103, C-104; E-149: the 18
# not designated under section 1(a)(iii)(C)), from the events' summaries.
E149_C = ['C-121', 'C-125', 'C-126', 'C-131', 'C-137', 'C-140']
has(EV['E-149']['summary'], 'the other 18 under section 1(a)(iii)(D)', 'Anco Brothers (C-121)', 'Brilliancy (C-125)', 'K99 Group (C-131)', 'Nan Tian (C-137)',
    'Xing Tian Di (C-140)', what='E-149')
has(EV['E-127']['summary'], 'HH Bank Cambodia PLC (C-103) and K B X Investment Co Ltd (C-104) under section 1(a)(iii)(D)',
    'OFAC designated the four under section 1(a)(iii)(C)', what='E-127')
OWNER_D = ['C-103', 'C-104'] + [c for c in rng(119, 142) if c not in E149_C]
check('Companies designated under section 1(a)(iii)(D) in E-127 and E-149 (events sheet, column summary)', len(OWNER_D), 20,
      'without the 20 Cambodian companies designated as owned or controlled by, or acting for, individuals designated in the same action')
row_wo = 'Supplier types, companies, without the 20 Cambodian companies designated as owned or controlled by, or acting for, individuals designated in the same action'
p3, p3x = [c for c in CO if period(c) == '2024-2026'], [c for c in CO if period(c) == '2024-2026' and c not in OWNER_D]
check('Table 4.1, last row: supplier types without the 20', t41[row_wo],
      [str(len(SUPC) - 20), sp[0], sp[1], f'{sum(c in SUPC for c in p3x)} of {len(p3x)}'])
check('Without the 20: supplier-type companies of 2024–2026; their groups unchanged',
      (f'{sum(c in SUPC for c in p3x)} of {len(p3x)}', len({GROUP[c] for c in p3x if c in SUPC}) == len({GROUP[c] for c in p3 if c in SUPC})), ('38 of 51', True),
      'and the count by group is unchanged')
nospy = [t for t in SUPPLIER if t != 'spyware']
check('Supplier types without the spyware and exploit sellers, 2024–2026: groups; companies',
      (grp_sup('2024-2026', nospy), sum(c in SUPC and TYPE[c] != 'spyware' for c in p3)), ('9 of 21', 49),
      'nine of the 21 groups of 2024–2026 and made up 49 of the 71')
check('Hosting and crypto-exchange groups alone, by period (types hosting and network infrastructure; crypto exchanges and payment services)',
      [grp_sup(p, ['infrastructure', 'finance']) for p in PERIODS], ['0 of 19', '3 of 13', '6 of 21'],
      'none was among the 19 groups of up to 2020, three among the 13 of 2021–2023 and six among the 21 of 2024–2026')
check('Commercial spyware and exploit brokers', sum(t == 'spyware' for t in TYPE.values()), 9, 'nine commercial spyware and exploit brokers')
sup2123 = sorted(c for c in SUPC if period(c) == '2021-2023')
check('Supplier-type companies of 2021–2023', sup2123, ['C-057', 'C-059', 'C-060', 'C-061', 'C-064', 'C-068', 'C-069', 'C-070'], 'Four of the eight supplier companies of 2021–2023')
late_cyber = sorted(c for c in sup2123 if first_cyber[c][:4] != year(c))
check('Of them, first designated outside a cyber programme (first cyber designation in a later year); their groups',
      (late_cyber, len({GROUP[c] for c in late_cyber})), (['C-064', 'C-068', 'C-069', 'C-070'], 2),
      'Four of the eight supplier companies of 2021–2023, in two of the four groups',
      'so Garantex and the Cambodian scam-compound network (Bavet and Sihanoukville) count in both 2021–2023 and 2024–2026', 'Their first designations in 2021–2023 came outside a cyber programme')
check('Their first designations: C-064 (E-059, US Russia programme); C-068 to C-070 (E-081, UK Global Human Rights regime)',
      ([ddmm(CO[c]['date_first_designated']) for c in late_cyber], 'E.O. 14024' in EV['E-059']['legal_authority'], 'Global Human Rights' in EV['E-081']['legal_authority']),
      (['05/04/2022', '07/12/2023', '07/12/2023', '07/12/2023'], True, True),
      'Garantex Europe OÜ was designated under the US Russia programme on 05/04/2022 (E-059)', 'Global Human Rights regime on 07/12/2023 (E-081)')
check('Their first cyber designation, by year', sorted({first_cyber[c][:4] for c in late_cyber}), ['2025'], 'Their first cyber designation came in 2025 (E-125, E-127)')


# ================================================================ 8
head(8, 'Suppliers alongside operators (key judgement KJ-B; sections 4.0, 4.1 and 4.6; Figure 4.1)')
check('Groups with a supplier-type company', len({GROUP[c] for c in SUPC}), 13, 'it rests on only 13 supplier groups')
p2123_sup_groups = sorted({GROUP[c] for c in SUPC if period(c) == '2021-2023'})
note('supplier groups of 2021–2023:', '; '.join(p2123_sup_groups))
p3_sup_groups = sorted({GROUP[c] for c in SUPC if period(c) == '2024-2026'})
check('Supplier groups of 2024–2026 by type: hosting, crypto exchange, spyware or exploits, scam compounds',
      [len({GROUP[c] for c in SUPC if period(c) == '2024-2026' and TYPE[c] == t}) for t in ('infrastructure', 'finance', 'spyware', 'scam')], [4, 2, 2, 3],
      'four hosting, two crypto-exchange, two spyware or exploit and three scam-compound groups')
note('supplier groups of 2024–2026:', '; '.join(p3_sup_groups))
hc = [c for c in CO if TYPE[c] == 'infrastructure' and ({'UK', 'EU', 'AU'} & gov_set(c)) and re.search(r'GB-CYB|EU-CYB|AU-CYB', CO[c]['programmes'])]
check('Hosting companies designated under the UK, EU or Australian cyber programmes (column programmes)', sorted(hc), ['C-088', 'C-089', 'C-112', 'C-113'],
      'The EU also acted against hosting companies inside the 319 days')
check('Years of those designations (events sheet: UK, EU and Australian designations naming them)',
      sorted({e['date'][:4] for e in ev if e['event_type'] == 'designation' and not e['government'].startswith('US') and set(hc) & ({name2id.get(n.strip().upper()) for n in e['companies_named'].split('; ')} | set(ids(e['summary'])))}),
      ['2025', '2026'])
check('EU listing of Media Land, LLC and ML.Cloud, LLC (E-153); their first designations by the US and the UK (E-133, E-134; companies sheet, column date_first_designated)',
      (ddmm(EV['E-153']['date']), all(c in EV['E-153']['summary'] for c in ('C-112', 'C-113')), ddmm(EV['E-133']['date']), ddmm(EV['E-134']['date']),
       [ddmm(CO[c]['date_first_designated']) for c in ('C-112', 'C-113')], all(c in EV['E-133']['summary'] + EV['E-134']['summary'] for c in ('C-112', 'C-113'))),
      ('13/07/2026', True, '19/11/2025', '19/11/2025', ['19/11/2025', '19/11/2025'], True),
      'on 13/07/2026 it listed Media Land, LLC and ML.Cloud, LLC, which the US and the UK had designated on 19/11/2025')
check('Australia’s designation of Media Land, LLC and ML.Cloud, LLC: instrument of E-136 (events sheet, column date) and listing in effect (companies sheet, column summary)', (ddmm(EV['E-136']['date']), all('Australia on 20/11/2025' in CO[c]['summary'] for c in ('C-112', 'C-113'))), ('19/11/2025', True), 'and Australia on 20/11/2025', 'Australia’s listings took effect the next day')
hx_last = max(CO[c]['date_first_designated'] for c in CO if is_hx(c))
check('Last first designation of a hosting company, exchange or payment service; days to the cut-off', (ddmm(hx_last), days(hx_last, CUT)), ('19/11/2025', 319),
      'No hosting company, crypto exchange or payment service entered the census in the 319 days',
      'entered the census in the 319 days between the last such first designation on 19/11/2025 and the cut-off')
check('Companies first designated in 2026; their groups', (sum(year(c) == '2026' for c in CO), len({GROUP[c] for c in CO if year(c) == '2026'})), (28, 3))
check('E-149: companies named; all in one group', (len([x for x in EV['E-149']['companies_named'].split(';') if x.strip()]), {GROUP[c] for c in ids(EV['E-149']['summary']) if c in CO}),
      (24, {G_CAM2}), 'The US action of 23/04/2026 (E-149) designated 24 companies')
check('E-149: date', ddmm(EV['E-149']['date']), '23/04/2026')
scam3 = [c for c in p3 if TYPE[c] == 'scam']
check('Scam-compound companies of 2024–2026; from E-149; designated under section 1(a)(iii)(D)',
      (len(scam3), sum(GROUP[c] == G_CAM2 for c in scam3), sum(c in OWNER_D for c in scam3)), (29, 24, 20),
      'one US action accounts for 24 of the 58 supplier companies first designated in 2024–2026', 'Companies tied to scam compounds account for 29 of the 58')
check('Inside the 319 days: US cyber-programme first designations of supplier companies (E-143, E-149)',
      (ddmm(EV['E-143']['date']), 'E.O. 13694' in EV['E-143']['legal_authority'], sorted(c for c in SUPC if CO[c]['date_first_designated'] == '2026-02-24'),
       ddmm(EV['E-149']['date']), 'E.O. 13694' in EV['E-149']['legal_authority'], sum(CO[c]['date_first_designated'] == '2026-04-23' for c in SUPC)),
      ('24/02/2026', True, ['C-116', 'C-117', 'C-118'], '23/04/2026', True, 24),
      'the three companies of the Operation Zero network on 24/02/2026 and the 24 companies of the Cambodian scam-compound network (Crown Resorts and associates) on 23/04/2026 (E-143, E-149)')
check('Of the 20 designated under section 1(a)(iii)(D), those of E-149', sum(c in OWNER_D for c in CO if CO[c]['date_first_designated'] == '2026-04-23'), 18,
      'Twenty Cambodian companies, 18 of them from the action of 23/04/2026')
infra = [c for c in CO if TYPE[c] == 'infrastructure']
check('Hosting companies; years of first designation', (len(infra), sorted({year(c) for c in infra})), (14, ['2025']), 'all 14 hosting companies were first designated in 2025')
check('Hosting companies, exchanges and payment services first designated in 2026', [c for c in CO if is_hx(c) and year(c) == '2026'], [],
      'No hosting company, crypto exchange or payment service entered the census in the 319 days')
check('Years 2021 to 2026 with a first designation of a supplier-type company', sorted({int(year(c)) for c in SUPC if year(c) >= '2021'}), list(range(2021, 2027)),
      'a company of a supplier type was first designated in every year from 2021 to 2026')
check('Years in which a supplier-type company’s first designation was a cyber designation (first cyber designation on the date of first designation)',
      sorted({int(year(c)) for c in SUPC if first_cyber.get(c) == CO[c]['date_first_designated']}), [2021, 2024, 2025, 2026],
      'though in 2022 and 2023 only under programmes other than a cyber programme')
note('Figure 4.1, companies and groups by year of first designation and type (types as in Annex A):')
for y in sorted({year(c) for c in CO}):
    cs = [c for c in CO if year(c) == y]
    note(f'  {y}: companies {len(cs)}, groups {len({GROUP[c] for c in cs})}; ' + ', '.join(f'{SHORT[t]} {n}' for t, n in ((k, sum(TYPE[c] == k for c in cs)) for k, _, _ in TYPES) if n))


# ================================================================ 9
head(9, 'The services, by function, and the governments’ words (Table 4.2; sections 4.2 to 4.4)')
T42 = table('Function', 'Group (companies), first designated')
FUNC = [('Zservers', 'Zservers (2), 2025'), ('Aeza Group', 'Aeza Group (7), 2025'), ('Media Land', 'Media Land (4), 2025'), ('Funnull', 'Funnull (1), 2025'),
        ('SUEX', 'SUEX (1), 2021'), ('Chatex network', 'Chatex network (3), 2021'), ('Garantex', 'Garantex (6), 2022 and 2025'), ('Cryptex', 'Cryptex (1), 2024'),
        ('911 S5 network', '911 S5 network (3), 2024'), ('Intellexa Consortium', 'Intellexa Consortium (6), 2024'),
        ('Operation Zero network', 'Operation Zero network (3), 2026'), ('Evil Corp', 'Evil Corp (8), 2019 and 2024')]
cells42 = [r[1] for r in T42[1:]]
for g, cell in FUNC:
    cs = members(g); ys = sorted({year(c) for c in cs})
    check(f'Table 4.2, {g}: companies; years of first designation', f"{g} ({len(cs)}), {' and '.join(ys)}", cell, cell)
    assert cell in cells42, cell
sc = [c for c in CO if GROUP[c] in (G_CAM1, G_DKBA, G_CAM2)]
check('Table 4.2, scam compounds: groups; companies; years', (3, len(sc), min(year(c) for c in sc), max(year(c) for c in sc)), (3, 32, '2023', '2026'),
      'Three groups (32), 2023 to 2026')
check('The 911 S5 network and Evil Corp are typed as cybercrime', {TYPE[c] for c in members('911 S5 network') + members('Evil Corp')}, {'cybercrime'},
      'The 911 S5 network and Evil Corp are typed as cybercrime groups and their businesses')
# Supplier groups for which the column "Ransomware or malware named" of Table 4.2 is filled.
rows42 = [(r[1].split(' (')[0], r[3].strip()) for r in T42[1:]]
assert sorted(l for l, _ in rows42) == sorted([g for g, _ in FUNC] + ['Three groups']), rows42
named42 = sorted(g for l, n in rows42 if n for g in ((G_CAM1, G_DKBA, G_CAM2) if l == 'Three groups' else (l,)))
sup_groups = {GROUP[c] for c in CO if TYPE[c] in SUPPLIER}
check('Table 4.2: supplier groups with ransomware or malware named (column "Ransomware or malware named"), of the supplier groups (Annex A types)',
      ([g for g in named42 if g in sup_groups], len(sup_groups)), (['Aeza Group', 'Garantex', 'Intellexa Consortium', 'Media Land', 'Zservers'], 13),
      'These documents name ransomware or malware for five of the 13 supplier groups: Zservers, Aeza Group, Media Land, the Garantex crypto exchange and the Intellexa Consortium.')
# What the governments say, and the ransomware or malware named: the dataset rows that the table's cells cite.
T42_ROWS = [('E-108', 'Medibank'), ('E-107', 'LockBit'), ('E-109', 'LockBit'), ('E-109', 'BianLian'),
            ('C-093', 'Meduza'), ('C-093', 'Lumma'), ('C-093', 'BianLian'), ('C-093', 'RedLine'), ('C-094', 'front company'), ('C-094', 'Meduza'), ('C-112', 'LockBit'), ('C-112', 'BlackSuit'), ('C-112', 'Play'),
            ('E-134', 'LockBit'), ('E-153', 'LockBit, EvilCorp and BlackBasta'), ('E-156', '14/07/2026'), ('C-092', 'bought in bulk'),
            ('C-092', 'hundreds of thousands of websites involved in virtual currency investment scams'), ('E-036', 'at least eight ransomware variants'),
            ('C-057', 'nested'), ('C-059', 'set up infrastructure for Chatex'), ('E-059', '$100 million'), ('E-059', 'Conti'), ('E-125', 'Conti'),
            ('E-125', 'Black Basta'), ('E-125', 'LockBit'), ('E-125', 'NetWalker'), ('E-125', 'Phoenix Cryptolocker'), ('E-125', 'Ryuk'),
            ('C-081', '$720 million'), ('E-088', 'primary administrator'), ('E-089', '23 domains and over 70 servers'), ('C-071', 'Predator'),
            ('C-116', 'exploits'), ('C-117', 'at least eight proprietary cyber tools'), ('C-126', 'casino'), ('C-025', 'Dridex'), ('E-024', 'Zeus'),
            ('E-101', 'BitPaymer')]
row_text = lambda x: (CO.get(x) or EV.get(x) or OUT.get(x) or PE.get(x))
miss = [(x, n) for x, n in T42_ROWS if n.lower() not in ' '.join(row_text(x).values()).lower()]
check('Table 4.2: statements and names found in the rows its cells cite (companies, events and outside sheets, all columns)', miss, [])
check('Table 4.2, Zservers: the events cited for LockBit name it (events sheet, column summary)', [e for e in ('E-107', 'E-109') if 'LockBit' in EV[e]['summary']], ['E-107', 'E-109'],
      'LockBit (E-107, E-109)')
check('Table 4.2: P-153 (LockBit) and P-188 (Ryuk), persons sheet, column role_description',
      ('LockBit' in PE['P-153']['role_description'], 'Ryuk' in PE['P-188']['role_description']), (True, True), 'LockBit, linked by the UK’s statement of reasons to a member of the group, identified by person code only as P-153', 'as P-188')
def group_docs(g):
    cs = members(g)
    txt = [CO[c]['summary'] for c in cs] + [e['summary'] for e in ev if g in label_groups(e['group'])]
    cs_out = [x for x, gg in OUT_GROUP.items() if gg == g]          # outside-sheet entities whose group it is (section 3)
    txt += [p['role_description'] for p in pe if set(ids(p['linked_companies'])) & set(cs + cs_out)]
    return ' '.join(txt)
lockbit = sorted(g for g in GROUPS if 'lockbit' in group_docs(g).lower())
check('Groups whose rows name LockBit (company summaries, summaries of the events labelled with the group, role descriptions of persons linked to its companies or to an outside-sheet entity of the group)',
      lockbit, ['Evil Corp', 'Garantex', 'Media Land', 'Zservers'], 'LockBit ransomware appears in the designation documents of four groups, three of them suppliers')
check('Of them, supplier groups', sum(any(TYPE[c] in SUPPLIER for c in members(g)) for g in lockbit), 3, 'LockBit ransomware appears in the designation documents of four groups, three of them suppliers')
IDR = {r['identifier_id']: r for r in IDF}
check('109.120.136[.]0/24 (I-339): maintained by Media Land LLC’s maintainer; EU listing of Media Land LLC (E-153)',
      ('from 30/10/2025 to 15/06/2026' in IDR['I-339']['description'], ddmm(EV['E-153']['date'])), (True, '13/07/2026'),
      'had been maintained by the maintainer of a second designated hosting provider, Media Land, LLC, from 30/10/2025 to 15/06/2026')
check('NetCrafters OÜ’s domains: day of registration (I-335, column description)', '19/12/2025' in IDR['I-335']['description'], True,
      'Both were registered on 19/12/2025 through the registrar REG.RU')
check('Media Land: LockBit named by the US and the UK on 19/11/2025 and the EU on 13/07/2026 (C-112, E-134, E-153)',
      ('LockBit' in EV['E-134']['summary'], ddmm(EV['E-134']['date']), ddmm(EV['E-153']['date'])), (True, '19/11/2025', '13/07/2026'),
      'the US and the UK in actions coordinated on 19/11/2025, and the EU in a separate action on 13/07/2026')
for eid, needle, phrase in (('E-093', 'more than 200,000', 'a botnet of more than 200,000 consumer devices'),
                            ('E-138', 'over 260,000', 'over 260,000 compromised devices worldwide'),
                            ('E-103', 'approximately 81,000', 'approximately 81,000 firewall devices'),
                            ('E-089', '23 domains and over 70 servers', 'seized 23 domains, over 70 servers'),
                            ('E-089', 'about $30 million', 'about $30 million')):
    check(f'{eid}, column summary: "{needle}"', needle in EV[eid]['summary'], True, phrase)
TC2 = table('Organisation handle', 'Name', 'Type')[1:] + table('Block', 'Status', 'Organisation')[1:]
c2_rows = sorted({x for r in TC2 for x in re.findall(r'C-\d{3}|L-\d+', r[-2])})
check('Table C.2, parts 1 and 2: companies of the column "Dataset row"', [x for x in c2_rows if x.startswith('C-')], ['C-093', 'C-109', 'C-110', 'C-112', 'C-113'],
      '(C-093, C-109, C-110, C-112, C-113; Annex C, Table C.2)')
ripe_cited = sorted(c for c in CO if 'db.ripe.net' in CO[c]['official_notice_link'] + ' ' + CO[c]['other_sources'])
check('Companies whose rows cite RIPE Database pages (companies sheet, columns official_notice_link and other_sources): those of Table C.2; number; all of the hosting type',
      (ripe_cited == [x for x in c2_rows if x.startswith('C-')], len(ripe_cited), all(TYPE[c] == 'infrastructure' for c in ripe_cited)), (True, 5, True),
      'The five are Aeza Group LLC; Datavice MCHJ; Hypercore Ltd; Media Land, LLC; and ML.Cloud, LLC',
      'The five are Aeza Group LLC; Datavice MCHJ; Hypercore Ltd; Media Land, LLC; and ML.Cloud, LLC',
      'RIPE Database pages for Aeza Group LLC (C-093), Datavice MCHJ (C-109), Hypercore Ltd (C-110), Media Land, LLC (C-112) and ML.Cloud, LLC (C-113)',
      'Parts 1 and 2 give those cited in the dataset for Aeza Group LLC (C-093), Datavice MCHJ (C-109), Hypercore Ltd (C-110), Media Land, LLC (C-112), ML.Cloud, LLC (C-113)')
c2_cited = lambda x: ' '.join((CO.get(x) or LI.get(x)).values())
check('Table C.2, parts 1 and 2: rows whose page is not cited in one of the dataset rows named (companies and links sheets, all columns)',
      [r[0] for r in TC2 if not any(r[-1] in c2_cited(x) for x in re.findall(r'C-\d{3}|L-\d+', r[-2]))], [])


# ================================================================ 10
head(10, 'Designations and law-enforcement actions (section 4.5; section 2.7; Annex D.9, Table D.6)')
ofac = [e for e in ev if e['government'] == 'US Treasury / OFAC' and e['event_type'] == 'designation']
check('OFAC designation events (events sheet: government US Treasury / OFAC, event_type designation)', len(ofac), 50,
      'Fifteen of the 50 designation events by OFAC', 'OFAC’s designation events are the 50 designations whose acting body is US Treasury / OFAC', '15 of the 50 designation events by OFAC came within seven days')
check('E-004: acting body', EV['E-004']['government'].startswith('US President'), True, 'the President’s listing of companies in the annex to E.O. 13757 (E-004)')
LE = [e for e in ev if re.match(r'(US Department of Justice|US Attorney|Federal Bureau of Investigation|US Secret Service)', e['government'])]
check('US law-enforcement actions (events sheet, column government), by event_type', (len(LE), dict(C.Counter(e['event_type'] for e in LE))),
      (34, {'indictment': 20, 'seizure': 10, 'complaint': 4}), '34 US law-enforcement actions (20 indictments, ten seizures and four criminal complaints)')
le_groups = set(GROUPS) & set().union(*[set(label_groups(e['group'])) for e in LE])
check('Groups with a US law-enforcement action', len(le_groups), 19, 'concerning 19 of the 47 groups', 'the census records 34 such actions concerning 19 of its 47 groups')
pairs = {}
for o in ofac:
    m = [(e['event_id'], e['event_type'], days(o['date'], e['date'])) for e in LE
         if set(label_groups(e['group'])) & set(label_groups(o['group'])) and abs(days(o['date'], e['date'])) <= 7]
    if m: pairs[o['event_id']] = m
T43 = table('Designation', 'Date', 'Group', 'Law-enforcement action')
t43 = {r[0]: r for r in T43[1:]}
check('Table D.6: OFAC designations within seven days of a law-enforcement action concerning the same group', sorted(pairs), sorted(t43))
check('Pairs; of them on the same day', (len(pairs), sum(any(x[2] == 0 for x in m) for m in pairs.values())), (15, 12),
      'Twelve of them came on the same day', 'Twelve of the 15 designations so paired came on the same day as a law-enforcement action', 'The count of 15 of OFAC’s 50 designation events within seven days', 'Fifteen of the census’s 50 records of OFAC designations came within seven days')
check('Media Land: OFAC designation of Media Land, LLC and ML.Cloud, LLC (E-133), indictment of both (E-156), days between; E-156 outside the pairs',
      (ddmm(EV['E-133']['date']), 'C-112' in EV['E-133']['summary'] and 'C-113' in EV['E-133']['summary'], ddmm(EV['E-156']['date']), EV['E-156']['event_type'], 'C-112' in EV['E-156']['summary'] and 'C-113' in EV['E-156']['summary'], days(EV['E-133']['date'], EV['E-156']['date']), any(x[0] == 'E-156' for m in pairs.values() for x in m)),
      ('19/11/2025', True, '14/07/2026', 'indictment', True, 237, False),
      'The indictment of Media Land, LLC and ML.Cloud, LLC was unsealed on 14/07/2026, 237 days after OFAC designated the two companies on 19/11/2025 (E-133, E-156; Table 4.2)')
def offset_words(d):
    if d == 0: return 'same day'
    w = WORDS[abs(d)] + (' day' if abs(d) == 1 else ' days')
    return w + (' before' if d < 0 else ' after')
for o, m in pairs.items():
    r = t43[o]
    ok_ = r[1] == ddmm(EV[o]['date']) and all(f'{eid} {typ}' in r[3] and offset_words(d) in r[3] for eid, typ, d in m) and re.sub(r' \(.*\)$', '', r[2]) in label_groups(EV[o]['group'])
    check(f'Table D.6, {o}: date, group, actions and their offsets in days', ok_, True)
    note('   ' + '; '.join(f'{eid} {typ} {d:+d} days' for eid, typ, d in m))
st_pairs = [o for o in pairs if any(g in GROUPS and all(TYPE[c] == 'state' for c in members(g)) for g in label_groups(EV[o]['group']))]
check('Pairs concerning a state-linked group', len(st_pairs), 9, 'nine of the 15 concern state-linked groups')
check('E-015, E-053 and E-115: filing or return dates in their summaries',
      ('filed in Los Angeles federal court on 08/06/2018' in EV['E-015']['summary'], 'returned in June 2021' in EV['E-053']['summary'],
       all(x in EV['E-115']['summary'] + EV['E-115']['legal_authority'] for x in ('02/05/2018', '28/03/2023'))), (True, True, True),
      '(E-015, 08/06/2018), the indictment concerning TsNIIKhM (E-053, June 2021) and the indictments concerning the Shanghai Heiying group (E-115, 02/05/2018 and 28/03/2023)', '(E-015, E-053, E-115)')
check('E-113: dated to the authorisation of the seizure warrants', 'The date of this row is that of the authorisation' in EV['E-113']['summary'], True,
      'The exception is the FBI’s seizure of an account and internet domains concerning the Shanghai Heiying group (E-113), which carries the date on which the seizure warrants were authorised')


# ================================================================ 11
head(11, 'The Garantex chain (chapter 5; Figure 5.1)')
# Dated steps of the chain: the event row's date, or the date as a company row states it (summary or identification),
# or the company's date_established.
CHAIN = [('2019-11-18', 'C-064', 'est', 'The Estonian register records Garantex Europe OÜ from 18/11/2019'),
         ('2022-04-05', 'E-059', None, 'On 05/04/2022 the US designated the company under its Russia programme'),
         ('2022-04-20', 'C-064', '20/04/2022', 'Articles of association dated 20/04/2022, 15 days after the US designation'),
         ('2022-05-04', 'E-062', None, 'On 04/05/2022 the UK designated the company'),
         ('2024-03-20', 'C-064', '20/03/2024', 'The Estonian register deleted the company on 20/03/2024'),
         ('2025-02-24', 'E-111', None, 'On 24/02/2025, 341 days after the Estonian register deleted Garantex Europe OÜ'),
         ('2025-03-06', 'E-118', None, 'On 06/03/2025 the US Secret Service seized three domains'),
         ('2025-03-07', 'E-119', None, 'On 07/03/2025 the Department of Justice announced'),
         ('2025-08-14', 'E-125', None, 'the US designated the company again, now under its cyber programme'),
         ('2024-12-23', 'C-100', 'est', 'OFAC’s entry gives Grinex as established on 23/12/2024'),
         ('2024-09-02', 'C-091', 'est', 'According to OFAC’s entries, A7 LLC was established on 02/09/2024'),
         ('2024-12-13', 'C-102', 'est', 'Old Vector LLC in Kyrgyzstan on 13/12/2024'),
         ('2025-05-20', 'C-091', '20/05/2025', 'the UK designated A7 LLC on 20/05/2025'),
         ('2025-08-20', 'E-126', None, 'Grinex and Old Vector LLC on 20/08/2025'),
         ('2025-07-15', 'E-123', None, 'listed “A7 OOO” under its Moldova regime on 15/07/2025'),
         ('2025-10-23', 'E-129', None, 'On 23/10/2025 the Council listed Grinex, Old Vector LLC and A7 LLC'),
         ('2026-02-24', 'C-100', '24/02/2026', 'Australia’s listings of Grinex and Old Vector LLC took effect on 24/02/2026'),
         ('2026-06-16', 'C-097', '16/06/2026', 'The UK designated them on 16/06/2026'),
         ('2026-07-23', 'E-157', None, 'the EU listed them on 23/07/2026 under Regulation (EU) No 269/2014 (C-097, C-098; E-152, E-157)')]
for dt_, ref, how, phrase in CHAIN:
    if ref.startswith('E-'): ok_ = EV[ref]['date'] == dt_
    elif how == 'est': ok_ = CO[ref]['date_established'] == dt_
    else: ok_ = how in CO[ref]['summary'] + CO[ref]['identification']
    check(f'{ref}: {ddmm(dt_)}', ok_, True, phrase)
check('Garantex Europe OÜ: first US designation to the articles renaming it', days(CO['C-064']['date_first_designated'], '2022-04-20'), 15,
      'renamed Kihonzi Buzhaga OÜ by articles of association dated 20/04/2022, 15 days after its first US designation on 05/04/2022', 'Articles of association dated 20/04/2022, 15 days after the US designation')
check('Garantex Europe OÜ: deletion to the EU listing of “Garantex” (E-111); to the second US designation (E-125)',
      (days('2024-03-20', EV['E-111']['date']), days('2024-03-20', EV['E-125']['date'])), (341, 512),
      '341 days after the Estonian register deleted the exchange’s Estonian company, Garantex Europe OÜ', '512 days after the deletion, the US designated the company again')
check('Kihonzi Buzhaga OÜ: in the summary of C-064, not in its aliases', ('Kihonzi Buzhaga OÜ' in CO['C-064']['summary'], 'Kihonzi' in CO['C-064']['aliases']), (True, False),
      'appears in none of the list entries recorded for the company (C-064, column aliases)')
check('L-33: the register entry of 21/04/2022 ending the board member’s tenure', 'to 21/04/2022' in LI['L-33']['evidence'], True,
      'On 21/04/2022 the Estonian register entered the new name and the end of the tenure', 'uses the name the company had not carried since 21/04/2022')
check('L-37 and L-46: Companinvest OÜ’s share from 14/04/2022 ("66,66" and 66.67%)',
      ('"66,66" per cent in the list of shareholders of 14/04/2022' in LI['L-37']['evidence'], 'shareholder with 66.67% from 14/04/2022' in LI['L-46']['evidence']), (True, True),
      'The list of shareholders of 14/04/2022', 'gives Companinvest OÜ two thirds of the shares')
check('L-54: entry petition 2721456 and RIP VC INC.', ('2721456' in LI['L-54']['evidence'], LI['L-54']['name']), (True, 'RIP VC INC.'), 'filed with entry petition 2721456', 'RIP VC INC.')
check('E-059, column summary: Conti figure', 'nearly $6 million' in EV['E-059']['summary'] and 'Conti' in EV['E-059']['summary'], True, 'including nearly $6 million from the ransomware group Conti')
check('C-064, column summary: over $100 million', 'over $100 million of known Garantex transactions' in CO['C-064']['summary'], True, 'over $100 million of Garantex’s known transactions')
check('E-118: over $26 million frozen; three domains', ('over $26 million' in EV['E-118']['summary'], 'three website domain names' in EV['E-118']['summary']), (True, True),
      'froze over $26 million in cryptocurrency transactions')
e125 = [x.strip() for x in EV['E-125']['companies_named'].split(';') if x.strip()]
check('E-125: companies named (column companies_named), Garantex Europe OU first; individuals (people_named_count)',
      (len(e125) - 1, e125[0], EV['E-125']['people_named_count']), (5, 'Garantex Europe OU', '3'), 'designated five further companies: Grinex, A7 LLC, A7 Agent, A71 and Old Vector LLC. It also designated three Garantex executives')
check('E-125, column summary: InDeFi Bank (C-101) and Exved (C-099), outside the census', all(x in EV['E-125']['summary'] for x in ('(C-101)', '(C-099)')) and {'C-099', 'C-101'} <= set(OUT), True,
      'two entities outside the census, InDeFi Bank and Exved (E-125; Table D.5)')
check('E-119: individuals charged', sorted(set(re.findall(r'P-\d{3}', EV['E-119']['summary']))), ['P-178', 'P-179'], 'identified by person code only as P-178 and P-179')
check('P-178 among the executives of E-125', 'P-178' in EV['E-125']['summary'], True, 'The individual identified as P-178 is among the three Garantex executives that the US designated on 14/08/2025 (E-125)')
UKF = ['L-35', 'L-45', 'L-50', 'L-67', 'L-68', 'L-69', 'L-70', 'L-72']
check('Links of the UK’s statements of reasons for firms serving Garantex, Grinex or A7: firms (column name); countries (column country)',
      (len({LI[l]['name'] for l in UKF}), sorted({LI[l]['country'] for l in UKF})), (7, sorted(['GE', 'PA', 'SV', 'AE', 'KG', 'NG', 'RU'])),
      'Seven are cited for services to or association with Garantex, Grinex or A7 LLC', 'Arvix LLC, registered in Georgia', 'Nueva Cryptologia, registered in El Salvador', 'Huobi Global S.A., registered in Panama', 'Gimli Trade LLC-FZ, registered in the United Arab Emirates', 'KIFIKO LLC, registered in Kyrgyzstan', 'Pilot Finance Limited, registered in Nigeria', 'Trace Road LLC, registered in Russia', '(L-35, L-45, L-50, L-67 to L-70, L-72')
check('Each of those links rests on a UK statement (column evidence)', all("UK" in LI[l]['evidence'] for l in UKF), True)
check('Huobi Global S.A.: L-45 and L-68', (LI['L-45']['name'], LI['L-68']['name'], ids(LI['L-45']['linked_company']), ids(LI['L-68']['linked_company'])),
      ('HUOBI GLOBAL S.A.', 'HUOBI GLOBAL S.A.', ['C-064'], ['C-091']), '(L-45, L-68)')
check('C-091, column summary: two further firms of the UK notice of 26/05/2026', all(x in CO['C-091']['summary'] for x in ('Alistera Limited', 'Limited Liability Company "Diamond Estate"', '"persons within the A7 network"', '26/05/2026')), True,
      'The other two, designated by the UK on 26/05/2026, are Alistera Limited and Limited Liability Company “Diamond Estate”, both with addresses in Moscow', 'The census therefore names the two firms only in its summary of A7 LLC')
check('Firms in UK statements: seven of the links and two of the C-091 summary', len({LI[l]['name'] for l in UKF}) + 2, 9, 'None of the nine firms is designated under a cyber programme')
check('C-081, column summary: Garantex named in Treasury’s designation of Cryptex', 'Garantex' in CO['C-081']['summary'], True, 'Treasury’s designation of Cryptex on 26/09/2024 names Garantex')
check('Grinex and Old Vector: programmes', [CO[c]['programmes'] for c in ('C-100', 'C-102')], ['US-CYB; GB-RUS; AU-RUSSIA; EU-UKR'] * 2,
      'The UK and Australia designate both under their Russia regimes, and the EU under Regulation (EU) No 269/2014, one of its Russia- and Ukraine-related regimes (C-100, C-102; E-126, E-129, E-142)')
gx = members('Garantex')
check('Garantex group: companies holding a cyber designation of the UK, the EU or Australia (column programmes)', [c for c in gx if re.search(r'GB-CYB|EU-CYB|AU-CYB', CO[c]['programmes'])], [],
      'A screen of the four governments’ cyber-programme entries therefore finds the chain only on the US list', 'The United Kingdom, the European Union and Australia designate none of them under a cyber programme')
check('Chapter 5, Bottom Line: the chain’s six companies, by name (companies sheet, column name_as_listed)',
      [CO[c]['name_as_listed'] for c in ('C-064', 'C-100', 'C-091', 'C-097', 'C-098', 'C-102')],
      ['GARANTEX EUROPE OU', 'GRINEX', 'A7 LIMITED LIABILITY COMPANY', 'A7 AGENT LIMITED LIABILITY COMPANY', 'A71 LIMITED LIABILITY COMPANY', 'OLD VECTOR LLC'],
      'Besides Garantex Europe OÜ and Grinex, the chain takes in A7 LLC, A7 Agent and A71, all registered in Russia, and Old Vector LLC')
check('Chapter 5: A7 LLC, A7 Agent and A71 registered in Russia; designating governments of the six (column designating_governments)', ([CO[c]['country_of_registration'] for c in ('C-091', 'C-097', 'C-098')], [c for c in ('C-064', 'C-100', 'C-091', 'C-097', 'C-098', 'C-102') if 'AU' in CO[c]['designating_governments']], all('UK' in CO[c]['designating_governments'] and 'EU' in CO[c]['designating_governments'] for c in ('C-064', 'C-100', 'C-091', 'C-097', 'C-098', 'C-102'))), (['RU', 'RU', 'RU'], ['C-100', 'C-102'], True),
      'all registered in Russia', 'The UK acts against all six under its Russia regime and the EU under Regulation (EU) No 269/2014', 'Australia acts against two, Grinex and Old Vector LLC, under its Russia regime')
check('Chapter 5: the six under the UK Russia regime and the EU Regulation (EU) No 269/2014 (column programmes, GB-RUS and EU-UKR)', all('GB-RUS' in CO[c]['programmes'] and 'EU-UKR' in CO[c]['programmes'] for c in ('C-064', 'C-100', 'C-091', 'C-097', 'C-098', 'C-102')), True,
      'The UK acts against all six under its Russia regime and the EU under Regulation (EU) No 269/2014')
check('Chapter 5: Grinex, established to the seizures and to its designation; deletion to the second US designation', (days(CO['C-100']['date_established'], EV['E-118']['date']), days(CO['C-100']['date_established'], EV['E-125']['date']), days('2024-03-20', EV['E-125']['date'])), (73, 234, 512),
      'established on 23/12/2024, 73 days before the seizures of Garantex’s domains and servers on 06/03/2025', 'The US designated Grinex on 14/08/2025, 234 days after its establishment', '512 days after the Estonian register deleted Garantex Europe OÜ')
check('Garantex group: companies (Annex A)', len(gx), 6, 'The US designated all six companies under its cyber programme on 14/08/2025', 'The United Kingdom, the European Union and Australia designate none of them under a cyber programme')
check('Garantex group: first US cyber designation (frame sheet)', sorted({us_cyb_first[c] for c in gx}), ['2025-08-14'], 'The US designated all six companies under its cyber programme on 14/08/2025')
check('Garantex group: EU programmes include the Moldova regime (EU-MDA)', [c for c in gx if 'EU-MDA' in CO[c]['programmes']], ['C-091'], 'The EU also acts against A7 LLC under its Moldova regime')


# ================================================================ 12
head(12, 'The Aeza chain: dates and intervals (chapter 6; Table 9.1; Annex C, Table C.3)')
A1D, A2D = CO['C-093']['date_first_designated'], CO['C-110']['date_first_designated']   # first and second designation (section 6.1)
check('Aeza Group LLC: first designated; Hypercore Ltd: designated (companies sheet)', (ddmm(A1D), ddmm(A2D)), ('01/07/2025', '19/11/2025'),
      'On 01/07/2025 the US designated Aeza Group LLC', 'On 19/11/2025 Treasury stated')
check('Aeza International designated by the UK (E-128); Aeza Group LLC by the UK (E-135)', (ddmm(EV['E-128']['date']), ddmm(EV['E-135']['date'])), ('19/09/2025', '19/11/2025'),
      'the UK designated Aeza International on 19/09/2025 and Aeza Group LLC on 19/11/2025')
L73 = LI['L-73']['evidence']
L73_STATEMENTS = ('created on 26/04/2025 and 22/06/2025', 'created on 16/12/2024 as ws1', 'from 31/12/2024', 'until 30/07/2026', 'created on 08/07/2025, as AezaNet',
          'HYPERCORE-NL from 10/10/2025', '"Hypercore Ltd" from 18/12/2025', 'HyperCore-Network from 25/12/2025', 'RT from 09/01/2026', 'NetCrafters on 03/02/2026',
          '(30/11/2025)', '12:59:03 to 12:59:21 UTC on 26/05/2026', 'hypcore-mnt from 16:20 to 16:23 UTC on 03/02/2026', 'from 24/04/2026 to 27/04/2026', 'from 05/03/2026, until 30/07/2026',
          '19 on 24/04/2026', 'four on 27/04/2026', 'show 103 that carried Aeza or Hypercore', '56 of the 103 took ORG-NO63-RIPE on 03/02/2026', '13 from 16:20:29 to 16:20:32 UTC', '43 from 16:37:54 to 16:41:03 UTC')
for n in L73_STATEMENTS:
    has(L73, n, what='L-73')
check('L-73, column evidence: the dates and counts of the four objects and of the 103 (21 statements)', all(n in L73 for n in L73_STATEMENTS), True,
      'Of the 194 address objects', '103 of them carried such records in earlier versions',
      '56 objects took NetCrafters OÜ’s organisation seconds or minutes after a maintainer of each was entered', 'hypcore-mnt for 13 and rt-monster-mnt for 43',
      '56 took NetCrafters OÜ’s organisation on 03/02/2026, each while one of the object’s own maintainers was in NetCrafters OÜ’s mnt-ref. That ground rests on 13 of the 56. They took the organisation after hypcore-mnt was entered in the mnt-ref, and on Assumption 4 hypcore-mnt then acted for those who controlled Hypercore Ltd. The US Treasury says that Aeza Group used Hypercore Ltd to move its IP infrastructure after the US designated Aeza Group LLC on 01/07/2025. The other 43')
# Intervals between the dates of the companies sheet, L-73 and the dates that chapter 6 and Table C.3 give for the RIPE Database.
IV = [('Hypercore Ltd incorporated after the first designation (C-110, date_established)', days(A1D, CO['C-110']['date_established']), 2,
       ['Hypercore Ltd was incorporated in the UK on 03/07/2025, two days after', 'on 03/07/2025, two days after the first designation']),
      ('213.176.67[.]0/24 created as AezaNet (08/07/2025, L-73) after the first designation; after Hypercore’s incorporation',
       (days(A1D, '2025-07-08'), days(CO['C-110']['date_established'], '2025-07-08')), (7, 5), ['seven days after the first designation and five after']),
      ('HYPERCORE-NL (10/10/2025, L-73) before the second designation', days('2025-10-10', A2D), 40,
       ['The renaming, 40 days before the US listed Hypercore Ltd', 'was renamed HYPERCORE-NL 40 days before the US designated Hypercore Ltd', 'It was renamed HYPERCORE-NL on 10/10/2025, 40 days before Hypercore’s designation']),
      ('Description “Hypercore Ltd” (18/12/2025, L-73) after the second designation', days(A2D, '2025-12-18'), 29, ['“Hypercore Ltd” from 18/12/2025, 29 days after that designation']),
      ('HyperCore-Network (25/12/2025, L-73) after Hypercore’s dissolution (23/12/2025, C-110)', days('2025-12-23', '2025-12-25'), 2, ['renamed HyperCore-Network on 25/12/2025, two days after Hypercore’s dissolution']),
      ('104.238.29[.]0/24 renamed NetCrafters (30/07/2026, L-73) after the first and the second designation', (days(A1D, '2026-07-30'), days(A2D, '2026-07-30')), (394, 253),
       ['on 30/07/2026, 394 days after the first designation and 253 after the second', 'carried names containing “Aeza” for up to 394 days after the first designation']),
      ('NetCrafters OÜ’s organisation object (30/11/2025, L-73) after the second designation', days(A2D, '2025-11-30'), 11, ['was created on 30/11/2025, 11 days after the second designation']),
      ('NetCrafters OÜ registered (22/04/2025, Estonian register) before the first designation', days('2025-04-22', A1D), 70, ['registered in Estonia on 22/04/2025, 70 days before the first designation']),
      ('aeza-mnt added to Datavice’s mnt-ref (26/02/2026, C-109) after its designation', days(CO['C-109']['date_first_designated'], '2026-02-26'), 99,
       ['On 26/02/2026, 99 days after the US designated Datavice MCHJ', 'first listed aeza-mnt, a maintainer named for Aeza, 99 days after Datavice MCHJ’s designation']),
      ('Datavice: LIR object (17/07/2025, C-109) and IPv6 allocation (18/07/2025, C-109) after establishment',
       (days(CO['C-109']['date_established'], '2025-07-17'), days(CO['C-109']['date_established'], '2025-07-18')), (14, 15),
       ['LIR organisation object, the one it holds as a member of the RIPE NCC, 14 days after establishment; IPv6 allocation 15 days after', 'Datavice MCHJ became a registry member of the RIPE NCC 14 days later']),
      ('Companies House removed Hypercore’s addresses (28/10/2025, C-110) before the designation; Gazette notice (11/11/2025, C-110) before it',
       (days('2025-10-28', A2D), days('2025-11-11', A2D)), (22, 8),
       ['Twenty-two days before the listing, Companies House removed the addresses', 'Companies House removed the registered office and service addresses in Hypercore’s application for incorporation 22 days', 'eight days after the notice', 'strike-off eight days before that designation']),
      ('Hypercore Ltd designated to dissolved (23/12/2025, C-110)', days(A2D, '2025-12-23'), 34, ['34 days after the US designated it on 19/11/2025']),
      ('Aeza Group LLC’s LIR object (29/12/2025) after the second designation', days(A2D, '2025-12-29'), 40, ['on 29/12/2025, 40 days after the second designation']),
      ('Media Land LLC listed by the EU (E-153) to the RIPE NCC’s restriction remark (03/09/2026)', days(EV['E-153']['date'], '2026-09-03'), 52, ['and 52 days after the EU listed it on 13/07/2026']),
      ('AS211522 registered again (10/07/2025) after the first designation', days(A1D, '2025-07-10'), 9, ['registered again nine days after the first designation']),
      ('AS203273 (03/12/2025) after NetCrafters OÜ’s organisation object (30/11/2025)', days('2025-11-30', '2025-12-03'), 3, ['on 03/12/2025, three days after its organisation object']),
      ('IPv6 assignments announced by NetCrafters OÜ’s network (04/06/2026) after they took its name (26/05/2026, L-73)', days('2026-05-26', '2026-06-04'), 9, ['since 04/06/2026, nine days after they took NetCrafters OÜ’s name']),
      ('213.176.67[.]0/24 and 104.238.29[.]0/24 still announced on 26/10/2026, after taking the organisation (03/02/2026 and 01/08/2026)',
       (days('2026-02-03', '2026-10-26'), days('2026-08-01', '2026-10-26')), (265, 86), ['265 days after 213.176.67[.]0/24 took NetCrafters OÜ’s organisation and 86 days after 104.238.29[.]0/24 did']),
      ('Aeza’s feed of 22/09/2026, after objects took the organisation (01/08/2026 to 03/02/2026)', (days('2026-08-01', '2026-09-22'), days('2026-02-03', '2026-09-22')), (52, 231),
       ['On that day they had been under NetCrafters OÜ’s organisation for 52 to 231 days']),
      ('AS210644 announcements to 26/10/2026 after the first designation', days(A1D, '2026-10-26'), 482, ['and still 360 in the two weeks up to 26/10/2026, 482 days later', 'It still announced 360 in the two weeks up to 26/10/2026, the latest period read and 482 days after the designation']),
      ('AS210644 transferred to Aeza International (18/09/2023) after its incorporation (C-094, date_established)', days(CO['C-094']['date_established'], '2023-09-18'), 17,
       ['17 days after Aeza International’s incorporation'])]
for what, v, e_, ph in IV:
    check(what, v, e_, *ph)
check('C-109, column summary: LIR object of 17/07/2025, allocation of 18/07/2025, mnt-ref of 26/02/2026',
      all(x in CO['C-109']['summary'] for x in ('created on 17/07/2025', 'created on 18/07/2025', 'on 26/02/2026, with nine other maintainers')), True,
      'aeza-mnt and nine other maintainers were added to the mnt-ref')
check('C-110, column summary: acts of 28/10/2025 and 11/11/2025; section 1002A',
      all(x in CO['C-110']['summary'] for x in ('On 28/10/2025 Companies House', 'published on 11/11/2025', 'section 1002A')), True,
      'On 28/10/2025 Companies House removed from the public register', 'On 11/11/2025 it published the First Gazette notice')
check('C-110: sole director holding 75% or more of the shares', 'a sole director from that date who also held 75% or more of the shares' in CO['C-110']['summary'], True,
      'It had a sole director, who held 75% or more of its shares')
check('C-095 and C-096: established; owned by Aeza Group (column summary)', ([ddmm(CO[c]['date_established']) for c in ('C-096', 'C-095')], all('100% owned by Aeza Group' in CO[c]['summary'] for c in ('C-095', 'C-096'))),
      (['23/07/2024', '27/09/2024'], True), '23/07/2024 as the date of establishment of Cloud Solutions LLC', '27/09/2024 as that of Aeza Logistic LLC', '“100% owned by Aeza Group”')
check('Smart Digital Ideas DOO and Aeza International: years of establishment', [CO[c]['date_established'][:4] for c in ('C-114', 'C-094')], ['2022', '2023'],
      'dates from 2022 and Aeza International, Ltd. from 2023')
check('E-133: Hypercore, Datavice and Smart Digital Ideas designated on 19/11/2025', (ddmm(EV['E-133']['date']), all(c in EV['E-133']['summary'] for c in ('C-109', 'C-110', 'C-114'))),
      ('19/11/2025', True), 'the day the US designated Hypercore Ltd, Smart Digital Ideas DOO and Datavice MCHJ')
check('Aeza group: companies the EU designated (column designating_governments)', [c for c in members('Aeza Group') if 'EU' in gov_set(c)], [],
      'The EU has listed no company of Aeza Group')


# ================================================================ 13
head(13, 'Companies tied to scam compounds (chapter 7; Table 11.1)')
SCAM = [c for c in CO if TYPE[c] == 'scam']
check('Companies tied to scam compounds; with a US cyber designation (programmes holding US-CYB); registered in Cambodia; in Thailand; in Myanmar (column country_of_registration)',
      (len(SCAM), sum('US-CYB' in CO[c]['programmes'] for c in SCAM), sum(CO[c]['country_of_registration'] == 'KH' for c in SCAM),
       [c for c in SCAM if CO[c]['country_of_registration'] == 'TH'], [c for c in SCAM if CO[c]['country_of_registration'] == 'MM']), (32, 32, 30, ['C-106'], ['C-107']),
      'the US has designated under its cyber programme 32 companies tied to scam compounds: 30 registered in Cambodia, one in Thailand and one in Myanmar', 'The report classes all 32 companies as tied to scam compounds', 'From 08/09/2025 the US designated under its cyber programme 32 companies tied to scam compounds')
check('Scam-compound groups', sorted({GROUP[c] for c in SCAM}), sorted([G_CAM1, G_CAM2, G_DKBA]), 'three scam-compound groups')
cam = [c for c in SCAM if GROUP[c] in (G_CAM1, G_CAM2)]
check('Companies of the Bavet and Sihanoukville network (E-127), of the DKBA network (E-131) and of the Crown Resorts network (E-149); dates of the three actions; names of the two DKBA companies',
      (sum(GROUP[c] == G_CAM1 for c in cam), len(members(G_DKBA)), sum(GROUP[c] == G_CAM2 for c in cam), [ddmm(EV[e]['date']) for e in ('E-127', 'E-131', 'E-149')],
       [CO[c]['name_as_listed'] for c in ('C-106', 'C-107')]),
      (6, 2, 24, ['08/09/2025', '12/11/2025', '23/04/2026'], ['TRANS ASIA INTERNATIONAL HOLDING GROUP THAILAND COMPANY LIMITED', 'TROTH STAR COMPANY LIMITED']),
      'On 08/09/2025 it designated six companies of the Cambodian scam-compound network of Bavet and Sihanoukville (E-127)', 'On 12/11/2025 it designated two companies tied to the armed group Democratic Karen Benevolent Army: Trans Asia International Holding Group Thailand Company Limited, registered in Thailand, and Troth Star Company Limited, registered in Myanmar (E-131)', 'On 23/04/2026 it designated 24 companies of the Cambodian scam-compound network of Crown Resorts and associates (E-149)')
check('Of the 30, under section 1(a)(iii)(D); under 1(a)(iii)(C)', (len(OWNER_D), len(cam) - len(OWNER_D)), (20, 10),
      'Twenty of the 30 Cambodian companies', 'The other ten Cambodian companies are designated under section 1(a)(iii)(C)', 'Twenty of the 30 registered in Cambodia are designated as owned or controlled by')
check('Of the 30 Cambodian companies, designated in E-149 (Crown Resorts group, all first designated on 23/04/2026)',
      (sum(GROUP[c] == G_CAM2 for c in cam), {CO[c]['date_first_designated'] for c in members(G_CAM2)} == {EV['E-149']['date']}), (24, True))
check('Designated by the UK first, on 07/12/2023 (E-081)', sorted(c for c in SCAM if CO[c]['date_first_designated'] == '2023-12-07'), ['C-068', 'C-069', 'C-070'],
      'The UK had designated three of the ten Cambodian companies of section 1(a)(iii)(C) on 07/12/2023 under its Global Human Rights regime (E-081)', 'T C Capital Co Ltd (C-070); Heng He Casino for Heng He Bavet Property Co Ltd (C-068); and K.B. Hotel for K B Hotel Co Ltd (C-069)')
check('E-081: names designated', EV['E-081']['companies_named'], 'GOLDEN SUN SKY ENTERTAINMENT CO., LTD.; HENG HE CASINO; K.B. HOTEL',
      'Golden Sun Sky Entertainment Co., Ltd. for T C Capital Co Ltd (C-070); Heng He Casino for Heng He Bavet Property Co Ltd (C-068); and K.B. Hotel')
DESC = {'banks': ['C-103', 'C-122', 'C-128'], 'water and electricity': ['C-123', 'C-133', 'C-135', 'C-136'], 'hotels': ['C-127', 'C-134', 'C-139'],
        'other businesses': ['C-104', 'C-119', 'C-120', 'C-124', 'C-129', 'C-130', 'C-132', 'C-138', 'C-141', 'C-142']}
check('Section 7.1 and Annex A: the businesses listed are the 20 designated under section 1(a)(iii)(D)', sorted(sum(DESC.values(), [])), sorted(OWNER_D),
      'Besides the three banks, four water and electricity companies and three hotel and accommodation businesses',
      'three are banks. Treasury’s releases call HH Bank', 'HH Bank Cambodia PLC (C-103)', 'Anco Specialized Bank Ltd (C-122)', 'Heng Feng Cambodia Bank PLC (C-128)', 'Four are water and electricity companies', '(C-123)', '(C-133)', '(C-135)', '(C-136)', 'Three are hotels and accommodation', '(C-127)', '(C-134)', '(C-139)',
      'Of the remaining ten of the 20', '(C-104)', '(C-119)', '(C-120)', '(C-124)', '(C-129)', '(C-130)', '(C-132)', '(C-138)', '(C-141)', '(C-142)')
check('Banks designated under section 1(a)(iii)(D)', DESC['banks'], ['C-103', 'C-122', 'C-128'], 'Among them are three Cambodian banks, HH Bank Cambodia PLC, Anco Specialized Bank Ltd and Heng Feng Cambodia Bank PLC', '(section 7.1; C-103, C-122, C-128; C-123, C-133, C-135, C-136)')
check('K B Hotel (C-069): among the ten Cambodian companies designated under section 1(a)(iii)(C), not (D); Nan Tian (C-137) likewise (Annex A, T13r130)',
      ('C-069' not in OWNER_D and 'C-137' in E149_C, 'K B Hotel Co Ltd (C-069)' in EV['E-127']['summary'], 'Nan Tian (C-137)' in EV['E-149']['summary']), (True, True, True),
      'The UK had designated three of the ten Cambodian companies of section 1(a)(iii)(C)', 'and K.B. Hotel for K B Hotel Co Ltd (C-069)')
check('C-139: owned or controlled by, or acting for, P-207 and P-211', 'owned or controlled by, or acting for, P-207 and P-211' in CO['C-139']['summary'], True,
      'For Xihu Resort Hotel Co Ltd (C-139), a.k.a. Xi Hu International Hotel Co Ltd, the sector is drawn from its names in OFAC’s entry. Treasury also says that the company operates a Sihanoukville casino')
check('Table 11.1: Cambodian companies in two actions; under section 1(a)(iii)(D)', (len(cam), len({e for c in cam for e in ('E-127', 'E-149') if c in EV[e]['summary']}), len(OWNER_D)), (30, 2, 20),
      'The US actions of 08/09/2025 and 23/04/2026 designated 30 Cambodian companies tied to scam compounds. Twenty of them')


# ================================================================ 14
head(14, 'The 19 companies whose register was read (Part 2; section 8.1; Table 8.1; Figure 8.1; section 2.9; Annex D.5)')
REG = [c for c in CO if CO[c]['register_searched'] == 'Y']
check('Companies whose register was read (column register_searched Y); the others', (len(REG), len(CO) - len(REG)), (19, 117),
      'Chapter 8 rests on the 19 of the 136 companies whose register was read', 'Of the 136 companies, 117 are outside the EU, EEA, UK and Serbian company registers',
      'for the 117 companies outside the EU, EEA, UK and Serbian company registers', 'GAP-01 asks what company registers record for the 117 companies')
check('Their groups; their types', (len({GROUP[c] for c in REG}), len({TYPE[c] for c in REG})), (9, 5), 'They belong to nine of the census’s 47 groups and to five of its nine types')
T81 = table('Company', 'Register', 'First designated')
t81 = {r[0][:5]: r for r in T81[1:]}
check('Table 8.1: rows', sorted(t81), sorted(REG), 'Table 8.1. The 19 companies whose register was read.')
# The register's country is country_of_registration, except C-023, a Seychelles company with a branch in the Czech register.
check('Table 8.1, column Register: rows that differ from country_of_registration', [c for c in REG if t81[c][1][:2] != CO[c]['country_of_registration']], ['C-023'])
check('C-023: country of registration; register read', (CO['C-023']['country_of_registration'], t81['C-023'][1]), ('SC', 'CZ (branch of a Seychelles company)'),
      'CZ (branch of a Seychelles company)')
check('Countries of the registers read', len({t81[c][1][:2] for c in REG}), 10, 'the registers of the ten countries of Table 8.1')
check('Table 8.1, column First designated: rows that differ from date_first_designated', [c for c in REG if t81[c][2] != ddmm(CO[c]['date_first_designated'])], [])
removed19 = sorted(c for c in REG if CO[c]['date_delisted'])
check('Table 8.1, column List record: rows "Removed on 13/03/2026 (E-144)" are those with date_delisted 13/03/2026',
      sorted(c for c in REG if t81[c][4] == 'Removed on 13/03/2026 (E-144)'), [c for c in removed19 if CO[c]['date_delisted'] == '2026-03-13'])
still = sorted(c for c in REG if t81[c][4] == 'Still listed on 02/10/2026')
check('Table 8.1, column List record: rows "Still listed on 02/10/2026", as the summaries state', [c for c in still if 'still listed on 02/10/2026' in CO[c]['summary'].lower()], still)
check('Of the 19, designated by the US; by the UK, the EU or Australia (column designating_governments)',
      (sum('US' in gov_set(c) for c in REG), sum(bool(gov_set(c) - {'US'}) for c in REG)), (18, 3),
      'The US has designated 18 of the 19', 'The UK has designated three of them: Garantex Europe OÜ; XHOST Internet Solutions LP; and Aeza International, Ltd.')
check('Table 8.1 caption: of the 19, designated by the US under its cyber programme and not removed (columns designating_governments, programmes, date_delisted)', sum('US' in gov_set(c) and 'US-CYB' in CO[c]['programmes'] and not CO[c]['date_delisted'] for c in REG), 14,
      'All 14 of the 19 that the US designated and did not remove were on the SDN List of 18/09/2026')
check('Table 9.1: Intellexa S.A. director-manager resigned 74 days before designation (column summary)', ('resigned on 22/12/2023' in CO['C-074']['summary'], days('2023-12-22', CO['C-074']['date_first_designated'])), (True, 74),
      'Intellexa S.A.: director-manager resigned 74 days before the US designation of 05/03/2024 (C-074)')
check('Of the 19, without a date_established (Figure 8.1 line starting at the first designation)', [c for c in REG if not CO[c]['date_established']], ['C-023'],
      'Linburg Industries Ltd. (C-023) is registered in the Seychelles and has no date in column date_established, so its line starts on its first designation')
acc = sorted(CO[c]['date_accessed'] for c in REG)
note('id     register  established  first designated  removed from a list  name as listed')
for c in REG:
    r_ = CO[c]
    note(f"{c}  {t81[c][1][:2]:8s}  {ddmm(r_['date_established']) if r_['date_established'] else '-':11s}  {ddmm(r_['date_first_designated']):16s}  {ddmm(r_['date_delisted']) if r_['date_delisted'] else '-':19s}  {r_['name_as_listed']}")
check('Days of access of the 19 rows (column date_accessed)', (ddmm(acc[0]), ddmm(acc[-1])), ('29/08/2026', '18/09/2026'), 'For the 19 companies registered or holding a registered branch in the EU, EEA, UK and Serbian company registers, those days run from 29/08/2026 to 18/09/2026')


# ================================================================ 15
head(15, 'How seven companies ended, and four kinds of divergence (sections 8.2 to 8.4; key judgement KJ-D; Table D.4)')
# How each ended, with the words of its summary that state it.
END = {'C-014': ('owner', '2021-12-07', ['deleted on 07/12/2021', "dissolved from 17/12/2020 by its partner's decision"]),
       'C-061': ('register', '2024-03-13', ['deleted on 13/03/2024 for failure to submit its annual report']),
       'C-064': ('register', '2024-03-20', ['deleted on 20/03/2024 for failure to submit its annual report']),
       'C-094': ('register', '2026-03-24', ['dissolved by compulsory strike-off on 24/03/2026', 'default address on 27/11/2025', 'filed on 06/01/2026']),
       'C-110': ('register', '2025-12-23', ['section 1002A']),
       'C-072': ('not settled', '2024-04-22', ['deleted on 22/04/2024, upon request']),
       'C-059': ('not settled', '2022-11-29', ['excluded from the Commercial Register on 29/11/2022', 'prohibition on conducting transactions until 29/11/2022'])}
for c, (how, dt_, needles) in END.items():
    has(CO[c]['summary'], *needles, what=c)
    note(f'{c} {t81[c][1][:2]} ended {ddmm(dt_)} [{how}]')
has(CO['C-110']['summary'] + CO['C-110']['identification'] + CO['C-110']['other_sources'], '23/12/2025', what='C-110 dissolution')
check('Companies ended in the register, by how', dict(C.Counter(v[0] for v in END.values())), {'owner': 1, 'register': 4, 'not settled': 2},
      'Seven of the 19 companies have ended in their registers', 'Seven of the 19 have ended in their registers', 'one by an act of its owner, four by an act of the register and two in circumstances', 'All seven of the 19 that have ended were on the SDN List on 26/10/2026')
check('Companies with no end recorded', len(REG) - len(END), 12, 'For the other 12 of the 19 the registers record no end')
check('KJ-D: of the 19 on the SDN List (US-designated, not removed), those not ended in their registers (the other seven)',
      sorted(c for c in REG if 'US' in gov_set(c) and 'US-CYB' in CO[c]['programmes'] and not CO[c]['date_delisted'] and c not in END),
      ['C-023', 'C-042', 'C-057', 'C-073', 'C-074', 'C-075', 'C-114'])
check('Ended companies: groups', len({GROUP[c] for c in END}), 5, 'The seven belong to five groups', 'the assessment rests on the seven of the 19 that have ended in their registers, and these belong to only five groups', 'the seven belong to only five groups', 'the seven ended companies belong to only five groups', 'The five groups are the Divetechnoservices evasion network')
check('Ended companies: summaries ending "It was still listed on the SDN List on 26/10/2026."; date_delisted empty',
      [c for c in END if 'It was still listed on the SDN List on 26/10/2026.' in CO[c]['summary'] and not CO[c]['date_delisted']], list(END),
      'were on the SDN List on 26/10/2026 (C-014, C-059, C-061, C-064, C-072, C-110, C-094', 'all seven were on the SDN List on 26/10/2026')
check('Table 8.1: ended companies are the rows "On the SDN List on 26/10/2026"', sorted(c for c in REG if t81[c][4].startswith('On the SDN List on 26/10/2026')), sorted(END))
check('Lacno s.r.o.: designated to its partner’s decision (17/12/2020)', days(CO['C-014']['date_first_designated'], '2020-12-17'), 849, '849 days after its designation')
check('Aeza International: designated to dissolved', days(CO['C-094']['date_first_designated'], '2026-03-24'), 266, 'on 24/03/2026, 266 days after the US designated it on 01/07/2025')
check('Cytrox Holdings: designated to deleted', days(CO['C-072']['date_first_designated'], '2024-04-22'), 48, '48 days after the US designated it on 05/03/2024')
check('Chatextech SIA: decision of the State Revenue Service on the day of designation', ('a decision of 08/11/2021' in CO['C-059']['summary'], ddmm(CO['C-059']['date_first_designated'])), (True, '08/11/2021'),
      'a decision of 08/11/2021, the day the US designated the company, suspending its economic activity')
check('Izibits OÜ: authorisation withdrawn on the day of designation', ('withdrew an authorisation from Izibits OÜ on 08/11/2021' in CO['C-061']['summary'], ddmm(CO['C-061']['date_first_designated'])),
      (True, '08/11/2021'), 'withdrew an authorisation from Izibits OÜ, a company of the Chatex network, on 08/11/2021, the day the US designated that company')
check('Aeza International: accounts and confirmation statement filed', all(x in CO['C-094']['summary'] for x in ('filed on 17/04/2025', 'on 09/06/2025')), True,
      'accounts on 17/04/2025 and a confirmation statement on 09/06/2025')
# Finnish companies: last end of an entry in the tax registers, from the Finnish Business Information System sentence of each summary.
def tax_end(c):
    s_ = CO[c]['summary']
    sent = s_[s_.index('The Finnish Business Information System records'):].split('. ')[0]
    sent = re.sub(r'postal address as not known from \d\d/\d\d/\d{4}', '', sent)
    return max(dmy(x) for x in re.findall(r'\d\d/\d\d/\d{4}', sent))
FI = sorted(c for c in REG if CO[c]['country_of_registration'] == 'FI')
check('Finnish companies of the 19', FI, ['C-037', 'C-038', 'C-042', 'C-043', 'C-063'])
fin_removed = {c: days(tax_end(c), CO[c]['date_delisted']) for c in FI if CO[c]['date_delisted']}
note('last end of a tax-register entry:', ', '.join(f'{c} {ddmm(tax_end(c))}' for c in FI))
check('Finnish companies removed from the SDN List on 13/03/2026: days after the last end of a tax-register entry, least and most',
      (sorted(fin_removed), min(fin_removed.values()), max(fin_removed.values())), (['C-037', 'C-038', 'C-043', 'C-063'], 1095, 1260),
      'as ending between 30/09/2022 and 14/03/2023, 1,260 to 1,095 days before their removal')
check('Optima Freight Oy (C-042): not removed; linked to Divetechnoservices (C-010) in its entry', (CO['C-042']['date_delisted'], 'links it to Divetechnoservices (C-010)' in CO['C-042']['summary']),
      ('', True), 'Not among the removals of 13/03/2026')
check('The four removed: linked to P-079 (column summary)', all('P-079' in CO[c]['summary'] for c in fin_removed), True, 'The removals match the links of the four companies’ SDN List entries to P-079')
check('E-144: Federal Register notice of 07/04/2026; no reason stated', ('07/04/2026' in EV['E-144']['summary'] + CO['C-038']['summary']), True,
      'the Federal Register notice of 07/04/2026 states a reason')
check('Intellexa S.A.: suspensions in the register’s list; the notice of 18/10/2025 not in it; lifted 05/03/2026; again on 02/06/2026',
      all(x in CO['C-074']['summary'] for x in ('14/10/2023, 21/03/2024, 16/12/2024 and 11/12/2025', '18/10/2025 (announcement no. 5601458), which its list of suspensions does not carry', '05/03/2026', '02/06/2026')),
      True, 'registration suspended on 14/10/2023, 21/03/2024, 16/12/2024 and 11/12/2025', 'GEMI announcement no. 5601458, not in the register’s list of suspensions')
check('Intellexa S.A.: first suspension to the US designation', days('2023-10-14', CO['C-074']['date_first_designated']), 143, 'The Greek register’s first suspension of Intellexa S.A. for unpublished accounts also came before the company’s designation: on 14/10/2023, 143 days before the US designation of 05/03/2024')
check('Intellexa Limited and Thalestris Limited: last annual return 30/09/2022; next due 30/09/2023 (column summary)',
      all('give 30/09/2022 as the date of its last annual return, 30/09/2023 as its next annual return date' in CO[c]['summary'] for c in ('C-073', 'C-075')), True,
      'give 30/09/2022 as the date of their last annual return')
check('Finnish freight companies: managing director recorded from formation (column summary)', all('P-079 as managing director' in CO[c]['summary'] for c in ('C-037', 'C-038', 'C-042', 'C-043')), True,
      'The Finnish Trade Register records P-079 as managing director of ACEX Oy, GCH Finland Oy, Optima Freight Oy and Unicum Trade Oy, from each company’s formation')


# ================================================================ 16
head(16, 'Companies and resources set up or renamed around a designation (chapter 9; key judgement KJ-A; Table 9.1; Annex D.3, Table D.1)')
SETUP = ['C-063', 'C-100', 'C-109', 'C-110']     # companies formed after a designation that a government states were set up or used to continue a business
lag = {c: days(CO[c]['date_established'], CO[c]['date_first_designated']) for c in SETUP}
note('registration or establishment to designation:', ', '.join(f'{c} {v} days' for c, v in lag.items()))
check('The four: registration or establishment to designation, least and most (columns date_established and date_first_designated)', (min(lag.values()), max(lag.values())), (139, 552),
      'The US listed the new companies 139 to 552 days after their registration or establishment')
check('Groups of the four', [GROUP[c] for c in SETUP], ['Optima Freight companies', 'Garantex', 'Aeza Group', 'Aeza Group'],
      'Quantlog Oy, of the Finnish Optima Freight companies; Hypercore Ltd and Datavice MCHJ, of Aeza Group; and Grinex, of the Garantex crypto exchange', 'In two of the five groups the record shows no company formed after a designation')
check('Quantlog Oy: E-031 (designation of P-079); business ID (summary); Trade Register (date_established)',
      (ddmm(EV['E-031']['date']), days(EV['E-031']['date'], CO['C-063']['date_established']), 'P-079' in EV['E-031']['summary']), ('23/09/2020', 2, True),
      'On 23/09/2020 the US designated Optima Freight Oy (E-031; A1). It also designated an individual identified by person code only as P-079 for acting for or on behalf of that company (E-031, E-058; A1). The Finnish Business Information System dates Quantlog Oy’s business ID from the next day, and the Finnish Trade Register records the company from 25/09/2020, two days after the designation')
check('Quantlog Oy: registration to designation', lag['C-063'], 552, 'The US designated Quantlog Oy on 31/03/2022, 552 days after its registration')
check('Quantlog Oy: extract gives P-079 no role; individuals’ data removed (column summary)', ('gives P-079 no role' in CO['C-063']['summary'], 'removed the data of one or more individuals' in CO['C-063']['summary']), (True, True), 'The company’s extract gives P-079 no role, but the register has removed the data of one or more individuals from it')
check('Hypercore Ltd and Datavice MCHJ: established after the first Aeza designation; to their designation',
      ([days(A1D, CO[c]['date_established']) for c in ('C-110', 'C-109')], lag['C-110'], lag['C-109']), ([2, 2], 139, 139),
      'two days after the US designated Aeza Group LLC', 'The US designated Hypercore Ltd and Datavice MCHJ on 19/11/2025, 139 days after their formation')
GF = {}
for _cid, _r in CO.items():
    if _cid in GROUP and _r['date_first_designated']:
        GF[GROUP[_cid]] = min(GF.get(GROUP[_cid], '9999-99-99'), _r['date_first_designated'])
check('Of the four, those registered or established two days after the first designation of a company of their group (columns date_established, date_first_designated)', sorted(c for c in SETUP if days(GF[GROUP[c]], CO[c]['date_established']) == 2), ['C-063', 'C-109', 'C-110'],
      'Three of the four companies were registered or established two days after the US first designated companies of their group', 'Three were registered or established two days after the US first designated companies of their group')
check('Grinex: established to designation', lag['C-100'], 234, 'The US designated Grinex on 14/08/2025, 234 days after its establishment')
check('Grinex: established (C-100) after the first US designation of Garantex Europe OÜ (C-064, column date_first_designated; E-059)',
      (ddmm(CO['C-100']['date_established']), ddmm(EV['E-059']['date']), CO['C-064']['date_first_designated'] == EV['E-059']['date'] and 'C-064' in EV['E-059']['summary'], EV['E-059']['date'] < CO['C-100']['date_established']),
      ('23/12/2024', '05/04/2022', True, True),
      'OFAC’s entry records Grinex as established in Kyrgyzstan on 23/12/2024 (C-100; B2), after the US first designated Garantex’s Estonian company, Garantex Europe OÜ, on 05/04/2022 (E-059; A1)')
check('Grinex: seizures of domains and servers, and their date (E-118)', (ddmm(EV['E-118']['date']), 'domain' in EV['E-118']['summary'] and 'servers' in EV['E-118']['summary']), ('06/03/2025', True),
      'It dates the transfer of Garantex customer deposits to Grinex to the period immediately following the seizures of Garantex’s domains and servers on 06/03/2025')
check('Smart Digital Ideas DOO: registered to the first Aeza designation', days(CO['C-114']['date_established'], A1D), 1000,
      'Smart Digital Ideas DOO was registered on 05/10/2022, 1,000 days before the US designated Aeza Group LLC on 01/07/2025')
check('Companies of Table D.1 registered in Serbia, Uzbekistan and Kyrgyzstan (column country_of_registration)',
      [CO[c]['country_of_registration'] for c in ('C-109', 'C-114', 'C-100')], ['UZ', 'RS', 'KG'], 'Smart Digital Ideas DOO is registered in Serbia, Datavice MCHJ in Uzbekistan and Grinex in Kyrgyzstan (C-114, C-109, C-100)')
check('SUEX OTC: executives changed (08/09/2021) to designation', days('2021-09-08', CO['C-057']['date_first_designated']), 13,
      '13 days before the US designation of 21/09/2021', 'SUEX OTC, s.r.o.: executives replaced 13 days before')
has(CO['C-057']['summary'], 'from 25/09/2018 to 08/09/2021', 'entered the new executive on 16/11/2021', 'on 10/10/2021 and 16/11/2021', what='C-057')
check('Aeza International: director replaced (16/05/2025) and reinstated (08/06/2025) before designation',
      (days('2025-05-16', CO['C-094']['date_first_designated']), days('2025-06-08', CO['C-094']['date_first_designated'])), (46, 23),
      'replaced by a second 46 days before the US designation of 01/07/2025', 'reinstated 23 days before it')
check('Intellexa: auditors resigned (19/07/2023) the day after the Entity List listing (18/07/2023)', (days('2023-07-18', '2023-07-19'), all('effective 19/07/2023' in CO[c]['summary'] for c in ('C-073', 'C-075')), 'on 18/07/2023' in CO['C-073']['summary']),
      (1, True, True), 'effective 19/07/2023', 'the auditors resigned the day after a public action other than a designation took effect. The US Commerce Department’s addition of Intellexa Limited')
check('Intellexa S.A.: director-manager resigned (22/12/2023) to designation', ('resigned on 22/12/2023' in CO['C-074']['summary'], days('2023-12-22', CO['C-074']['date_first_designated'])), (True, 74),
      'on 22/12/2023, 74 days before the US designated the three companies on 05/03/2024')
check('XHOST Internet Solutions LP: registered (date_established); limited partner’s contribution (L-65)', (ddmm(CO['C-088']['date_established']), '£2 (cash)' in LI['L-65']['evidence']), ('31/01/2022', True),
      'registered at Companies House as a limited partnership on 31/01/2022', 'with a contribution of “£2 (cash)”')
check('Table 9.1: Datavice MCHJ, two days by OFAC’s date (date_established after the Aeza designation)', days(A1D, CO['C-109']['date_established']), 2, 'Datavice MCHJ, two days by OFAC’s date (C-109)')
check('Table 9.1: three companies with addresses in Russia and three registered in Hong Kong (columns address_as_listed and country_of_registration)',
      ([c for c in ('C-015', 'C-054', 'C-056') if 'Russia' in CO[c]['address_as_listed']], [CO[c]['country_of_registration'] for c in ('C-033', 'C-034', 'C-035')]),
      (['C-015', 'C-054', 'C-056'], ['HK', 'HK', 'HK']), 'three companies with addresses in Russia (Vela-Marine Ltd.; OOO Yunidzhet; and Trans Logistik, OOO; C-015, C-054, C-056) and three registered in Hong Kong')
# Table D.1: companies that a government states were set up or used to evade a designation, or succeed a designated business;
# the row and the phrase that state it.
T92_ROWS = {'C-015': ('C-010', 'Vela-Marine'), 'C-042': ('C-010', 'Optima Freight Oy (C-042) "to acquire underwater equipment in an effort to evade U'),
            'C-033': ('C-033', 'facilitated over 100 transactions exceeding $7.5 million'), 'C-034': ('C-034', 'facilitated over 100 transactions exceeding $7.5 million'),
            'C-035': ('C-035', 'facilitated over 100 transactions exceeding $7.5 million'), 'C-054': ('C-054', 'acted as covert procurement agents'),
            'C-056': ('C-056', 'obfuscated the ownership of'), 'C-063': ('C-063', 'to evade US sanctions'), 'C-100': ('C-100', 'successor exchange'),
            'C-109': ('C-109', 'to evade sanctions'), 'C-110': ('C-110', 'evade sanctions'), 'C-114': ('C-114', 'to evade sanctions')}
for c, (row, phrase) in T92_ROWS.items():
    has(CO[row]['summary'], phrase, what=c)
has(CO['C-010']['summary'], 'circumvent', what='C-015')
has(EV['E-026']['link'] + EV['E-026']['other_sources'], 'sm1058', what='E-026')
T92 = table('Company', 'First designated', 'Group', 'Government statement')
t92 = {c: r for r in T92[1:] for c in ids(r[0])}
check('Table D.1: companies', sorted(t92), sorted(T92_ROWS), 'Table D.1 lists 12 companies in five groups that Treasury states were set up or used to evade a designation')
check('Table D.1: companies; groups', (len(t92), len({GROUP[c] for c in t92})), (12, 5), 'the 12 such companies of Table D.1, in five groups')
check('Table D.1: companies registered in the EU, EEA or UK (column country_of_registration)', sorted(c for c in t92 if CO[c]['country_of_registration'] in {'AT','BE','BG','HR','CY','CZ','DK','EE','FI','FR','DE','GR','HU','IE','IT','LV','LT','LU','MT','NL','PL','PT','RO','SK','SI','ES','SE','IS','LI','NO','GB'}), ['C-042', 'C-063', 'C-110'],
      'Three of the 12 companies of Table D.1 are registered in the EU, EEA or UK: Optima Freight Oy and Quantlog Oy in Finland and Hypercore Ltd in the UK (C-042, C-063, C-110)')
check('Table D.1: rows whose year or group differ from the companies sheet and Annex A', [c for c, r in t92.items() if (r[1], r[2]) != (year(c), GROUP[c])], [])
GFIRST = {}
for _cid, _r in CO.items():
    if _cid in GROUP and _r['date_first_designated']:
        GFIRST[GROUP[_cid]] = min(GFIRST.get(GROUP[_cid], '9999-99-99'), _r['date_first_designated'])
_after = sorted(c for c in t92 if CO[c]['date_established'] and CO[c]['date_established'] > GFIRST[GROUP[c]])
check('Table D.1: companies whose date_established falls after the first designation of a company of their group; groups with none (columns date_established, date_first_designated)',
      (_after, sorted({GROUP[c] for c in t92} - {GROUP[c] for c in _after})),
      (sorted(SETUP), ['Divetechnoservices evasion network', 'P-006 sanctions-evasion network (Sudan, Hong Kong, Thailand)']),
      'The four are the only ones of the 12 that the record shows formed after a designation concerning their group', 'In two of the five groups the record shows no company formed after a designation')
check('Optima Freight Oy designated on 23/09/2020 in E-031', (CO['C-042']['date_first_designated'], 'Optima Freight Oy (C-042)' in EV['E-031']['summary']), (EV['E-031']['date'], True),
      'On 23/09/2020 the US designated Optima Freight Oy (E-031; A1)')
_before = sorted(c for c in t92 if c not in SETUP and CO[c]['date_established'] and CO[c]['date_established'] < GFIRST[GROUP[c]])
_nodate = sorted(c for c in t92 if not CO[c]['date_established'])
check('Table D.1: of the other eight, those formed before the first designation of a company of their group, and those with no date of establishment (columns date_established, date_first_designated)',
      (len(t92) - len(SETUP), _before, _nodate), (8, ['C-042', 'C-054', 'C-114'], ['C-015', 'C-033', 'C-034', 'C-035', 'C-056']),
      'Of the other eight, three were formed before any designation concerning their group, and five have no recorded date of establishment')
check('The four set up after a designation are among the 12', set(SETUP) <= set(t92), True, 'The four are the only ones of the 12 that the record shows formed after a designation concerning their group')
check('Not counted: Emennet Pasargad’s own renaming (E-038); first designated in 2019', ('rebranded itself to evade U.S. sanctions' in EV['E-038']['summary'], year('C-020')), (True, '2019'),
      '“rebranded itself to evade U.S. sanctions”', '(C-020, E-038)')
check('Not counted: C-102, C-091, C-031, C-032, C-021 to C-023', [c for c in ('C-102', 'C-091', 'C-031', 'C-032', 'C-021', 'C-022', 'C-023') if c in t92], [])
check('Companies first designated in 2026 whose summaries state evasion, circumvention or succession', [c for c in CO if year(c) == '2026' and re.search(r'evad|evasion|circumvent|successor', CO[c]['summary'], re.I)], [])


# ================================================================ 17
head(17, 'Divergence between governments and the limits of screening (chapter 10; key judgement KJ-E; Table 10.1)')
check('Companies designated by the US alone (column designating_governments "US")', sum(govs(c) == 'US' for c in CO), 102,
      'Of the 136 companies, 102 have been designated by the United States and by no other government, as have all the companies of 25 of the census’s 47 groups', 'The 102 companies that no government but the US has designated include Special Technology Center')
check('Special Technology Center (C-002): designated by the US alone; the UK, EU and Australian entries give a similar name and OFAC’s website but are not matched (column identification)', (govs('C-002'), 'give a similar name and the website OFAC gives, but are not matched' in CO['C-002']['identification']), ('US', True), 'list a company of similar name with the website that OFAC’s entry gives, but the census does not match their entries to Special Technology Center')
OTHER = [c for c in CO if gov_set(c) - {'US'}]
check('Companies designated by the UK, the EU or Australia; of them, by the US as well', (len(OTHER), sum('US' in gov_set(c) for c in OTHER)), (34, 30),
      'The other 34 of the 136 companies are designated by the UK, the EU or Australia, 30 of them by the US as well', 'A screen of the UK, EU and Australian lists together finds only 34 of the 129', 'a screen of the UK, EU and Australian lists together finds only 34. Confined')
gg = C.defaultdict(set)
for c in CO: gg[GROUP[c]].add(govs(c) == 'US')
check('Groups all of whose companies the US alone designated', sum(1 for v in gg.values() if v == {True}), 25, 'as have all the companies of 25 of the census’s 47 groups')
check('Evil Corp: its companies designated by the US alone; E-099 and E-100, designations of the group by the UK and Australia (columns government and group)',
      ({govs(c) for c in members('Evil Corp')}, [EV[e]['government'] for e in ('E-099', 'E-100')], [EV[e]['group'] for e in ('E-099', 'E-100')]),
      ({'US'}, ['UK FCDO / OFSI', 'Australian Minister for Foreign Affairs'], ['Evil Corp', 'Evil Corp']), 'The UK and Australia acted against one of those 25 groups, Evil Corp, by designating individuals, not companies (E-099, E-100)')
# The programmes column keeps programmes from which a company was later removed (readme sheet, companies/programmes).
has(RM[('companies', 'programmes')], 'US-CYB for C-028 to C-030, C-037, C-038, C-043 and C-063, GB-CYB for C-062', what='readme programmes')
REMOVED = {c: {'US-CYB'} for c in ['C-028', 'C-029', 'C-030', 'C-037', 'C-038', 'C-043', 'C-063']}
REMOVED['C-062'] = {'GB-CYB'}
held_progs = lambda c: set(CO[c]['programmes'].split('; ')) - REMOVED.get(c, set())
NONUS_CYB = {'GB-CYB', 'EU-CYB', 'AU-CYB'}
hold = sorted(c for c in CO if held_progs(c) & NONUS_CYB)
ever = sorted(c for c in CO if set(CO[c]['programmes'].split('; ')) & NONUS_CYB)
check('Companies holding a cyber designation of the UK, the EU or Australia; having held one (column programmes)', (len(hold), len(ever), sorted(set(ever) - set(hold))),
      (12, 13, ['C-062']), 'Of the 34, 12 hold a designation under the UK, EU or Australian cyber regime', 'Confined to their cyber-regime entries, the three lists find only 12')
note('the twelve:', ', '.join(hold))
check('United World International (C-062): removed from the UK Cyber regime on 05/07/2022 (E-071)', (ddmm(EV['E-071']['date']), EV['E-071']['event_type'], 'C-062' in EV['E-071']['summary']),
      ('05/07/2022', 'delisting', True), 'One of the 22, United World International, was under the UK Cyber regime until the UK removed it on 05/07/2022 (C-062, E-071)')
check('Of the 34, designated by those governments under other regimes only; with United World International', (len(OTHER) - len(ever), len(OTHER) - len(hold)), (21, 22),
      'The other 22 are designated by those governments under other regimes only: Russia- and Ukraine-related regimes, human-rights regimes, and the regimes for Sudan, the Central African Republic and Moldova (companies sheet, columns designating_governments and programmes)', 'Confined to their cyber-regime entries, the three lists find 12 (section 10.1)')
not_us = sorted(c for c in CO if 'US' not in gov_set(c))
check('Companies not designated by the US', not_us, ['C-036', 'C-088', 'C-115', 'C-143'], 'A screen of the US list alone finds 125 of the 129. It misses XHOST Internet Solutions LP (C-088)', 'It also misses three companies that the UK and the EU designate: Tianjin Huaying Haitai Science and Technology Development Co. Ltd (C-036), tied to APT10; Anxun Information Technology Co. Ltd., known as i-Soon (C-115); and “Impuls” LLC (C-143), tied to GRU Unit 29155 (Table 3.1)',
      'a Zservers company that only the UK designates as an entity of its own (Table 10.1)')
listed = [c for c in CO if not CO[c]['date_delisted']]
check('Companies with no recorded removal (date_delisted empty); of them, missed by a screen of the US list alone', (len(listed), len([c for c in listed if 'US' not in gov_set(c)])), (129, 4),
      'Of the 129 companies still listed by at least one of the four governments at the data cut-off', 'a screen of the US list alone misses four. They are',
      'the 136 minus the seven that OFAC removed from the SDN List')
check('The four companies a screen of the US list alone misses: number of groups', len(set(GROUP[c] for c in listed if 'US' not in gov_set(c))), 4,
      'for the US list, which misses the fewest, it rests on only four companies in four groups', 'the assessment rests on only four companies in four groups, and the UK and Australia disagree on whether one of them', 'for the US list the assessment rests on these four companies in four groups')
check('The seven removed by OFAC are not the seven ended companies', set(c for c in CO if CO[c]['date_delisted']) & set(END), set())
check('Of the 129, designated by the US (a screen of the US list alone finds them)', len([c for c in listed if 'US' in gov_set(c)]), 125, 'A screen of the US list alone finds 125 of the 129', 'a screen of the US list alone misses four')
check('Of the 129, found by a screen of each list alone (UK, EU, Australia): each finds no more than 34, and the US list misses the fewest', [len([c for c in listed if g in gov_set(c)]) for g in ('UK', 'EU', 'AU')] + [max(len([c for c in listed if g in gov_set(c)]) for g in ('UK', 'EU', 'AU')) <= 34, min((129 - len([c for c in listed if g in gov_set(c)]), g) for g in ('US', 'UK', 'EU', 'AU'))[1]], [29, 24, 11, True, 'US'], 'so a screen of any one of them alone finds no more than 34', 'for the US list, which misses the fewest')
check('Of the 129, missed by a screen of the UK, EU or Australian list alone: at least 129 less 34 (section 10.0: each finds no more than 34)', min(129 - len([c for c in listed if g in gov_set(c)]) for g in ('UK', 'EU', 'AU')) >= 129 - 34, True, 'A screen of any other government’s list alone misses at least 95 of the 129')
check('Of the 129, designated by another government', len([c for c in listed if gov_set(c) - {'US'}]), 34)
check('The UK designated four companies before the US: C-068 to C-070 (07/12/2023 to 08/09/2025); A7 LLC (20/05/2025 to 14/08/2025)',
      ([ddmm(CO[c]['date_first_designated']) for c in ('C-068', 'C-069', 'C-070', 'C-091')], days('2023-12-07', EV['E-127']['date']), days('2025-05-20', EV['E-125']['date']),
       all('by the US on 08/09/2025' in CO[c]['summary'] for c in ('C-068',)), 'designated by the US on 14/08/2025' in CO['C-091']['summary']),
      (['07/12/2023'] * 3 + ['20/05/2025'], 641, 86, True, True),
      'The US designated them on 08/09/2025, 641 days later (C-068 to C-070; E-081, E-127)', 'The UK designated A7 LLC on 20/05/2025, 86 days before the US did on 14/08/2025')
check('E-120: UK designation of A7 LLC on 20/05/2025', (ddmm(EV['E-120']['date']), EV['E-120']['government']), ('20/05/2025', 'UK FCDO / OFSI'), '(C-091; E-120, E-125)')
check('EU after the US: Integrity Technology Group (E-146); Media Land LLC (E-153)',
      (days(CO['C-086']['date_first_designated'], EV['E-146']['date']), days(CO['C-112']['date_first_designated'], EV['E-153']['date'])), (437, 236),
      'The EU listed Integrity Technology Group on 16/03/2026, 437 days after the US designated it on 03/01/2025', 'The EU listed Integrity Technology Group on 16/03/2026, 437 days after the US designated it on 03/01/2025 (C-086, E-146), and Media Land, LLC on 13/07/2026, 236 days after the US designated it on 19/11/2025 (E-153)',
      'and Media Land, LLC on 13/07/2026, 236 days after the US did', 'The EU listed Integrity Technology Group on 16/03/2026, 437 days after the US designated it')
check('Aeza International designated by the UK two months before Aeza Group LLC (E-128, E-135)', (ddmm(EV['E-128']['date']), ddmm(EV['E-135']['date'])), ('19/09/2025', '19/11/2025'),
      'The UK designated Aeza International, Ltd. 80 days later, on 19/09/2025, and the parent, Aeza Group LLC, 141 days later, on 19/11/2025 (C-093, C-094; E-128, E-135)')
check('Aeza Group LLC and Aeza International, Ltd.: first designated by the US on 01/07/2025 (column date_first_designated); days to the UK designations (E-128, E-135)',
      ([ddmm(CO[c]['date_first_designated']) for c in ('C-093', 'C-094')], days(CO['C-094']['date_first_designated'], EV['E-128']['date']), days(CO['C-093']['date_first_designated'], EV['E-135']['date'])),
      (['01/07/2025', '01/07/2025'], 80, 141), 'The US designated Aeza Group LLC and Aeza International, Ltd. on 01/07/2025', '80 days later, on 19/09/2025', '141 days later, on 19/11/2025')
check('Zservers: US and UK on 11/02/2025, Australia with effect from 12/02/2025 (C-089); E-109 dated the day before',
      (ddmm(CO['C-089']['date_first_designated']), 'by Australia on 12/02/2025' in CO['C-089']['summary'], ddmm(EV['E-109']['date'])), ('11/02/2025', True, '11/02/2025'),
      'against Zservers on 11/02/2025 and against Media Land on 19/11/2025, the US and the UK designated on the day of each action', 'and Australia’s listings took effect the next day (C-089, C-112; E-109, E-136)')
check('Media Land LLC: US and UK on 19/11/2025; Australia (E-136) dated 19/11/2025, effective the next day', (ddmm(CO['C-112']['date_first_designated']), ddmm(EV['E-136']['date'])),
      ('19/11/2025', '19/11/2025'), 'against Zservers on 11/02/2025 and against Media Land on 19/11/2025, the US and the UK designated on the day of each action', 'and Australia’s listings took effect the next day (C-089, C-112; E-109, E-136)')
check('Zservers and Aeza groups: companies the EU designated', [c for c in members('Zservers') + members('Aeza Group') if 'EU' in gov_set(c)], [],
      'no company of the Aeza or Zservers groups')
# Table 10.1, each side as the companies sheet records it
for c, needles in (('C-088', ['The US designated Zservers (C-089) but not XHOST (E-107)', 'Australia lists XHOST Internet Solutions LP among the also-known-as names of Zservers (E-109)']),
                   ('C-110', ['OFAC and the United Kingdom are designating Hypercore Ltd.', "none of the UK's notices of 19/11/2025", 'names Hypercore as an Aeza subsidiary']),
                   ('C-064', ['without reference to the Estonian company', 'Presnenskaya embankment 12']),
                   ('C-091', ['matches neither the registration number, 1247700586891, nor the tax number, 9710137165', '087101182757', 'Gelendzhik'])):
    has(CO[c]['summary'] + ' ' + CO[c]['identification'], *needles, what=c)
T101 = table('Company', 'One government’s document', 'Another government’s document')
check('Table 10.1: companies (columns summary and identification of each state the two sides)', [ids(r[0])[0] for r in T101[1:]], ['C-088', 'C-110', 'C-064', 'C-091'],
      'Table 10.1 sets out the four cases.')
f21 = [c for c in CO if year(c) >= '2021']
check('Companies first designated from 2021; of them, by the US alone', (len(f21), sum(govs(c) == 'US' for c in f21)), (95, 70),
      'Of the 95 companies first designated from 2021', '70 have been designated by the US and by no other government: about three in four, as have 102 of all 136')
first_by = lambda gov, auth: min(e['date'] for e in ev if e['event_type'] == 'designation' and gov in e['government'] and auth in e['legal_authority'] and ids(e['summary']))
check('First census companies under the US, EU and UK cyber programmes (events sheet: government, legal_authority)',
      [ddmm(first_by('OFAC', '13694')), ddmm(first_by('Council', '2019/796')), ddmm(first_by('UK', 'Cyber (Sanctions)'))], ['29/12/2016', '30/07/2020', '31/12/2020'],
      'The US cyber programme designated its first companies of the census on 29/12/2016 (E-004), the EU on 30/07/2020 and the UK on 31/12/2020', 'on 31/12/2020 (E-027, E-028, E-033, E-034)')
check('E-027 and E-028: the EU’s designations of 30/07/2020, of Huaying Haitai (C-036) and Chosun Expo (C-016)', [(ddmm(EV[e]['date']), EV[e]['government'], [x for x in ids(EV[e]['summary']) if x in CO]) for e in ('E-027', 'E-028')], [('30/07/2020', 'Council of the European Union', ['C-036']), ('30/07/2020', 'Council of the European Union', ['C-016'])], '(E-027, E-028, E-033, E-034)')
check('First listing under Australia’s cyber framework of a census company (C-089; E-109), dated the day the instrument was registered',
      ddmm(min(e['date'] for e in ev if e['government'].startswith('Australia') and '6A(2)' in e['legal_authority'] and ids(e['summary']))), '11/02/2025')
check('Urgent-procedure designations by reference to another government (E-047 to E-051, E-062)',
      [e for e in ('E-047', 'E-048', 'E-049', 'E-050', 'E-051', 'E-062') if 'urgent procedure' in EV[e]['legal_authority'] + EV[e]['summary']], ['E-047', 'E-048', 'E-049', 'E-050', 'E-051', 'E-062'],
      'by reference to another government’s designation, is not an independent confirmation (E-047 to E-051, E-062)')


# ================================================================ 18
head(18, 'Base rates of the forecasts (section 11.1; sections 3.4 and 4.6; key judgements; Annex D.3; Table D.3)')
is_sl = lambda c: TYPE[c] == 'state'
is_cn = lambda c: is_sl(c) and cc[c] == 'CN'
is_t92 = lambda c: c in t92
is_setup = lambda c: c in SETUP
first_of = lambda k: min((CO[c]['date_first_designated'], c) for c in CO if k(c))
check('First state-linked company of the census (column date_first_designated)', ddmm(first_of(is_sl)[0]), '29/12/2016')
check('State-linked: 12-month periods ending 04/10/2018 to 04/10/2026 with a company entering', periods_hit(is_sl, range(2018, 2027)), [2018, 2020, 2021, 2022, 2024, 2025, 2026],
      'seven of the nine periods ending 04/10/2018 to 04/10/2026', 'all but those ending 04/10/2019 and 04/10/2023')
check('State-linked: complete calendar years 2017–2025 with a company entering', years_hit(is_sl, 2017, 2025), [2017, 2018, 2020, 2021, 2022, 2024, 2025],
      'in seven of the nine complete calendar years 2017–2025, all but 2019 and 2023', 'seven of the nine complete calendar years 2017–2025')
check('State-linked: with the period ending 04/10/2017', len(periods_hit(is_sl, range(2017, 2027))), 8)
check('State-linked first designated in the period ending 04/10/2019 and in 2019', ([c for c in SL if per_end(CO[c]['date_first_designated']) == 2019], [c for c in SL if year(c) == '2019']),
      (['C-020'], ['C-020']), 'the one company of this type first designated in the period ending 04/10/2019 and in 2019')
check('Emennet Pasargad: first designated (E-019, E.O. 13606); first cyber designation', (ddmm(CO['C-020']['date_first_designated']), 'E.O. 13606' in EV['E-019']['legal_authority'], ddmm(first_cyber['C-020'])),
      ('13/02/2019', True, '16/03/2026'), 'on 13/02/2019 under E.O. 13606', 'The US designated it on 13/02/2019 under E.O. 13606, and its first cyber designation came only on 16/03/2026, when the EU listed it (C-020)')
check('First hosting company, exchange or payment service: SUEX OTC (C-057)', (first_of(is_hx)[1], ddmm(first_of(is_hx)[0])), ('C-057', '21/09/2021'), 'SUEX OTC, s.r.o., was designated (21/09/2021)')
check('Hosting, exchange and payment types: periods ending 04/10/2022 to 04/10/2026 with a company entering', periods_hit(is_hx, range(2022, 2027)), [2022, 2024, 2025, 2026],
      'four of the five periods ending 04/10/2022 to 04/10/2026', 'None entered in the period ending 04/10/2023')
check('Hosting, exchange and payment types: calendar years 2022–2025', years_hit(is_hx, 2022, 2025), [2024, 2025],
      'and in two of the four complete calendar years 2022–2025', 'two of the four complete calendar years 2022–2025')
p24 = [c for c in CO if is_hx(c) and per_end(CO[c]['date_first_designated']) == 2024 and first_cyber.get(c, '9') <= '2024-10-04']
check('Period ending 04/10/2024: companies counted; days from designation to the end of the period', (p24, days(CO['C-081']['date_first_designated'], '2024-10-04')), (['C-081'], 8),
      'designated on 26/09/2024, eight days before it ended (C-081)', 'Cryptex alone')
check('Garantex Europe OÜ: first designated; first cyber designation', (ddmm(CO['C-064']['date_first_designated']), ddmm(first_cyber['C-064'])), ('05/04/2022', '14/08/2025'),
      'Garantex Europe OÜ, first designated on 05/04/2022 under the US Russia programme', 'its first cyber designation came only on 14/08/2025, when the US designated it again (C-064)')
check('Table D.1 companies: first (C-015)', (first_of(is_t92)[1], ddmm(first_of(is_t92)[0])), ('C-015', '21/08/2018'), 'after the period in which the first of them was designated (21/08/2018)')
check('Table D.1 companies: periods ending 04/10/2019 to 04/10/2026 with one entering', periods_hit(is_t92, range(2019, 2027)), [2020, 2021, 2022, 2025, 2026],
      'in five of the eight periods ending 04/10/2019 to 04/10/2026', '04/10/2020, 04/10/2021, 04/10/2022, 04/10/2025 and 04/10/2026')
check('Table D.1 companies counted in the period ending 04/10/2026: their date of first designation', sorted({ddmm(CO[c]['date_first_designated']) for c in t92 if per_end(CO[c]['date_first_designated']) == 2026}),
      ['19/11/2025'], 'The last holds the US designations of Aeza Group’s Hypercore Ltd, Datavice MCHJ and Smart Digital Ideas DOO on 19/11/2025')
check('Table D.1 companies: calendar years 2019–2025', years_hit(is_t92, 2019, 2025), [2020, 2021, 2022, 2025],
      'such companies entered the census in four of the seven years 2019–2025: 2020, 2021, 2022 and 2025')
check('Companies set up after a designation: first (Quantlog Oy)', (first_of(is_setup)[1], ddmm(first_of(is_setup)[0])), ('C-063', '31/03/2022'), 'Quantlog Oy, was designated (31/03/2022)')
check('Companies set up after a designation: periods ending 04/10/2023 to 04/10/2026; calendar years 2023–2025',
      (periods_hit(is_setup, range(2023, 2027)), years_hit(is_setup, 2023, 2025)), ([2025, 2026], [2025]),
      'entered in two of the four periods after the one in which the first of them', 'those ending 04/10/2025 and 04/10/2026', 'one of the three complete calendar years 2023–2025')
check('First Chinese state-linked company (C-036)', (first_of(is_cn)[1], ddmm(first_of(is_cn)[0])), ('C-036', '30/07/2020'), 'The count starts after the period of the first such designation, on 30/07/2020')
check('Chinese state-linked: periods ending 04/10/2021 to 04/10/2026', periods_hit(is_cn, range(2021, 2027)), [2024, 2025, 2026],
      'entered the census in three of the six periods ending 04/10/2021 to 04/10/2026', 'those ending 04/10/2024, 04/10/2025 and 04/10/2026')
check('Chinese state-linked: calendar years 2021–2025', years_hit(is_cn, 2021, 2025), [2024, 2025], 'it entered in two of the five years 2021–2025: 2024 and 2025')
cn_dates = sorted(CO[c]['date_first_designated'] for c in SL if is_cn(c) and year(c) >= '2024')
check('Chinese state-linked companies first designated from 2024: companies; days; first and last; days from the last to the cut-off',
      (len(cn_dates), len(set(cn_dates)), ddmm(cn_dates[0]), ddmm(cn_dates[-1]), days(cn_dates[-1], CUT)), (6, 6, '25/03/2024', '09/12/2025', 299),
      'first designated on six days between 25/03/2024 and 09/12/2025', 'no Chinese state-linked company was first designated in the 299 days from 09/12/2025 to the cut-off')
check('Chinese state-linked companies of 2024–2026, of the state-linked of that period', (len([c for c in late if is_cn(c)]), len(late)), (6, 7),
      'Six of the seven state-linked companies first designated in 2024–2026 are Chinese', 'six of the seven first designated in 2024–2026 to China')
check('AS210644: days from the first designation to 26/10/2026', days(A1D, '2026-10-26'), 482, 'still 360 in the two weeks up to 26/10/2026, the latest period read, 482 days after the designation', 'It still announced 360 in the two weeks up to 26/10/2026, the latest period read and 482 days after the designation')
check('AS210644, the two windows of section 6.3: the earlier ends on the day of the first designation (C-093, date_first_designated) and is as long as the later',
      (ddmm(A1D), days('2025-06-17', A1D), days('2026-10-12', '2026-10-26')), ('01/07/2025', 14, 14),
      'The IPv4 blocks among the 446 covered 117,760 addresses, and those among the 360 covered 94,720', 'In the 14 days to 08:00 UTC on 01/07/2025, the day of the US designation of Aeza Group LLC',
      '397 IPv4 blocks, covering 117,760 addresses, and 49 IPv6 blocks', '316 IPv4 blocks, covering 94,720 addresses, and 44 IPv6 blocks',
      '446 blocks in the two weeks up to 01/07/2025, the day the US designated Aeza Group LLC', 'starttime=2025-06-17T08:00:00&endtime=2025-07-01T08:00:00', 'The network announced 446 blocks of addresses in the two weeks up to that day, and still 360')
note('The counts of blocks, addresses and IPv6 blocks in the two windows are computed by ripestat_netcrafters.py, items 5 and 6.')


# ================================================================ 19
head(19, 'Removals from the lists and stated reasons (Table 11.1; Annex D.11, GAP-05; section 8.3)')
DL = [e for e in ev if e['event_type'] == 'delisting']
check('Delisting events (events sheet, event_type)', [e['event_id'] for e in DL], ['E-025', 'E-070', 'E-071', 'E-090', 'E-091', 'E-141', 'E-144', 'E-145'])
no_reason = sorted(e['event_id'] for e in DL if ('states a reason' in e['summary'] and 'Neither' in e['summary']) or 'states no reason' in e['summary'])
check('Delisting events whose summary records no stated reason', no_reason, ['E-025', 'E-091', 'E-141', 'E-144', 'E-145'],
      'OFAC’s of 13/12/2019, of three companies of the Evil Corp group (E-025)', 'the Council of the EU’s of 12/09/2024, of two individuals', '(E-091)', 'OFAC’s of 30/12/2025, of three individuals of the Intellexa Consortium (E-141)', 'OFAC’s of 13/03/2026, of four of the five Finnish Optima Freight companies', '(E-144 and E-145)', 'GAP-05, the grounds of OFAC’s and the Council of the EU’s removals without a stated reason')
body = lambda e: 'OFAC' if EV[e]['government'] == 'US Treasury / OFAC' else ('Council of the EU' if EV[e]['government'] == 'Council of the European Union' else EV[e]['government'])
check('Their dates and acting bodies (columns date and government)', [f'{e} {ddmm(EV[e]["date"])} {body(e)}' for e in no_reason],
      ['E-025 13/12/2019 OFAC', 'E-091 12/09/2024 Council of the EU', 'E-141 30/12/2025 OFAC', 'E-144 13/03/2026 OFAC', 'E-145 13/03/2026 OFAC'],
      'OFAC’s actions of 13/12/2019 (E-025), 30/12/2025 (E-141) and 13/03/2026 (E-144, E-145)', 'the Council of the EU’s act of 12/09/2024')
check('E-090 states a reason; E-070 and E-071 state no reason beyond the Russia-regime continuation',
      ('circumstances no longer warrant' in EV['E-090']['summary'], all('no other reason' in EV[e]['summary'] for e in ('E-070', 'E-071'))), (True, True))


# ================================================================ 20
head(20, 'Identifier columns (Annex C, Table C.1)')
TC1 = {r[0]: r[2] for r in table('Column (companies sheet)', 'What it holds')[1:]}
filled = lambda k: sum(1 for c in CO if CO[c][k].strip())
for k in ['name_as_listed', 'aliases', 'registration_number', 'country_of_registration', 'address_as_listed', 'contact_details', 'opensanctions_link']:
    check(f'Table C.1, {k}: companies with a value', TC1[k], str(filled(k)))
check('Table C.1, date_established; date_established_as_printed', TC1['date_established, date_established_as_printed'], f"{filled('date_established')}; {filled('date_established_as_printed')}")
check('Table C.1, official_notice_link; other_sources', TC1['official_notice_link, other_sources'], f"{filled('official_notice_link')}; {filled('other_sources')}")
check('Companies with a defanged domain in contact_details ("[.]")', sum('[.]' in CO[c]['contact_details'] for c in CO), 40, '40 companies have a domain')
note('values:', '; '.join(f'{k} {TC1[k]}' for k in TC1))


# ================================================================ 21
head(21, 'US cyber-programme entity entries outside the census (Annex D.7, Table D.5)')
TD2 = table('Entry (outside-sheet id)', 'Frame row, designated')
check('Table D.5: rows', len(TD2) - 1, 19, 'None of the nineteen gives a street address', 'Nineteen US cyber-programme entity entries meet none of the three tests')
td2 = {re.search(r'(C-\d{3}|X-\d{2})\)$', r[0]).group(1): r for r in TD2[1:]}
check('Table D.5: entries are those of the outside sheet', sorted(td2), sorted(OUT))
check('Outside sheet: entries giving a registration number (column registration_number)', [x for x in OUT if OUT[x]['registration_number'].strip()], [],
      'a legal form or a registration number, and none is counted as a company')
TY = {'C-011': 'State-linked contractors and institutes', 'C-012': 'State-linked contractors and institutes', 'C-025': 'Cybercrime groups and their businesses',
      'C-065': 'Cybercrime groups and their businesses', 'X-01': LONG['influence'], 'X-02': LONG['influence'], 'X-04': LONG['influence'], 'X-06': LONG['influence'],
      'X-05': LONG['influence'] + ', as for Like Wise and MK Softtech (C-049, C-050)', 'X-03': 'Same as Secondeye Solution', 'X-07': 'Same as Secondeye Solution',
      'X-10': 'Cybercrime groups and their businesses, as for Hydra Market', 'X-12': 'Hosting and network infrastructure'}
check('Table D.5, column "Type it would take": rows that differ from the types used in section 3', [x for x in OUT if td2[x][4] != TY.get(x, LONG['finance'])], [])
check('C-049 and C-050: type of the companies Secondeye Solution would be typed with', [TYPE[c] for c in ('C-049', 'C-050')], ['influence', 'influence'])
MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
FULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
def est_text(s):
    """date_established_as_printed as Table D.5 writes it: dd/mm/yyyy, Month yyyy or yyyy."""
    s = s.strip()
    m = re.fullmatch(r'(\d\d) (\w{3}) (\d{4})', s)
    if m: return f'{m.group(1)}/{MONTHS.index(m.group(2)) + 1:02d}/{m.group(3)}'
    m = re.fullmatch(r'(\w{3}) (\d{4})', s)
    if m: return f'{FULL[MONTHS.index(m.group(1))]} {m.group(2)}'
    return s
def kinds(contact):
    """Kinds of contact detail in a contact_details cell: web addresses (onion addresses among them), e-mail addresses
    and telephone numbers, with their counts."""
    items = [x.strip() for x in contact.split(';') if x.strip()]
    k = C.Counter()
    for x in items:
        if re.fullmatch(r'[^@\s/]+@[^@\s/]+', x): k['e-mail'] += 1
        elif re.fullmatch(r'\+?\d{8,}', x): k['telephone'] += 1
        else:
            k['web'] += 1
            if '[.]onion' in x: k['onion'] += 1
    return k
def named_kinds(cell):
    """Kinds of contact detail named in a Table D.5 cell, with the counts it states."""
    k = {}
    if re.search(r'onion address', cell): k['web'] = 'onion'
    elif re.search(r'[Ww]ebsites?\b', cell): k['web'] = 'websites' if re.search(r'[Ww]ebsites', cell) else 'website'
    if 'e-mail' in cell: k['e-mail'] = 'e-mail'
    if 'telephone' in cell: k['telephone'] = 'telephone'
    return k
NUM = {'two': 2, 'three': 3, 'four': 4}
for x in OUT:
    r, o = td2[x], OUT[x]
    frame_id, frame_date = r[1].split(',')[0], r[1].split(', ')[1][:10]
    check(f'Table D.5, {x}: frame row names the entry (frame sheet, column notes); its date is the entry’s date_first_designated',
          (x in FR[frame_id]['notes'], dmy(frame_date) == FR[frame_id]['date'] == o['date_first_designated']), (True, True))
    gives = r[2]
    addr = o['address_as_listed'].strip()
    lines = [a.strip() for a in addr.split(';')] if addr else []
    loc = (f"Location line{'s' if len(lines) > 1 else ''}: " + '; '.join(lines)) if lines else ''
    if loc:
        check(f'Table D.5, {x}: location lines (outside sheet, column address_as_listed)', gives[:len(loc)], loc)
    else:
        check(f'Table D.5, {x}: no location line (outside sheet, column address_as_listed empty)', 'Location' in gives, False)
    dk, nk = kinds(o['contact_details']), named_kinds(gives)
    data_k = {'web': dk['web'], 'e-mail': dk['e-mail'], 'telephone': dk['telephone']}
    # contact_details pools the entries of every designating government; Table D.5 gives what the US entry gives.
    # SouthFront's two e-mail addresses are those of its UK and EU entries, not of OFAC's (Sanctions List Search, id 31212).
    if x in NON_US_EMAIL: data_k['e-mail'] -= NON_US_EMAIL[x]
    named_ok = set(nk) == {k for k, v in data_k.items() if v}
    if nk.get('web') == 'onion':
        n_ = re.search(r'(\w+) onion addresses', gives)
        named_ok = named_ok and dk['onion'] == dk['web'] == NUM.get(n_.group(1) if n_ else '', 1)
    elif nk.get('web') == 'website':
        named_ok = named_ok and dk['web'] == 1
    elif nk.get('web') == 'websites':
        n_ = re.search(r'(\w+) websites', gives)
        named_ok = named_ok and dk['web'] > 1 and (n_ is None or n_.group(1) not in NUM or NUM[n_.group(1)] == dk['web'])
    if 'e-mail address' in gives and 'e-mail and' not in gives and 'e-mail address' not in gives.replace('e-mail address', '', 1):
        named_ok = named_ok and dk['e-mail'] == 1
    shown_ = ', '.join(f'{k} {v}' for k, v in data_k.items() if v) or 'none'
    check(f'Table D.5, {x}: kinds of contact detail named, against contact_details ({shown_})', named_ok, True,
          )
    est = o['date_established_as_printed'].strip()
    m_ = re.search(r'established ([^;]+?)(?:;|$)', gives)
    check(f'Table D.5, {x}: establishment (outside sheet, column date_established_as_printed)', est_text(est) if est else 'none', m_.group(1) if m_ else 'none')
check('Table D.5: Tornado Cash (X-09) designated again on 08/11/2022 (F-34) and deleted on 21/03/2025 (F-64); date_delisted',
      (ddmm(FR['F-34']['date']), ddmm(FR['F-64']['date']), ddmm(OUT['X-09']['date_delisted'])), ('08/11/2022', '21/03/2025', '21/03/2025'), 'again 08/11/2022 (F-34); deleted 21/03/2025 (F-64)')
check('Table D.5: Chatex (C-058) entry amended on 11/01/2024 (F-44)', (ddmm(FR['F-44']['date']), 'C-058' in FR['F-44']['notes']), ('11/01/2024', True), 'entry amended 11/01/2024 (F-44)')
check('Outside-sheet entries removed from the SDN List (column date_delisted): Tornado Cash alone', [x for x in OUT if OUT[x]['date_delisted']], ['X-09'],
      'For Tornado Cash the column shows the entry that OFAC deleted on 21/03/2025')
check('Outside sheet, X-01 to X-12: day of access (column date_accessed)', {ddmm(OUT[x]['date_accessed']) for x in TWELVE}, {'03/11/2026'}, '03/11/2026: Treasury releases sm577', 'except that of Tornado Cash (X-09), which OFAC deleted on 21/03/2025')
check('Table D.5: Treasury releases cited for each entry are in the outside sheet’s rows (columns summary, official_notice_link, other_sources)',
      [x for x in OUT if not all(rel in ' '.join(OUT[x][k] for k in ('summary', 'official_notice_link', 'other_sources')) for rel in re.findall(r'\b(?:sm\d+|jy\d+|sb\d+)\b', td2[x][3]))], [])
print('       Not checked by the script: the digital currency addresses that Table D.5 names (the dataset does not record them;')
print('       they are in the OFAC entries cited) and the organisation types of SouthFront (X-06), Exved (C-099), InDeFi Bank (C-101)')
print('       and First VPN Service (X-12), which the outside sheet does not record.')
print('       Nor is the day on which Table D.5 gives OFAC’s entries for Hydra Market, Exved and InDeFi Bank as read (03/11/2026):')
print('       the rows of C-065, C-099 and C-101 give an earlier date_accessed.')

# ================================================================ 22
head(22, 'The 19 registered companies, state-linked and scam-compound companies, and Hydra Market’s group (sections 2.1, 3.2, 8.0 and 10.4; Table D.4); Table 6.1 counted by event (section 6.4; Annex C.5; Table D.3); typing through owners (Annex D.2)')
REG19 = [c for c in CO if CO[c]['register_searched'] == 'Y']
check('The 19 companies in the EU, EEA, UK and Serbian company registers (companies sheet, register_searched Y)', len(REG19), 19,
      'For the 19 companies registered or holding a registered branch in the EU, EEA, UK and Serbian company registers, the report therefore compares their list entries with what those registers record')
check('Of the 19: designated by the US at any time (column designating_governments)', len([c for c in REG19 if 'US' in gov_set(c)]), 18,
      'The US has designated 18 of the 19 companies')
rem19 = sorted(c for c in REG19 if CO[c]['date_delisted'] == '2026-03-13')
check('Of the 19: removed by OFAC from the SDN List on 13/03/2026 (column date_delisted); number; all among the 18 the US designated',
      (rem19, len(rem19), all('US' in gov_set(c) for c in rem19)), (['C-037', 'C-038', 'C-043', 'C-063'], 4, True),
      'On 13/03/2026 OFAC removed four Finnish companies from the SDN List')
check('Intellexa S.A. (C-074): days from the Greek register’s first suspension, 14/10/2023 (Table 8.1), to its first designation (column date_first_designated)',
      (days('2023-10-14', CO['C-074']['date_first_designated']), ddmm(CO['C-074']['date_first_designated'])), (143, '05/03/2024'),
      'on 14/10/2023, 143 days before the US designation of 05/03/2024')
SL = [c for c in CO if TYPE[c] == 'state']
check('State-linked companies of Table A.1 with register_searched N (companies sheet)', (len(SL), len([c for c in SL if CO[c]['register_searched'] == 'N'])), (25, 25))
SC = [c for c in CO if TYPE[c] == 'scam']
check('Companies tied to scam compounds: number; designated by the UK; by the EU or Australia (column designating_governments)',
      (len(SC), sorted(c for c in SC if 'UK' in gov_set(c)), [c for c in SC if gov_set(c) & {'EU', 'AU'}]), (32, ['C-068', 'C-069', 'C-070'], []),
      'Of the 32 companies tied to scam compounds (Chapter 7), the UK designated three', 'The EU and Australia designate none, and the other 29 are among the 102')
check('Companies tied to scam compounds designated by the US alone (column designating_governments "US")', sum(govs(c) == 'US' for c in SC), 29, 'the other 29 are among the 102')
check('The UK’s first cyber designations of census companies on 31/12/2020: two companies (E-033, E-034), Chosun Expo among them', sorted(x for e in ('E-033', 'E-034') for x in ids(EV[e]['summary']) if x in CO and EV[e]['date'] == '2020-12-31'), ['C-016', 'C-036'])
check('Hydra Market (C-065): events naming it (events sheet, column summary), their date, the census companies they name and their group; the group section 3 gives it (OUT_GROUP)',
      ([(e, ddmm(EV[e]['date']), [x for x in ids(EV[e]['summary']) if x in CO], EV[e]['group']) for e in EV if 'C-065' in EV[e]['summary']], OUT_GROUP['C-065'], GROUP['C-064']),
      ([('E-059', '05/04/2022', ['C-064'], 'Garantex')], 'Garantex', 'Garantex'),
      'Hydra Market would take the group of the one action of the events sheet that names it',
      'the US action of 05/04/2022 that also designated Garantex Europe OÜ, whose group is Garantex (E-059; Annex A)')
T61 = table('Evidence', 'H1')
def h_events(col):
    """Table 6.1 items coded I or II for an account, merged into events as Annex C.5 groups them (V2a with V2b; V6 with V1 and V2b;
    V3a with V3b); V2b's change of 02/07/2026 is an event of its own."""
    hdr = T61[0]; j = hdr.index(col)
    inc = {r[0].split('.')[0] for r in T61[1:] if r[j] in ('I', 'II')}
    ev = set()
    for v in inc:
        if v in ('V1', 'V6'): ev.add('24/04/2026')
        if v in ('V2a', 'V2b', 'V6'): ev.add('26/05/2026')
        if v == 'V2b': ev.add('02/07/2026')
        if v in ('V3a', 'V3b'): ev.add('routing V3')
        if v not in ('V1', 'V6', 'V2a', 'V2b', 'V3a', 'V3b'): ev.add(v)
    return len(inc), len(ev)
check('Table 6.1: items and events inconsistent with each account (H1 to H5), counted as Annex C.5 groups them',
      [h_events(h) for h in ('H1', 'H2', 'H3', 'H4', 'H5')], [(0, 0), (4, 5), (9, 7), (3, 4), (1, 2)],
      'It is inconsistent with nine items', 'H4 is inconsistent with three items, V2b, V3a and V9, and H5 with V2b alone', 'H1 is inconsistent with none', 'H3 is inconsistent with seven events, H2 with five, H4 with four and H5 with two',
      'the independent provider (H3) is inconsistent with seven events, not nine items',
      'the customer of Aeza (H2) is inconsistent with five events, not four items. The independent acquirer (H4) is inconsistent with four events, not three items, and the independent holder with Aeza as customer (H5) with two, not one',
      'The holder for Aeza (H1) is inconsistent with none')
h3_items = sorted(r[0].split('.')[0] for r in T61[1:] if r[T61[0].index('H3')] in ('I', 'II'))
check('Table D.3, Assumption 4: the items inconsistent with H3 in Table 6.1 are the five it would lose (V1, V2a, V2b, V6, V4b) and the four it would keep (V3a, V3b, V9, V10)',
      h3_items, sorted(['V1', 'V2a', 'V2b', 'V6', 'V4b', 'V3a', 'V3b', 'V9', 'V10']),
      'the changes that brought address objects under NetCrafters OÜ’s organisation on 24/04/2026 (V1 of Table 6.1) and on 26/05/2026 (V2a)', 'With them would go the entries of maintainers named for Aeza in the mnt-ref of NetCrafters OÜ’s organisation object (V2b, V6)', 'Section 6.4 would lose a further ground against H3 (V4b)',
      'H3 would remain inconsistent with the items that record routing (V3a, V3b), name servers (V9) and Aeza’s geolocation feed (V10)')

D2_CO = [('C-095', 'C-093'), ('C-096', 'C-093'), ('C-088', 'C-089'), ('C-097', 'C-091'), ('C-098', 'C-091'), ('C-108', 'C-112'), ('C-111', 'C-112')]
D2_IND = [('C-037', 'C-042'), ('C-038', 'C-042'), ('C-043', 'C-042'), ('C-118', 'C-117')]
check('Annex D.2: companies typed through the company that owns or controls them (seven), or through the company of the individual who controls them (four), take that company’s type (Table A.1)',
      (len(D2_CO), len(D2_IND), [(c, TYPE[c] == TYPE[p]) for c, p in D2_CO + D2_IND]),
      (7, 4, [(c, True) for c, _ in D2_CO + D2_IND]),
      'Eleven further companies', 'Seven take the type of that party, a company of the census', 'Four, owned or controlled by an individual',
      '(C-095, C-096) are owned by Aeza Group LLC', 'XHOST Internet Solutions LP (C-088) is owned or controlled by Zservers',
      'A7 Agent and A71 (C-097, C-098) are owned by A7 LLC', '(C-108, C-111) are owned by Media Land, LLC',
      'take the type of Optima Freight Oy (C-042)', 'takes the type of Matrix LLC (Operation Zero) (C-117)')
check('Annex D.2: the owning company in the summaries of the seven (C-093, C-091, C-112 by id; Zservers by name); P-079 and P-205 in the summaries of the four and of the companies whose type they take (companies sheet)',
      [all(p in CO[c]['summary'] for c, p in D2_CO if c != 'C-088'), 'owned or controlled by and is acting on behalf or at the direction of ZSERVERS' in CO['C-088']['summary'],
       all('P-079' in CO[c]['summary'] for c in ['C-037', 'C-038', 'C-042', 'C-043']), 'P-205' in CO['C-118']['summary'] and 'P-205' in CO['C-117']['summary']], [True] * 4,
      'Treasury calls ACEX Oy, GCH Finland Oy and Unicum Trade Oy (C-037, C-038, C-043) freight forwarding companies owned or controlled by P-079', 'Treasury names P-079 as Optima Freight Oy’s owner and managing director',
      'Special Technology Services LLC FZ (C-118), which Treasury calls a technology company controlled by P-205')


# ================================================================ end
print(f'\nAll assertions passed.\nChecks: {N}.')
if NDIFF:
    print(f'Statements of the report not borne out by the dataset, listed above as DIFFERS and not asserted: {NDIFF}.')
