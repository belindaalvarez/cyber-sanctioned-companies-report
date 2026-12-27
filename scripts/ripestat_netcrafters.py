"""ENB-INV-2026-001 · ripestat_netcrafters.py

Computes from RIPEstat's public data calls the routing counts of section 6.3 of the report ENB-INV-2026-001 that rest on
the first and the last time each of three networks announced each block, and the counts of blocks that Aeza Group's
network announced in two periods of 14 days (Annex D.3).

What it computes, with the end time fixed at 26/10/2026 08:00 UTC (END below); every call carries that end time, except
that of item 6, which ends at 01/07/2025 08:00 UTC (BASELINE_END below):
  1. the blocks announced by NetCrafters OÜ's network, AS203273, from 01/12/2025 (announced-prefixes);
  2. the blocks announced by Aeza Group's network, AS210644, from 01/01/2025, and by AS211522 from 01/01/2024
     (announced-prefixes, which give times in periods of eight hours), and, for each block of item 1, its routing history
     from 01/01/2025 (routing-history, periods of two days); first and last announcements of the three networks are taken
     from the announced blocks, and the routing histories serve only for the tests on other networks and for the
     containment test (item 3); from these:
     - the blocks announced, as the same block, by AS210644 before AS203273 first announced them;
     - of those, the blocks whose last announcement by AS210644 ended on the day of AS203273's first announcement or on the
       day before or after it, by the date of AS203273's first announcement (06-07/02/2026; 28/05/2026 to 04/06/2026;
       other days);
     - of the others, those announced in 2025 by AS211522 after AS210644 had announced them, and first announced by
       AS203273 on 06/02/2026 or 07/02/2026;
     - of the blocks AS210644 announced before, those AS203273 first announced on 06/02/2026 or 07/02/2026;
     - the blocks announced by both AS210644 and AS203273 at the end time;
     - of the blocks AS210644 did not announce before, those that another network announced before AS203273, and those
       that no network did (from the routing histories, from 01/01/2025), and those that AS211522 announced, as the same
       block, before AS203273 (from AS211522's announced blocks, from 01/01/2024);
  3. a containment test: whether any block of item 1 that AS210644 did not announce as the same block lies within, or
     contains, a block that AS210644 announced before AS203273 first announced it (routing-history of AS210644 from
     01/01/2025);
  4. the blocks announced by AS211522 from 01/01/2024: in all; between 01/01/2024 and 08/07/2024; from 20/07/2025; between
     09/07/2024 and 30/06/2025; and those whose last announcement ended on 06/02/2026 or 07/02/2026;
  5. the blocks announced by AS210644 between 12/10/2026 08:00 and the end time, the IPv4 addresses they cover, each
     address counted once however many of the blocks contain it, and the IPv6 blocks among them;
  6. the same three counts for the blocks announced by AS210644 between 17/06/2025 08:00 and 01/07/2025 08:00, the 14
     days to 08:00 UTC on 01/07/2025, the day of the US designation of Aeza Group LLC (announced-prefixes).
A network announces a block when the RIPE NCC's route collectors record it at the origin of a route to that block, seen by
at least ten of the collectors' peers, RIPEstat's default thresholds: ten RIS peers for announced-prefixes
(min_peers_seeing) and ten full-feed RIS peers for routing-history (min_peers). Blocks are compared as written (the same
prefix), except in the containment test; IPv4 addresses are counted on the blocks merged, so that an address within two
announced blocks counts once. Of section 6.3, only the counts above are computed here; its other counts,
its dates and intervals, the origin of the two IPv4 blocks, its route objects, RPKI authorisations and registration
records, and the neighbouring networks of section 6.4, are read from the pages those sections cite.

Run:   python3 ripestat_netcrafters.py [response folder]
It needs access to https://stat.ripe.net and makes 193 calls, less any whose responses are already saved in the folder.
With a folder, each response is saved there as JSON and read from there on a later run, so that a run can be repeated on
the same responses. Each count is printed with "as in the report" when it equals the figure in EXPECTED (three
of these figures are tests that the report does not give), and with
"DIFFERS from the report" and that figure when it differs; the script ends with status 1 if any count differs."""
import datetime, hashlib, ipaddress, json, os, sys, time, urllib.parse, urllib.request

BASE = 'https://stat.ripe.net/data/'
END = '2026-10-26T08:00:00'
BASELINE_END = '2025-07-01T08:00:00'   # item 6: 08:00 UTC on the day of the US designation of Aeza Group LLC
NC, AEZA, HC = '203273', '210644', '211522'
AT_END = datetime.timedelta(hours=8)   # a timeline counts as current at the end time if it ends within 8 hours of it
FOLDER = sys.argv[1] if len(sys.argv) > 1 else None

# figures of the report (section 6.3; Annex C, Table C.3, and Annex C.5); three counts are not given in the report: the
# blocks announced by both AS210644 and AS203273 at the end time (0); the total for AS211522 (127), which tests that it
# announced no block from 01/01/2024 other than the 7 and the 120 the report gives; and its count between 09/07/2024 and
# 30/06/2025 (0), which tests that it announced none in that interval
EXPECTED = {
    'blocks announced by AS203273 from 01/12/2025': 187,
    'announced before, as the same block, by AS210644': 69,
    '  passed within one day': 44,
    '    first announced by AS203273 on 06/02/2026 or 07/02/2026': 16,
    '    first announced by AS203273 from 28/05/2026 to 04/06/2026': 24,
    '    first announced by AS203273 on other days': 4,
    '  not within one day': 25,
    '    of these, announced in 2025 by AS211522 after AS210644 and first announced by AS203273 on 06/02/2026 or 07/02/2026': 22,
    '  first announced by AS203273 on 06/02/2026 or 07/02/2026': 39,
    'announced by both AS210644 and AS203273 at the end time': 0,
    'not announced before, as the same block, by AS210644': 118,
    '  announced before by other networks': 112,
    '  announced before by no network': 6,
    '  within or containing a block AS210644 announced before AS203273': 0,
    '  announced before, as the same block, by AS211522': 2,
    'blocks announced by AS211522 from 01/01/2024': 127,
    '  between 01/01/2024 and 08/07/2024': 7,
    '  from 20/07/2025': 120,
    '  between 09/07/2024 and 30/06/2025': 0,
    '  last announcement ended on 06/02/2026 or 07/02/2026': 24,
    'blocks announced by AS210644 from 12/10/2026 08:00 to 26/10/2026 08:00': 360,
    '  IPv4 addresses they cover, each counted once (12/10/2026 to 26/10/2026)': 94720,
    '  IPv6 blocks among them (12/10/2026 to 26/10/2026)': 44,
    'blocks announced by AS210644 from 17/06/2025 08:00 to 01/07/2025 08:00': 446,
    '  IPv4 addresses they cover, each counted once (17/06/2025 to 01/07/2025)': 117760,
    '  IPv6 blocks among them (17/06/2025 to 01/07/2025)': 49,
}


def get(call, **q):
    q['endtime'] = q.get('endtime', END)
    url = BASE + call + '/data.json?' + urllib.parse.urlencode(sorted(q.items()))
    path = None
    if FOLDER:
        path = os.path.join(FOLDER, call + '-' + hashlib.sha1(url.encode()).hexdigest()[:16] + '.json')
        if os.path.exists(path):
            with open(path, encoding='utf-8') as f:
                return json.load(f)['data']
    for attempt in range(5):
        try:
            with urllib.request.urlopen(url, timeout=120) as r:
                body = json.load(r)
            break
        except Exception:
            if attempt == 4:
                raise
            time.sleep(5 * (attempt + 1))
    if path:
        os.makedirs(FOLDER, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as f:
            json.dump({'url': url, 'data': body['data']}, f)
    return body['data']


def t(s):
    return datetime.datetime.fromisoformat(s[:19])


def day(s):
    return s[:10]


def run():
    got = {}
    end = t(END)
    # 1. AS203273
    nc = {p['prefix']: p['timelines'] for p in get('announced-prefixes', resource='AS' + NC, starttime='2025-12-01T00:00:00')['prefixes']}
    a8 = {p['prefix']: p['timelines'] for p in get('announced-prefixes', resource='AS' + AEZA, starttime='2025-01-01T00:00:00')['prefixes']}
    hc = {p['prefix']: p['timelines'] for p in get('announced-prefixes', resource='AS' + HC, starttime='2024-01-01T00:00:00')['prefixes']}
    first = {p: min(tl['starttime'] for tl in tls) for p, tls in nc.items()}
    got['blocks announced by AS203273 from 01/12/2025'] = len(nc)
    # 2. routing history of each block
    hist = {}
    for p in sorted(nc):
        h = get('routing-history', resource=p, starttime='2025-01-01T00:00:00')['by_origin']
        hist[p] = {str(o['origin']).replace('AS', ''): [tl for x in o['prefixes'] if x['prefix'] == p for tl in x['timelines']] for o in h}
    moved, other = [], []
    for p in sorted(nc):
        a = [tl for tl in a8.get(p, []) if tl['starttime'] < first[p]]
        (moved if a else other).append(p)
    got['announced before, as the same block, by AS210644'] = len(moved)
    feb = ('2026-02-06', '2026-02-07')
    close, far = [], []
    for p in moved:
        last_end = max(tl['endtime'] for tl in a8[p] if tl['starttime'] < first[p])
        (close if abs((t(first[p]).date() - t(last_end).date()).days) <= 1 else far).append(p)
    got['  passed within one day'] = len(close)
    got['    first announced by AS203273 on 06/02/2026 or 07/02/2026'] = sum(day(first[p]) in feb for p in close)
    got['    first announced by AS203273 from 28/05/2026 to 04/06/2026'] = sum('2026-05-28' <= day(first[p]) <= '2026-06-04' for p in close)
    got['    first announced by AS203273 on other days'] = sum(not (day(first[p]) in feb or '2026-05-28' <= day(first[p]) <= '2026-06-04') for p in close)
    got['  not within one day'] = len(far)

    def via_hc(p):
        a_start = min(tl['starttime'] for tl in a8[p])
        return any(tl['starttime'][:4] == '2025' and tl['starttime'] > a_start for tl in hc.get(p, []))
    got['    of these, announced in 2025 by AS211522 after AS210644 and first announced by AS203273 on 06/02/2026 or 07/02/2026'] = \
        sum(via_hc(p) and day(first[p]) in feb for p in far)
    got['  first announced by AS203273 on 06/02/2026 or 07/02/2026'] = sum(day(first[p]) in feb for p in moved)

    def current(tls):
        return any(t(tl['endtime']) >= end - AT_END for tl in tls)
    got['announced by both AS210644 and AS203273 at the end time'] = sum(current(a8.get(p, [])) and current(nc[p]) for p in nc)
    got['not announced before, as the same block, by AS210644'] = len(other)
    by_others = [p for p in other if any(tl['starttime'] < first[p] for o, tls in hist[p].items() if o not in (AEZA, NC) for tl in tls)]
    got['  announced before by other networks'] = len(by_others)
    got['  announced before by no network'] = len(other) - len(by_others)
    # 3. containment test against everything AS210644 announced from 01/01/2025
    ah = get('routing-history', resource='AS' + AEZA, starttime='2025-01-01T00:00:00')['by_origin']
    aeza_blocks = [(ipaddress.ip_network(x['prefix']), min(tl['starttime'] for tl in x['timelines']))
                   for o in ah if str(o['origin']).replace('AS', '') == AEZA for x in o['prefixes']]
    contained = []
    for p in other:
        n = ipaddress.ip_network(p)
        for b, s in aeza_blocks:
            if b.version == n.version and b != n and (n.subnet_of(b) or b.subnet_of(n)) and s < first[p]:
                contained.append((p, str(b)))
    got['  within or containing a block AS210644 announced before AS203273'] = len({p for p, _ in contained})
    got['  announced before, as the same block, by AS211522'] = sum(any(tl['starttime'] < first[p] for tl in hc.get(p, [])) for p in other)
    # 4. AS211522
    got['blocks announced by AS211522 from 01/01/2024'] = len(hc)
    got['  between 01/01/2024 and 08/07/2024'] = sum(any(day(tl['starttime']) <= '2024-07-08' for tl in tls) for tls in hc.values())
    got['  from 20/07/2025'] = sum(min(day(tl['starttime']) for tl in tls) >= '2025-07-20' for tls in hc.values())
    got['  between 09/07/2024 and 30/06/2025'] = sum(any(day(tl['starttime']) <= '2025-06-30' and day(tl['endtime']) >= '2024-07-09' for tl in tls) for tls in hc.values())
    got['  last announcement ended on 06/02/2026 or 07/02/2026'] = sum(day(max(tl['endtime'] for tl in tls)) in feb for tls in hc.values())
    # 5 and 6. AS210644 over the two weeks to the end time, and over the two weeks to 08:00 UTC on the day of the designation
    def window(start, stop):
        blocks = [ipaddress.ip_network(x['prefix']) for x in
                  get('announced-prefixes', resource='AS' + AEZA, starttime=start, endtime=stop)['prefixes']]
        v4 = [b for b in blocks if b.version == 4]
        return len(blocks), sum(n.num_addresses for n in ipaddress.collapse_addresses(v4)), len(blocks) - len(v4)
    for start, stop, a, b in (('2026-10-12T08:00:00', END, '12/10/2026', '26/10/2026'),
                              ('2025-06-17T08:00:00', BASELINE_END, '17/06/2025', '01/07/2025')):
        n, v4, v6 = window(start, stop)
        got['blocks announced by AS210644 from %s 08:00 to %s 08:00' % (a, b)] = n
        got['  IPv4 addresses they cover, each counted once (%s to %s)' % (a, b)] = v4
        got['  IPv6 blocks among them (%s to %s)' % (a, b)] = v6

    differ = 0
    print('End time of every call:', END, 'UTC, except item 6:', BASELINE_END, 'UTC')
    for k, v in EXPECTED.items():
        mark = 'as in the report' if got[k] == v else 'DIFFERS from the report (%d)' % v
        differ += got[k] != v
        print('%-120s %5d  %s' % (k, got[k], mark))
    print('\nBlocks announced before, as the same block, by AS210644 (block, first announced by AS203273, last announcement by AS210644 ended):')
    for p in moved:
        print('\t'.join((p, first[p][:19], max(tl['endtime'] for tl in a8[p] if tl['starttime'] < first[p])[:19])))
    if contained:
        print('\nBlocks within or containing a block AS210644 announced before AS203273:')
        for p, b in contained:
            print('\t'.join((p, b)))
    return differ


if __name__ == '__main__':
    sys.exit(1 if run() else 0)
