#!/usr/bin/env python3
"""Workbook round-trip: bake the inventory site's draft stock into a copy of
the spare-parts workbook (.xlsm) so the user can re-upload it and have one
consistent source.

WHY THIS EXISTS
---------------
The workbook is the source of truth. Uploading it to GitHub regenerates
website_data.json and auto-syncs the dashboard + inventory site. But stock
changes made in the site/dashboard reach the live data only as
stock-changes.json overrides — the .xlsm itself keeps the old stock. This
tool writes the new stock values into a COPY of the workbook so that a
re-upload makes the workbook itself consistent, after which
stock-changes.json must be deleted (or its overrides would fight the new
workbook values).

METHOD — surgical sheet-XML patch (chosen over LibreOffice, see below)
-----------------------------------------------------------------------
LibreOffice was REJECTED with evidence (2026-12-03, LO 24.2.7.2 on the live
workbook):
  * `soffice --convert-to xlsm:"Calc MS Excel 2007 VBA"` FAILS outright
    (impl_store error 0x81a) — it cannot save this file with macros.
  * `soffice --convert-to xlsm` (plain) succeeds but DROPS xl/vbaProject.bin
    entirely (214 -> 182 zip entries, 2,998,241 -> 1,596,760 bytes) — the
    VBA macros are destroyed.
openpyxl alone is also unacceptable (it strips vbaProject.bin on save).

So this tool never re-serialises the workbook through a spreadsheet library.
It edits ONLY the <v> values of Stock / EXT Stock cells (and Stock_Analysis
'Current Stock') inside xl/worksheets/*.xml with ElementTree, and copies
every other zip entry byte-for-byte — including xl/vbaProject.bin,
calcChain.xml, styles, and all other sheets. Stock/EXT cells in this
workbook are plain numbers or blanks (verified: no formulas in those
columns), so a value-only patch is safe. The tool REFUSES to run if any
target cell contains a formula.

MATCHING (same grouping as scripts/build_data.py)
-------------------------------------------------
Catalog key = ('SAP', newsap) when a New SAP exists, else
('NAME', lower-cased name, vendor code). Vendor is the last non-empty code
among W&H / Compound / P.S / NGR / Lemo / Kampf columns, exactly like
build_data.py. All rows of a matched catalog item (every machine sheet)
get the new stock, because catalog stock = most-common of the row stocks;
setting all rows makes the result deterministic.

Changes input — source priority (Supabase draft is PRIMARY):
  --supabase    Live draft via RPC inventory_live_owner (items with stock,
                ext, newSap[], name, codeFamilies). Needs an owner JWT:
                SUPABASE_OWNER_JWT, or SUPABASE_OWNER_EMAIL +
                SUPABASE_OWNER_PASSWORD (sign-in via /auth/v1/token, JWT in
                memory only, never stored/printed). The anon key CANNOT read
                the draft — verified 2026-12-03: the server refuses with
                HTTP 401 "permission denied for function
                inventory_live_owner" (owner() checks auth.uid() in
                inventory_live.owners; service_role has no uid and is
                FORBIDDEN too). Tables/RPCs: draft state lives behind
                inventory_live_owner; the team projection
                (inventory_live_team, anon) shows id/name/newSap/stock/
                warehouse/rack/bin/searchCodes/codeFamilies only — NO ext,
                NO machines, NO min — so it can never supply a full draft.
  --changes backup.json
                Site owner backup (kind 'inventory.live.backup', owner.items
                — the SAME draft items, downloaded from the site's backup
                tab with the owner login). No credentials needed; use this
                when you don't want to sign in from the command line.
  --auto        Published team stock via inventory_live_team (anon). Stock
                only, published only — publish draft edits first.
  --changes stock-changes.json
                FALLBACK only: dashboard edit-mode overrides (stock/min).
                Min entries are kept, not applied (see below).
  In every draft-based mode, a draft 0 for an item whose workbook rows are
  ALL blank is skipped (blank = "unrecorded", not zero) — the same rule as
  --auto — so the tool never erases the unrecorded signal.

NOT applied (reported, never silently dropped):
  * min overrides — min lives in Stock_Analysis and drives min_by_code for
    every item sharing the code; changing it here is out of scope. They are
    written to <out>-remaining.json (stock-changes.json format) so the user
    can keep overrides for min only.
  * Dashboard sheet meta (Last Sync Time etc.) — written by the VBA sync
    macro, not by this tool. After a round-trip the dashboard still shows
    the old sync date until the macro runs; the DATA itself is correct.

USAGE
-----
  python3 roundtrip.py --workbook in.xlsm --changes changes.json --out out.xlsm
  python3 roundtrip.py --workbook in.xlsm --auto --out out.xlsm
  python3 roundtrip.py --workbook in.xlsm --changes backup.json --out out.xlsm --report report.json

Exit code 0 = success (even when 0 changes applied). Non-zero = refused /
failed (e.g. formula in a target cell, unreadable input). The tool never
modifies its input file.
"""
import argparse
import hashlib
import json
import os
import re
import sys
import urllib.request
import zipfile
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

MACHINES = ['Mdo1', 'Mdo2', 'PE01', 'PE02', 'Mdo3', 'Vista1', 'Vista2', 'Mira1', 'Mira2', 'Novo',
            'Compound', 'Debagger', 'INK', 'Plastic System', 'Renzmann', 'NGR', 'KC01', 'KC02',
            'KC03', 'KC04', 'KH01', 'Bimec S01', 'Ashe S02', 'Kampf S03', 'Bimec S04', 'Kampf S06',
            'Elastic EC1', 'Elastic EC2', 'MTA Chiller', 'Consumables']
VH = {'W&H Code': 'W&H', 'Compound Code': 'Compound', 'P.S Code': 'P.S', 'NGR Code': 'NGR',
      'Lemo Code': 'Lemo', 'Kampf Code': 'Kampf'}
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
MISSING = object()
WEBSITE_DATA_URL = ('https://raw.githubusercontent.com/shady-3abed/Spare-parts-data/'
                    'main/website_data.json')
# Default Supabase project URL (same project service-config.mjs points to).
# Overridable with SUPABASE_URL; the anon key comes from SUPABASE_ANON_KEY
# (repo variable in CI) or from service-config.mjs locally.
SUPABASE_URL_DEFAULT = 'https://qharorkwslpnyfhdvliz.supabase.co'
SERVICE_CONFIG = Path.home() / 'workspace/goals/spare-parts-web/site-repo/service-config.mjs'


def q(tag):
    return '{%s}%s' % (NS, tag)


def nc(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s if s else None


def nn(v):
    if v is None or v == '':
        return None
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except Exception:
        return None


def clean(s):
    if s is None:
        return None
    s = re.sub(r'\s+', ' ', str(s)).strip()
    return s or None


def norm_name(s):
    return re.sub(r'[^a-z0-9]', '', (s or '').lower())


def fmt_num(v):
    """Serialise a stock value for a <v> element: ints as ints."""
    if v is None:
        return None
    f = float(v)
    return str(int(f)) if f.is_integer() else repr(f)


# ---------------------------------------------------------------- changes
def change_key(c):
    """Normalise one stock-changes.json entry -> (newsap, name, vendor, stock, min)."""
    if not isinstance(c, dict):
        return None
    newsap = nc(c.get('newsap') or c.get('new_sap') or c.get('newSap')
                or c.get('code') or c.get('key'))
    name = clean(c.get('name'))
    vendor = nc(c.get('vendor'))
    stock = MISSING
    for k in ('stock', 'new_stock', 'newStock', 'stock_after'):
        if k in c:
            stock = nn(c[k]) if c[k] is not None else None
            break
    mn = MISSING
    for k in ('min', 'min_stock', 'minStock', 'new_min'):
        if k in c:
            mn = nn(c[k]) if c[k] is not None else None
            break
    ext = MISSING
    for k in ('ext', 'ext_stock', 'extStock', 'new_ext'):
        if k in c:
            ext = nn(c[k]) if c[k] is not None else None
            break
    if not newsap and not name:
        return None
    return {'newsap': newsap, 'name': name, 'vendor': vendor,
            'stock': stock, 'ext': ext, 'min': mn}


def load_changes_file(path):
    """Return (changes, source_desc). changes = list of dicts as change_key
    produces, plus 'ext'. Accepts stock-changes.json format or a site owner
    backup (kind 'inventory.live.backup')."""
    raw = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    if isinstance(raw, dict) and raw.get('kind') == 'inventory.live.backup':
        items = (raw.get('owner') or {}).get('items') or []
        return owner_items_to_changes(items), \
            'site owner backup (%d items)' % len(items)
    entries = []
    if isinstance(raw, dict):
        for key in ('overrides', 'changes', 'items', 'entries', 'withdrawals'):
            v = raw.get(key)
            if isinstance(v, list):
                entries.extend(v)
            elif isinstance(v, dict):
                for k, val in v.items():
                    if isinstance(val, dict):
                        d = dict(val)
                        if k and str(k)[0].isdigit():
                            d.setdefault('newsap', k)
                        else:
                            d.setdefault('name', k)
                        entries.append(d)
        if not entries:
            entries = [raw]
    elif isinstance(raw, list):
        entries = raw
    out = []
    for c in entries:
        t = change_key(c)
        if t:
            t['newsap_all'] = [t['newsap']] if t['newsap'] else []
            t['fam_codes'] = []
            out.append(t)
    return out, 'stock-changes.json format (%d entries)' % len(out)


def fetch_json(url, headers=None, data=None, timeout=60, tries=3):
    """GET (data=None) or POST with JSON body. Uses curl: the sandbox egress
    proxy drops urllib's chunked reads mid-stream (IncompleteRead at
    ~250-300 KB) while curl completes the same responses reliably."""
    import subprocess
    cmd = ['curl', '-sS', '--fail', '--retry', '2', '--max-time', str(timeout)]
    for k, v in (headers or {}).items():
        cmd += ['-H', '%s: %s' % (k, v)]
    if data is not None:
        cmd += ['--data-binary', '@-']
    cmd.append(url)
    last = None
    for _ in range(tries):
        try:
            r = subprocess.run(cmd, input=data, capture_output=True, timeout=timeout + 10)
            if r.returncode != 0:
                last = RuntimeError('curl failed (%d): %s' % (r.returncode, r.stderr.decode()[:200]))
                continue
            return json.loads(r.stdout.decode('utf-8'))
        except (subprocess.TimeoutExpired, json.JSONDecodeError) as e:
            last = e
            continue
    raise last


def supabase_sign_in(url, anon_key, email, password):
    """POST /auth/v1/token?grant_type=password -> access_token (JWT).
    The token lives in memory only; it is never written to disk or printed."""
    body = json.dumps({'email': email, 'password': password}).encode()
    d = fetch_json(url.rstrip('/') + '/auth/v1/token?grant_type=password',
                   headers={'apikey': anon_key, 'Content-Type': 'application/json'},
                   data=body)
    tok = d.get('access_token')
    if not tok:
        raise RuntimeError('Supabase sign-in failed (no access_token in response)')
    return tok


def fetch_owner_draft(url, anon_key, jwt):
    """Read the full draft state via inventory_live_owner (owner JWT only).
    Returns the parsed response {state:{version,generation}, items:[...]}."""
    return fetch_json(url.rstrip('/') + '/rest/v1/rpc/inventory_live_owner',
                      headers={'apikey': anon_key, 'Authorization': 'Bearer ' + jwt,
                               'Content-Type': 'application/json'},
                      data=b'{}')


def owner_items_to_changes(items):
    """Convert owner-draft items (inventory_live_owner or site backup
    owner.items) to internal change dicts. Item fields (SYNC_DESIGN_AR §3.6):
    id, name, newSap[], stock, ext, min, machines[{id,pcs}], codeFamilies
    {sap, wh, other:Lemo Code, other:Compound Code, other:Kampf Code,
    other:NGR Code, other:P.S Code}."""
    if isinstance(items, dict):
        items = list(items.values())
    out = []
    for it in items or []:
        if not isinstance(it, dict):
            continue
        codes = [str(c).strip() for c in (it.get('newSap') or []) if str(c).strip()]
        fams = it.get('codeFamilies') or {}
        fam_codes = []
        for v in fams.values():
            fam_codes.extend(str(c).strip() for c in (v or []) if str(c).strip())
        out.append({'newsap': codes[0] if codes else None,
                    'newsap_all': codes,
                    'fam_codes': fam_codes,
                    'name': clean(it.get('name')),
                    'vendor': None,
                    # absent key = untouched (MISSING); explicit null = clear
                    'stock': nn(it['stock']) if 'stock' in it and it['stock'] is not None
                             else (None if 'stock' in it else MISSING),
                    'ext': nn(it['ext']) if 'ext' in it and it['ext'] is not None
                           else (None if 'ext' in it else MISSING),
                    # NOTE: draft 'min' is current state, not a change request.
                    # The tool bakes stock/ext only; min is never written to
                    # the workbook (see ROUNDTRIP_AR.md). Only an explicit
                    # min in a stock-changes.json file counts as an override.
                    'min': MISSING})
    return out


def fetch_auto_changes(website_url, supabase_url, anon_key):
    """Diff live website_data.json catalog vs published team stock.
    Returns (changes, stats). Only stock; ext is unavailable from team data.
    Skips workbook-blank -> team-0 normalisations."""
    live = fetch_json(website_url)
    team = fetch_json(supabase_url.rstrip('/') + '/rest/v1/rpc/inventory_live_team',
                      headers={'apikey': anon_key, 'Content-Type': 'application/json'},
                      data=b'{}')

    def cat_key(c):
        return ('SAP', c['newsap']) if c.get('newsap') else \
            ('NAME', (c.get('name') or '').lower(), c.get('vendor'))

    team_by_sap, team_by_name, team_by_code = {}, {}, {}
    for it in team.get('items', []):
        for code in (it.get('newSap') or []):
            team_by_sap[str(code).strip()] = it
        team_by_name.setdefault(norm_name(it.get('name')), []).append(it)
        for v in (it.get('codeFamilies') or {}).values():
            for code in (v or []):
                team_by_code.setdefault(str(code).strip(), it)

    changes, stats = [], {'skipped_blank_to_zero': 0, 'unmatched': 0, 'checked': 0}
    for c in live.get('catalog', []):
        stats['checked'] += 1
        t = None
        if c.get('newsap'):
            t = team_by_sap.get(str(c['newsap']).strip())
        if t is None:
            cands = team_by_name.get(norm_name(c.get('name')), [])
            if len(cands) == 1:
                t = cands[0]
            elif c.get('vendor'):
                t = team_by_code.get(str(c['vendor']).strip())
        if t is None:
            stats['unmatched'] += 1
            continue
        ws, ts = c.get('stock'), t.get('stock')
        if ws is None and ts == 0:
            stats['skipped_blank_to_zero'] += 1
            continue
        if ws != ts:
            changes.append({'newsap': c.get('newsap'), 'newsap_all': [c['newsap']] if c.get('newsap') else [],
                            'fam_codes': [], 'name': c.get('name'), 'vendor': c.get('vendor'),
                            'stock': ts, 'ext': MISSING, 'min': MISSING})
    return changes, stats


def read_service_config():
    """Supabase URL + anon (publishable) key.

    In the GitHub Action there is no service-config.mjs, so the values come
    from the environment: SUPABASE_ANON_KEY (repo variable) and optionally
    SUPABASE_URL (defaults to this project's URL). Locally the behaviour is
    unchanged: the file is read exactly as before.
    """
    key = os.environ.get('SUPABASE_ANON_KEY')
    if key:
        return os.environ.get('SUPABASE_URL') or SUPABASE_URL_DEFAULT, key
    if not SERVICE_CONFIG.exists():
        raise FileNotFoundError(
            'service-config.mjs not found and SUPABASE_ANON_KEY is not set; '
            'set SUPABASE_ANON_KEY (repo variable) or run where '
            'service-config.mjs exists')
    txt = SERVICE_CONFIG.read_text(encoding='utf-8')
    url = re.search(r'"url":\s*"([^"]+)"', txt).group(1)
    key = re.search(r'"publicAnonKey":\s*"([^"]+)"', txt).group(1)
    return url, key


# ---------------------------------------------------------------- workbook
class WorkbookIndex:
    """Row-level index of the machine sheets + Stock_Analysis, built with
    openpyxl exactly the way build_data.py groups rows."""

    def __init__(self, path):
        self.path = Path(path)
        wb = openpyxl.load_workbook(self.path, data_only=True, read_only=False)
        self.sheetnames = list(wb.sheetnames)
        self.groups = defaultdict(list)   # catalog key -> [(sheet, row, stock, ext)]
        self.group_rows = defaultdict(list)
        self.sa_rows = []                 # (row, code, stock)
        self.formula_targets = []
        for m in MACHINES:
            if m not in wb.sheetnames:
                continue
            ws = wb[m]
            rows = list(ws.iter_rows(values_only=False))
            if not rows:
                continue
            header = [(c.value.strip() if isinstance(c.value, str) else None)
                      for c in rows[0]]
            idx = {h: i for i, h in enumerate(header) if h}
            if 'Stock' not in idx or 'Spare Parts' not in idx:
                continue
            for r in rows[1:]:
                if not any(v.value is not None and str(v.value).strip() != ''
                           for v in r):
                    continue
                vendor = vtype = None
                for h in VH:
                    if h in idx and nc(r[idx[h]].value):
                        vendor, vtype = nc(r[idx[h]].value), VH[h]
                name = clean(r[idx['Spare Parts']].value)
                if not name:
                    code = nc(r[idx['New SAP']].value) if 'New SAP' in idx else None
                    if not code:
                        code = nc(r[idx['SAP Code']].value) if 'SAP Code' in idx else None
                    if not code:
                        code = vendor
                    if not code:
                        continue
                    name = 'بدون اسم (%s)' % code
                key = ('SAP', nc(r[idx['New SAP']].value)) \
                    if 'New SAP' in idx and nc(r[idx['New SAP']].value) else \
                    ('NAME', name.lower(), vendor)
                rn = r[0].row
                stock_c = r[idx['Stock']]
                ext_c = r[idx['EXT Stock']] if 'EXT Stock' in idx else None
                for cell in (stock_c, ext_c):
                    if cell is not None and cell.data_type == 'f':
                        self.formula_targets.append((m, cell.coordinate))
                self.groups[key].append({
                    'sheet': m, 'row': rn,
                    'stock': nn(stock_c.value) if stock_c is not None else None,
                    'ext': nn(ext_c.value) if ext_c is not None else None,
                    'stock_col': get_column_letter(idx['Stock'] + 1),
                    'ext_col': get_column_letter(idx['EXT Stock'] + 1) if ext_c is not None else None,
                })
        if 'Stock_Analysis' in wb.sheetnames:
            ws = wb['Stock_Analysis']
            for r in list(ws.iter_rows(values_only=False))[1:]:
                code = nc(r[0].value)
                if code is None:
                    continue
                self.sa_rows.append({'row': r[0].row, 'code': code,
                                     'stock': nn(r[3].value) if len(r) > 3 else None})
        wb.close()

    def find_groups(self, change):
        """Resolve a change to catalog groups. Returns (groups, how, note)."""
        found = {}
        for code in change.get('newsap_all') or []:
            k = ('SAP', code)
            if k in self.groups:
                found[k] = self.groups[k]
        if not found and change.get('newsap'):
            k = ('SAP', change['newsap'])
            if k in self.groups:
                found[k] = self.groups[k]
        if not found and change.get('name'):
            for code in change.get('fam_codes') or []:
                k = ('NAME', change['name'].lower(), code)
                if k in self.groups:
                    found[k] = self.groups[k]
            if not found and change.get('vendor'):
                k = ('NAME', change['name'].lower(), change['vendor'])
                if k in self.groups:
                    found[k] = self.groups[k]
        if not found and change.get('name'):
            # name-only: only when it resolves to exactly one group, or
            # fold completion: groups already matched by code + remaining
            # codeless groups with the same normalised name.
            by_name = [k for k in self.groups
                       if k[0] == 'NAME' and norm_name(k[1]) == norm_name(change['name'])]
            if len(by_name) == 1:
                found[by_name[0]] = self.groups[by_name[0]]
        if found:
            # fold completion: same-name codeless groups belong to the same part
            codeless = [k for k in self.groups
                        if k[0] == 'NAME' and norm_name(k[1]) == norm_name(change.get('name'))
                        and k[2] is None and k not in found]
            for k in codeless:
                found[k] = self.groups[k]
            return found, 'code' if change.get('newsap_all') or change.get('fam_codes') else 'name', \
                ('folded +%d codeless group(s)' % len(codeless)) if codeless else ''
        return {}, '', 'no matching workbook rows'


# ---------------------------------------------------------------- XML patch
def col_index(letter):
    return column_index_from_string(letter)


def set_cell_value(root, row_no, col_letter, value, col_style):
    """Set (or clear, when value is None) one numeric cell in a sheet XML
    tree. Returns (changed, was_value). Raises on formula cells."""
    ns = NS
    for row in root.iter(q('row')):
        if row.get('r') == str(row_no):
            break
    else:
        raise ValueError('row %s not found in sheet XML' % row_no)
    ref = '%s%d' % (col_letter, row_no)
    cell = None
    for c in row.findall(q('c')):
        if c.get('r') == ref:
            cell = c
            break
    if cell is not None and cell.find(q('f')) is not None:
        raise ValueError('cell %s contains a formula — refusing to overwrite' % ref)
    was = None
    if cell is not None:
        v = cell.find(q('v'))
        if v is not None and v.text is not None:
            was = nn(v.text)
    if cell is None:
        cell = ET.Element(q('c'))
        cell.set('r', ref)
        s = col_style or '0'
        cell.set('s', s)
        # insert in column order
        pos = len(list(row))
        for i, c in enumerate(row.findall(q('c'))):
            m = re.match(r'([A-Z]+)', c.get('r') or '')
            if m and col_index(m.group(1)) > col_index(col_letter):
                pos = i
                break
        row.insert(pos, cell)
    if value is None:
        v = cell.find(q('v'))
        if v is not None:
            cell.remove(v)
        cell.attrib.pop('t', None)
    else:
        cell.attrib.pop('t', None)
        v = cell.find(q('v'))
        if v is None:
            v = ET.SubElement(cell, q('v'))
        v.text = fmt_num(value)
    return (was != value), was


def sheet_col_style(root, col_letter):
    """Most common style index for a column in this sheet (for new cells)."""
    styles = Counter()
    for row in root.iter(q('row')):
        for c in row.findall(q('c')):
            r = c.get('r') or ''
            m = re.match(r'([A-Z]+)', r)
            if m and m.group(1) == col_letter and c.get('s'):
                styles[c.get('s')] += 1
    return styles.most_common(1)[0][0] if styles else None


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description='Bake site stock into a workbook copy (macro-safe).')
    ap.add_argument('--workbook', required=True, help='input .xlsm (never modified)')
    ap.add_argument('--out', help='output .xlsm (default: workbook-updated-YYYY-MM-DD.xlsm)')
    ap.add_argument('--changes', help='stock-changes.json or site owner backup JSON')
    ap.add_argument('--supabase', action='store_true',
                    help='PRIMARY: read the live draft via inventory_live_owner. '
                         'Needs SUPABASE_OWNER_JWT, or SUPABASE_OWNER_EMAIL + '
                         'SUPABASE_OWNER_PASSWORD in the environment (sign-in, '
                         'JWT in memory only, never stored or printed). '
                         'Supabase URL/key come from SUPABASE_URL / '
                         'SUPABASE_ANON_KEY when set, else service-config.mjs. '
                         'The anon key CANNOT read the draft (server returns '
                         '401 permission denied) — this is by design.')
    ap.add_argument('--auto', action='store_true',
                    help='diff live website_data.json vs published team stock (anon)')
    ap.add_argument('--website-url', default=WEBSITE_DATA_URL)
    ap.add_argument('--report', help='write JSON report here (default: <out>.report.json)')
    args = ap.parse_args()

    src = Path(args.workbook)
    if not src.exists():
        print('ERROR: workbook not found: %s' % src, file=sys.stderr)
        return 2
    out = Path(args.out) if args.out else \
        src.parent / ('workbook-updated-%s.xlsm' % date.today().isoformat())
    if out.resolve() == src.resolve():
        print('ERROR: --out must differ from --workbook (input is never modified)',
              file=sys.stderr)
        return 2

    if args.changes:
        changes, src_desc = load_changes_file(args.changes)
        source_kind = 'backup' if 'owner backup' in src_desc else 'changes'
        stats = None
    elif args.supabase:
        import os
        url, key = read_service_config()
        jwt = os.environ.get('SUPABASE_OWNER_JWT')
        if not jwt:
            email = os.environ.get('SUPABASE_OWNER_EMAIL')
            password = os.environ.get('SUPABASE_OWNER_PASSWORD')
            if not email or not password:
                print('ERROR: --supabase needs SUPABASE_OWNER_JWT or '
                      'SUPABASE_OWNER_EMAIL + SUPABASE_OWNER_PASSWORD in the '
                      'environment.\n'
                      'The anon key alone CANNOT read the draft: the server '
                      'refuses inventory_live_owner with 401 (permission '
                      'denied for function). Sign in as an owner (Adora or '
                      'the sync user, whose UUID is in inventory_live.owners) '
                      'and the JWT lives in memory only.', file=sys.stderr)
                return 2
            jwt = supabase_sign_in(url, key, email, password)
            print('signed in to Supabase (owner JWT held in memory only)')
        draft = fetch_owner_draft(url, key, jwt)
        state = draft.get('state') or {}
        changes = owner_items_to_changes(draft.get('items'))
        src_desc = ('live Supabase draft via inventory_live_owner '
                    '(draft version %s, published generation %s)'
                    % (state.get('version'), state.get('generation')))
        source_kind = 'supabase'
    elif args.auto:
        url, key = read_service_config()
        changes, stats = fetch_auto_changes(args.website_url, url, key)
        src_desc = 'auto diff live data (published team stock vs website_data.json)'
        source_kind = 'auto'
        print('auto: checked %d catalog items, skipped %d blank->0 normalisations, '
              '%d unmatched' % (stats['checked'], stats['skipped_blank_to_zero'],
                                stats['unmatched']))
    else:
        print('ERROR: give --supabase, --changes FILE or --auto', file=sys.stderr)
        return 2
    print('changes source: %s; entries: %d' % (src_desc, len(changes)))

    index = WorkbookIndex(src)
    print('workbook: %d machine sheets indexed, %d catalog groups, %d Stock_Analysis rows'
          % (len(MACHINES), len(index.groups), len(index.sa_rows)))
    if index.formula_targets:
        print('ERROR: refusing to run — formula cells found in Stock/EXT columns:',
              file=sys.stderr)
        for m, coord in index.formula_targets[:10]:
            print('  %s!%s' % (m, coord), file=sys.stderr)
        return 3

    # sheet name -> xml path
    zin = zipfile.ZipFile(src, 'r')
    wbx = ET.fromstring(zin.read('xl/workbook.xml'))
    rels = ET.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
    relmap = {rel.get('Id'): rel.get('Target') for rel in rels}
    sheet_path = {}
    for s in wbx.find(q('sheets')):
        rid = s.get('{%s}id' % RNS)
        tgt = relmap[rid]
        sheet_path[s.get('name')] = 'xl/' + tgt.lstrip('/') if not tgt.startswith('xl/') else tgt
    sa_path = sheet_path.get('Stock_Analysis')

    # resolve + plan
    applied, skipped_noop, unmatched, ambiguous = [], [], [], []
    remaining_min = []
    plan = defaultdict(list)   # sheet xml path -> [(row, col, value)]
    sa_plan = []               # (row, value)
    for ch in changes:
        if ch.get('min') is not MISSING:
            remaining_min.append(ch)
        stock, ext = ch.get('stock'), ch.get('ext')
        if stock is MISSING and ext is MISSING:
            continue
        groups, how, note = index.find_groups(ch)
        if not groups:
            unmatched.append({'name': ch.get('name'), 'newsap': ch.get('newsap'),
                              'reason': note})
            continue
        rows = [r for g in groups.values() for r in g]
        # Draft sources only: a draft 0 for an item whose workbook rows are
        # ALL blank means "unrecorded", not a deliberate zero — keep the
        # blanks (same rule as --auto). An explicit stock-changes.json entry
        # with 0 is a deliberate edit and is NOT skipped.
        skip_notes = []
        if source_kind in ('supabase', 'backup'):
            if stock == 0 and rows and all(r['stock'] is None for r in rows):
                stock = MISSING
                skip_notes.append('blank stock kept (draft 0 = unrecorded)')
            if ext == 0 and rows and all(r['ext'] is None for r in rows):
                ext = MISSING
                skip_notes.append('blank ext kept (draft 0 = unrecorded)')
        stock_rows = [r for r in rows if stock is not MISSING and r['stock'] != stock]
        ext_rows = [r for r in rows if ext is not MISSING and r['ext'] != ext]
        if not stock_rows and not ext_rows:
            skipped_noop.append({'name': ch.get('name'), 'newsap': ch.get('newsap'),
                                 'rows': len(rows),
                                 'note': '; '.join(['already in sync'] + skip_notes +
                                                  ([note] if note else []))})
            continue
        entry = {'name': ch.get('name'), 'newsap': ch.get('newsap'),
                 'groups': len(groups), 'rows': len(rows), 'how': how, 'note': note,
                 'stock_rows': len(stock_rows), 'ext_rows': len(ext_rows),
                 'stock_before': Counter(r['stock'] for r in rows),
                 'stock_after': stock if stock is not MISSING else None,
                 'ext_before': Counter(r['ext'] for r in rows),
                 'ext_after': ext if ext is not MISSING else None}
        for r in stock_rows:
            plan[sheet_path[r['sheet']]].append((r['row'], r['stock_col'], stock))
        for r in ext_rows:
            plan[sheet_path[r['sheet']]].append((r['row'], r['ext_col'], ext))
        # Stock_Analysis Current Stock (col D) by Item Code
        codes = []
        for code in (ch.get('newsap_all') or []) + ([ch.get('newsap')] if ch.get('newsap') else []) \
                + (ch.get('fam_codes') or []) + ([ch.get('vendor')] if ch.get('vendor') else []):
            if code and str(code).strip() not in codes:
                codes.append(str(code).strip())
        sa_hit = False
        if stock is not MISSING:
            for sa in index.sa_rows:
                if str(sa['code']).strip() in codes and sa['stock'] != stock:
                    sa_plan.append((sa['row'], stock))
                    sa_hit = True
        entry['sa_rows'] = len([1 for sa in index.sa_rows
                                if str(sa['code']).strip() in codes])
        entry['sa_updated'] = sa_hit
        applied.append(entry)

    # apply XML patches
    ET.register_namespace('', NS)
    ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    ET.register_namespace('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006')
    ET.register_namespace('x14ac', 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac')
    def _dump_sheet(el):
        raw = ET.tostring(el, encoding='UTF-8', xml_declaration=True).decode('utf-8')
        if 'mc:Ignorable="x14ac"' in raw and 'xmlns:x14ac=' not in raw:
            raw = raw.replace('mc:Ignorable="x14ac"', 'mc:Ignorable="x14ac" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"', 1)
        return raw.encode('utf-8')
    edited = {}
    in_hashes = {}
    for info in zin.infolist():
        in_hashes[info.filename] = hashlib.sha256(zin.read(info.filename)).hexdigest()
    for path, cells in plan.items():
        root = ET.fromstring(zin.read(path))
        for row_no, col_letter, value in cells:
            set_cell_value(root, row_no, col_letter, value,
                           sheet_col_style(root, col_letter))
        edited[path] = _dump_sheet(root)
    if sa_plan and sa_path:
        root = edited.get(sa_path)
        root = ET.fromstring(root) if root is not None else ET.fromstring(zin.read(sa_path))
        for row_no, value in sa_plan:
            set_cell_value(root, row_no, 'D', value, sheet_col_style(root, 'D'))
        edited[sa_path] = _dump_sheet(root)

    # write output zip: every entry byte-identical except edited sheets
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = edited.get(info.filename)
            if data is None:
                data = zin.read(info.filename)
            zout.writestr(info, data)
    zin.close()

    # ---- verify the output
    zout = zipfile.ZipFile(out, 'r')
    problems = []
    bad = zout.testzip()
    if bad is not None:
        problems.append('zip corrupt at %s' % bad)
    entry_list_same = sorted(zout.namelist()) == sorted(in_hashes)
    if not entry_list_same:
        problems.append('zip entry list changed')
    vba_in = in_hashes.get('xl/vbaProject.bin')
    vba_out = hashlib.sha256(zout.read('xl/vbaProject.bin')).hexdigest() \
        if 'xl/vbaProject.bin' in zout.namelist() else None
    if vba_in is None:
        problems.append('input has no vbaProject.bin')
    elif vba_out != vba_in:
        problems.append('vbaProject.bin CHANGED — refusing to trust output')
    for path in edited:
        if path not in zout.namelist():
            problems.append('edited sheet missing: %s' % path)
    zout.close()

    report = {
        'tool': 'roundtrip.py (sheet-XML patch)',
        'input': {'file': str(src), 'sha256': hashlib.sha256(src.read_bytes()).hexdigest(),
                  'changes_source': src_desc},
        'output': str(out),
        'applied': applied, 'skipped_noop': skipped_noop,
        'unmatched': unmatched, 'ambiguous': ambiguous,
        'auto_stats': stats if source_kind == 'auto' else None,
        'min_overrides_not_applied': [
            {'name': c.get('name'), 'newsap': c.get('newsap'), 'min': c.get('min')}
            for c in remaining_min],
        'sheets_edited': sorted(edited.keys()),
        'verification': {
            'zip_ok': bad is None,
            'entry_list_unchanged': entry_list_same,
            'vbaProject_bin_identical': vba_out == vba_in,
            'problems': problems,
        },
    }
    report_path = Path(args.report) if args.report else Path(str(out) + '.report.json')
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')

    if remaining_min:
        rem_path = Path(str(out).replace('.xlsm', '') + '-remaining.json')
        rem = {'generated': date.today().isoformat(),
               'changes': [{'newsap': c.get('newsap'), 'name': c.get('name'),
                            'min': c.get('min')} for c in remaining_min],
               'withdrawals': []}
        rem_path.write_text(json.dumps(rem, ensure_ascii=False, indent=2), encoding='utf-8')
        print('NOTE: %d min override(s) NOT applied — kept in %s'
              % (len(remaining_min), rem_path))

    print('applied: %d item(s), %d sheet cell(s), %d Stock_Analysis cell(s)'
          % (len(applied), sum(len(v) for v in plan.values()), len(sa_plan)))
    print('already in sync: %d | unmatched: %d | sheets edited: %d'
          % (len(skipped_noop), len(unmatched), len(edited)))
    print('vbaProject.bin identical: %s | zip ok: %s'
          % (vba_out == vba_in, bad is None))
    if problems:
        print('VERIFICATION PROBLEMS:', problems, file=sys.stderr)
        return 4
    print('output: %s' % out)
    print('report: %s' % report_path)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
