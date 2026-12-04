#!/usr/bin/env python3
"""GitHub -> Supabase site data sync for the spare-parts inventory site.

Reads the dashboard data (website_data.json, freshly regenerated from the
workbook by scripts/build_data.py in the same job) and updates the inventory
site (Cloudflare Pages + Supabase) through its owner RPCs.

Auth: a dedicated Supabase Auth sync user (SUPABASE_SYNC_EMAIL /
SUPABASE_SYNC_PASSWORD, GitHub Secrets, set by Adora). service_role does NOT
work: inventory_live.owner() takes auth.uid() and raises FORBIDDEN when it is
null or not in inventory_live.owners -- a service_role JWT has no uid.

Modes:
  --check-matching   public only, no auth: match the catalog against the
                     published team snapshot and report matched / new /
                     ambiguous counts. Used for verification.
  --dry-run          (DEFAULT) sign in, read the owner draft state, compute
                     the full diff, write the report + the exact import
                     packet JSON. Writes NOTHING to Supabase.
  --apply            dry-run, then execute: safety backup, add new items,
                     import chunks, publish ONLY if the run is clean
                     (zero skipped items, zero errors).

Safety (non-negotiable):
  * NEVER delete anything (no items, no machine links, no codes).
  * NEVER merge different parts. Two catalog rows fold into one site item
    ONLY when they are merge candidates (same normalized name, no
    conflicting codes) -- exactly the site's own data model (one site item
    aggregates vendor codes; e.g. the Contactor item holds both W&H and
    Kampf codes).
  * NEVER guess an identity: one certain match or the item is skipped and
    reported.
  * NEVER touch min, criticality, leadDays, aliases, warehouse, rack, bin,
    purchases, requests, movements, lists, or the audit log.
  * Blank PCS / stock / EXT in the workbook means "keep the current value",
    never zero.
  * One command at a time, each with a fresh UUID key and the current
    version as p_expected; version bumps by 1 per command.

Run from the repo root:  python scripts/sync_site.py [--dry-run|--apply|--check-matching]
Dependencies: Python 3.11+ standard library only (urllib).
"""
import hashlib
import json
import os
import sys
import time
import urllib.error
import urllib.request
import uuid
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DATA = ROOT / 'website_data.json'
DEFAULT_MERGES = [ROOT / 'workbook' / 'merges.json', ROOT / 'merges.json']
DEFAULT_MAPPING = ROOT / 'site-sync' / 'mapping.json'
DEFAULT_RESOLUTIONS = ROOT / 'site-sync' / 'resolutions.json'
DEFAULT_OUT = ROOT / 'site-sync'

SUPABASE_URL = os.environ.get('SUPABASE_URL',
                              'https://qharorkwslpnyfhdvliz.supabase.co')
# The site's PUBLIC publishable key (it is printed in the site's own public
# JavaScript). It can only read the published team snapshot; it cannot write.
ANON_KEY = os.environ.get(
    'SUPABASE_ANON_KEY', 'sb_publishable_b_1sH4wBl2qUM4oSJfCrWA_reSY8isz')

# Server-verified limits (from the inventory_live_command function body).
IMPORT_MAX_CHANGES = 800          # UI chunks at <=800; server allows <=1000
IMPORT_MAX_BYTES = 400_000        # server: pg_column_size(payload) <= 500_000
MAX_CHANGES_PER_CALL = 1000       # server hard limit (INVALID_IMPORT above)
NON_IMPORT_MAX_BYTES = 10_000     # server: other commands <= 10_000 bytes

# Exact payload key sets enforced by the server (INVALID_COMMAND otherwise).
# Copied from the inventory_live_command body Adora pasted (2026-11-28).
EXPECTED_KEYS = {
    'add': {'item'},
    'edit': {'itemId', 'patch'},
    'link': {'itemId', 'machineId', 'pcs'},
    'editPcs': {'itemId', 'machineId', 'before', 'value'},
    'import': {'changes'},
    'publish': {'expectedGeneration'},
}
ADD_REQUIRED_KEYS = {'id', 'name', 'newSap', 'stock', 'ext', 'min', 'machines',
                     'criticality', 'leadDays', 'aliases', 'warehouse', 'rack',
                     'bin'}
ADD_ALLOWED_KEYS = ADD_REQUIRED_KEYS | {'successor', 'prNo', 'cls', 'codeFamilies'}
EDIT_PATCH_KEYS = {'name', 'newSap', 'min', 'criticality', 'leadDays',
                   'warehouse', 'rack', 'bin', 'successor', 'prNo', 'cls',
                   'codeFamilies'}
IMPORT_FIELDS = {'name', 'newSap', 'stock', 'ext', 'min', 'criticality',
                 'leadDays', 'warehouse', 'rack', 'bin', 'machines',
                 'successor', 'prNo', 'cls', 'codeFamilies'}

# Dashboard vendor type -> site code-family key.
VTYPE_TO_FAMILY = {'W&H': 'wh', 'Lemo': 'other:Lemo Code',
                   'Kampf': 'other:Kampf Code', 'NGR': 'other:NGR Code',
                   'Compound': 'other:Compound Code', 'P.S': 'other:P.S Code'}
# Site family order for code matching (mirrors the site's rowCodes order).
FAMILY_ORDER = ['wh', 'other:Lemo Code', 'other:Kampf Code', 'other:NGR Code',
                'other:Compound Code', 'other:P.S Code', 'sap']

# Fields the sync is allowed to change via import. Everything else is
# hands-off by design (min/criticality/leadDays are owner decisions;
# aliases/locations are not in the workbook).
SYNCABLE_FIELDS = {'name', 'newSap', 'stock', 'ext', 'machines',
                   'codeFamilies', 'successor', 'prNo'}


def log(msg):
    print(f'[sync] {msg}', flush=True)


def warn(msg):
    print(f'[sync] WARNING: {msg}', file=sys.stderr, flush=True)


def norm(s):
    """Site's norm(): trim, collapse whitespace (incl. NBSP), lowercase."""
    return ' '.join(str(s if s is not None else '').split()).lower()


def clean_num(v):
    """Workbook number -> int when integral, else float; None stays None."""
    if v is None:
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return int(f) if f.is_integer() else f


def cat_key(item):
    """Dashboard merge key: newsap, else 'name|vendor'."""
    if item.get('newsap'):
        return str(item['newsap']).strip()
    return f"{item.get('name') or ''}|{item.get('vendor') or ''}"


def norm_name(s):
    return norm(s)


def _json_bytes(obj):
    return json.dumps(obj, ensure_ascii=False, separators=(',', ':')).encode('utf-8')


def _fingerprint(obj):
    return hashlib.sha256(_json_bytes(obj)).hexdigest()[:12]


# ---------------------------------------------------------------------------
# Loading: website_data.json, merges.json, mapping.json, resolutions.json
# ---------------------------------------------------------------------------

def load_json(path, default=None):
    try:
        with open(path, encoding='utf-8-sig') as f:
            return json.load(f)
    except FileNotFoundError:
        return default
    except Exception as e:
        warn(f'could not read {path}: {e}')
        return default


def load_merges():
    """merges.json: bare array of {keep, absorb} catalog keys."""
    for p in DEFAULT_MERGES:
        if p.exists():
            raw = load_json(p, [])
            if isinstance(raw, dict):
                raw = raw.get('merges', []) or raw.get('pairs', [])
            if not isinstance(raw, list):
                warn(f'{p}: merges.json is not an array; ignoring')
                return []
            pairs = [(str(m.get('keep', '')), str(m.get('absorb', '')))
                     for m in raw if isinstance(m, dict)]
            log(f'merges.json: {len(pairs)} pairs from {p.name}')
            return pairs
    return []


def load_mapping(path):
    """mapping.json: {key: siteId} or {items: {key: {siteId, ...}}}."""
    raw = load_json(path, {})
    if not isinstance(raw, dict):
        return {}
    items = raw.get('items') if isinstance(raw.get('items'), dict) else raw
    out = {}
    for k, v in items.items():
        if isinstance(v, str):
            out[str(k)] = v
        elif isinstance(v, dict) and v.get('siteId'):
            out[str(k)] = str(v['siteId'])
    return out


def load_resolutions(path):
    """resolutions.json: {catalogKey: siteId | 'skip',
    catalogKey|dup|machineName: 'sum'}."""
    raw = load_json(path, {})
    if not isinstance(raw, dict):
        return {}
    return {str(k): v for k, v in raw.items()}


def resolve_rows(data):
    """Turn compact usage rows into full row dicts, resolved against the
    ORIGINAL catalog (before merges), so a row's vendor/sap/name overrides
    keep the meaning they had in their own catalog item.

    Usage row: [catIdx, machineIdx, pcs, stock, ext, name?, vendor?, sap?,
    succ?, pr?]. Only the fields that differ from the catalog item are set.
    """
    catalog = data['catalog']
    machines = data['machines']
    rows = []
    for u in data.get('usage', []):
        if len(u) < 5:
            continue
        ci, mi = u[0], u[1]
        if ci < 0 or ci >= len(catalog) or mi < 0 or mi >= len(machines):
            continue
        cat = catalog[ci]
        name = u[5] if len(u) > 5 and u[5] is not None else cat.get('name')
        vendor = u[6] if len(u) > 6 and u[6] is not None else cat.get('vendor')
        sap = u[7] if len(u) > 7 and u[7] is not None else cat.get('sap')
        succ = u[8] if len(u) > 8 and u[8] is not None else cat.get('succ')
        pr = u[9] if len(u) > 9 and u[9] is not None else None
        rows.append({
            'cat_idx': ci, 'machine': machines[mi],
            'name': name, 'newsap': cat.get('newsap'), 'sap': sap,
            'vendor': vendor, 'vtype': cat.get('vtype'),
            'pcs': clean_num(u[2]), 'stock': clean_num(u[3]),
            'ext': clean_num(u[4]), 'succ': succ, 'pr': pr,
        })
    return rows


def apply_merges(catalog, rows, pairs):
    """Fold absorbed catalog items into their keep item (dashboard merge
    semantics). Returns (final_catalog, final_rows, applied, problems).

    final_catalog: one entry per surviving item, with merged aggregates.
    final_rows: resolved rows with cat_idx remapped to the final catalog.
    """
    key_to_idx = {}
    for i, c in enumerate(catalog):
        key_to_idx.setdefault(cat_key(c), i)
    remap = {}          # absorbed idx -> keep idx
    problems = []
    norm_pairs = []
    for p in pairs:
        if isinstance(p, dict):
            norm_pairs.append((str(p.get('keep', '')), str(p.get('absorb', ''))))
        elif isinstance(p, (list, tuple)) and len(p) == 2:
            norm_pairs.append((str(p[0]), str(p[1])))
        else:
            problems.append(f'bad pair shape: {p!r}')
    for keep_key, absorb_key in norm_pairs:
        if not keep_key or not absorb_key or keep_key == absorb_key:
            problems.append(f'bad pair {keep_key!r} <- {absorb_key!r}')
            continue
        ki = key_to_idx.get(keep_key)
        ai = key_to_idx.get(absorb_key)
        if ki is None:
            problems.append(f'keep not in catalog: {keep_key!r}')
            continue
        if ai is None:
            problems.append(f'absorb not in catalog: {absorb_key!r}')
            continue
        if ai in remap:
            problems.append(f'{absorb_key!r} already absorbed; skipping')
            continue
        remap[ai] = ki
    if not remap:
        return list(catalog), rows, [], problems

    # Fold absorbed entries into their keep entry.
    final = []
    final_index_of = {}  # old idx -> new idx
    for i, c in enumerate(catalog):
        if i in remap:
            continue
        final_index_of[i] = len(final)
        final.append(dict(c))
    for ai, ki in remap.items():
        a, k = catalog[ai], final[final_index_of[ki]]
        k['pcs'] = (k.get('pcs') or 0) + (a.get('pcs') or 0)
        k['rows'] = (k.get('rows') or 0) + (a.get('rows') or 0)
        k['machines'] = sorted(set(k.get('machines') or []) |
                               set(a.get('machines') or []))
        k['prs'] = sorted(set(k.get('prs') or []) | set(a.get('prs') or []))
        k['labels'] = sorted(set(k.get('labels') or []) |
                             set(a.get('labels') or []))
        if not k.get('newsap') and a.get('newsap'):
            k['newsap'] = a['newsap']
        if k.get('min') is None:
            k['min'] = a.get('min')
        if not k.get('succ') and a.get('succ'):
            k['succ'] = a['succ']
        # stock/ext stay the keep item's (dashboard merge rule: primary's
        # value); the desired stock is recomputed from rows below anyway.
    final_rows = []
    for r in rows:
        r2 = dict(r)
        r2['cat_idx'] = final_index_of[remap.get(r['cat_idx'], r['cat_idx'])]
        final_rows.append(r2)
    applied = [{'keep': catalog[ki] and cat_key(catalog[ki]),
                'absorb': cat_key(catalog[ai])} for ai, ki in remap.items()]
    log(f'merges applied: {len(remap)} absorbed into {len(set(remap.values()))} keep items')
    return final, final_rows, applied, problems


def plurality(values):
    """Most-common non-None value; (value, True) when there is a strict
    plurality winner, (None, False) on a tie (ambiguous)."""
    vals = [v for v in values if v is not None]
    if not vals:
        return None, None  # all blank -> no desired value
    counts = Counter(vals)
    top = counts.most_common(2)
    if len(top) > 1 and top[0][1] == top[1][1]:
        return None, False
    return top[0][0], True


def build_desired(catalog, rows):
    """Desired site state per catalog item, from the resolved workbook rows.

    Returns a list of desired-item dicts with:
      key, name, names (distinct row names), newsap, sap_codes, codes
      (family -> [codes]), machines ({name: pcs}, plus dup flags),
      stock, stock_ambiguous, ext, ext_ambiguous, succ, prNo.
    """
    by_cat = defaultdict(list)
    for r in rows:
        by_cat[r['cat_idx']].append(r)
    desired = []
    for ci, cat in enumerate(catalog):
        rs = by_cat.get(ci, [])
        # Codes by family. A row's vendor code is filed under its own
        # catalog item's vendor type (website_data.json does not carry the
        # per-row family; rows of one item overwhelmingly share it).
        codes = defaultdict(set)
        for r in rs:
            if r.get('sap'):
                codes['sap'].add(str(r['sap']).strip())
            if r.get('vendor'):
                fam = VTYPE_TO_FAMILY.get(r.get('vtype') or '')
                if fam:
                    codes[fam].add(str(r['vendor']).strip())
        if cat.get('vendor') and cat.get('vtype'):
            fam = VTYPE_TO_FAMILY.get(cat['vtype'])
            if fam:
                codes[fam].add(str(cat['vendor']).strip())
        if cat.get('sap'):
            codes['sap'].add(str(cat['sap']).strip())
        # Machines: sum pcs per machine (Elastic fuse rule). Track groups
        # with >1 row whose code sets are identical -- those need the
        # site's current pcs to confirm the sum (see resolve_dup_groups).
        mach_rows = defaultdict(list)
        for r in rs:
            mach_rows[r['machine']].append(r)
        machines = {}
        dup_flags = {}
        for mid, mrs in mach_rows.items():
            # Code set per row: the codes that identify the row's position.
            # Rows with DIFFERENT code sets are distinct positions -> sum.
            # Rows with IDENTICAL code sets are one position recorded twice
            # (or two positions the site cannot tell apart) -> needs the
            # site's current pcs to confirm the sum.
            sigs = set()
            for r in mrs:
                sigs.add(frozenset(
                    x for x in (str(r.get('newsap') or ''),
                                str(r.get('vendor') or ''),
                                str(r.get('sap') or '')) if x))
            machines[mid] = sum((r['pcs'] or 0) for r in mrs)
            if len(mrs) > 1 and len(sigs) == 1:
                dup_flags[mid] = 'identical-codes'
        stock, stock_ok = plurality([r['stock'] for r in rs])
        ext, ext_ok = plurality([r['ext'] for r in rs])
        names = sorted({norm_name(r['name']) for r in rs if r.get('name')})
        known_prs = [r['pr'] for r in rs if r.get('pr')]
        pr_no = None
        if known_prs:
            pr_no, _ = plurality(known_prs)
        elif len(cat.get('prs') or []) == 1:
            pr_no = (cat.get('prs') or [None])[0]
        desired.append({
            'key': cat_key(cat), 'name': cat.get('name'),
            'names': names, 'newsap': cat.get('newsap'),
            'codes': {f: sorted(v) for f, v in codes.items()},
            'machines': machines, 'dup_flags': dup_flags,
            'stock': stock, 'stock_ambiguous': stock_ok is False,
            'stock_values': [r['stock'] for r in rs
                             if r['stock'] is not None],
            'ext': ext, 'ext_ambiguous': ext_ok is False,
            'ext_values': [r['ext'] for r in rs if r['ext'] is not None],
            'succ': cat.get('succ'), 'prNo': pr_no,
            'row_count': len(rs),
        })
    return desired


# ---------------------------------------------------------------------------
# Matching: catalog item -> site item (the site's tryStage order, adapted)
# ---------------------------------------------------------------------------

class SiteIndex:
    """Lookup indexes over site items (owner shape or team shape)."""

    def __init__(self, items):
        self.by_id = {}
        self.by_newsap = defaultdict(list)
        self.by_fam = defaultdict(list)
        self.by_code_value = defaultdict(list)
        self.by_name = defaultdict(list)
        for it in items:
            sid = it.get('id')
            if not sid:
                continue
            self.by_id[sid] = it
            for c in it.get('newSap') or []:
                if c:
                    self.by_newsap[norm(c)].append(sid)
                    self.by_code_value[norm(c)].append(sid)
            for fam, codes in (it.get('codeFamilies') or {}).items():
                for c in codes or []:
                    if c:
                        self.by_fam[(fam, norm(c))].append(sid)
                        self.by_code_value[norm(c)].append(sid)
            # Team snapshot: searchCodes flattens aliases + family codes.
            for c in it.get('searchCodes') or []:
                if c:
                    self.by_code_value.setdefault(norm(c), [])
                    if sid not in self.by_code_value[norm(c)]:
                        self.by_code_value[norm(c)].append(sid)
            if it.get('name'):
                self.by_name[norm(it['name'])].append(sid)

    def site_codes(self, sid):
        """All code values (newsap + family codes) on one site item."""
        it = self.by_id.get(sid)
        if not it:
            return set()
        out = {norm(c) for c in it.get('newSap') or [] if c}
        for codes in (it.get('codeFamilies') or {}).values():
            out |= {norm(c) for c in codes or [] if c}
        return out


# Match strength, strongest first (used when two catalog items collide on
# one site item: the strongest match stays, the rest are skipped).
VIA_STRENGTH = {'resolution': 0, 'mapping': 1, 'code': 2, 'fam': 3,
                'code-value': 4, 'name': 5, 'mach': 6}


def match_items(desired, site, mapping, resolutions):
    """Match every desired catalog item to a site item id (or None = new).

    Returns (matches, skipped, new_keys, folded, stale) where matches maps
    catalog key -> {'site_id', 'via'}, skipped maps catalog key -> reason,
    new_keys lists catalog keys with no site counterpart (to be added),
    folded lists {keep, absorb, site_id} same-part folds, and stale lists
    mapping.json keys whose site item is gone or no longer matches.
    """
    matches, skipped, stale = {}, {}, []
    for d in desired:
        key = d['key']
        via = None
        sid = None
        # 1. Manual resolution wins (Adora's decision for ambiguous rows).
        if key in resolutions:
            res = resolutions[key]
            if res == 'skip':
                skipped[key] = 'resolution-skip'
                continue
            if isinstance(res, str) and res in site.by_id:
                sid, via = res, 'resolution'
            else:
                skipped[key] = 'resolution-target-missing'
                continue
        # 2. Recorded mapping from a previous run (validated: the site item
        #    must still exist and still share the name or a code).
        if sid is None and key in mapping:
            cand = mapping[key]
            it = site.by_id.get(cand)
            if it is not None:
                same_name = norm(it.get('name')) == norm(d['name'])
                desired_codes = {norm(c) for f in d['codes'].values()
                                 for c in f}
                if d.get('newsap'):
                    desired_codes.add(norm(d['newsap']))
                code_overlap = bool(site.site_codes(cand) & desired_codes)
                if same_name or code_overlap:
                    sid, via = cand, 'mapping'
                else:
                    stale.append(key)
            else:
                stale.append(key)
        # 3. New SAP code (unique).
        if sid is None and d.get('newsap'):
            ids = site.by_newsap.get(norm(d['newsap']), [])
            if len(ids) == 1:
                sid, via = ids[0], 'code'
            elif len(ids) > 1:
                skipped[key] = 'code-conflict-newsap'
                continue
        # 4. Family codes (all of the item's codes must agree on one item).
        if sid is None:
            found = set()
            conflict = False
            for fam in FAMILY_ORDER:
                for code in d['codes'].get(fam, []):
                    ids = site.by_fam.get((fam, norm(code)), [])
                    if len(ids) > 1:
                        conflict = True
                    elif len(ids) == 1:
                        found.add(ids[0])
            if conflict or len(found) > 1:
                skipped[key] = 'code-conflict-family'
                continue
            if len(found) == 1:
                sid, via = next(iter(found)), 'fam'
        # 4b. Code value anywhere (family-agnostic fallback: a code value
        #     that exists on exactly one site item identifies it, whatever
        #     family the workbook filed it under).
        if sid is None:
            found = set()
            for fam in FAMILY_ORDER:
                for code in d['codes'].get(fam, []):
                    ids = site.by_code_value.get(norm(code), [])
                    if len(ids) == 1:
                        found.add(ids[0])
            if len(found) == 1:
                sid, via = next(iter(found)), 'code-value'
            elif len(found) > 1:
                skipped[key] = 'code-conflict-value'
                continue
        # 5. Exact name (unique), else name + machine.
        if sid is None:
            ids = site.by_name.get(norm(d['name']), [])
            if len(ids) == 1:
                sid, via = ids[0], 'name'
            elif len(ids) > 1:
                on_mach = [i for i in ids
                           if any(m.get('id') in d['machines']
                                  for m in (site.by_id[i].get('machines') or []))]
                if len(on_mach) == 1:
                    sid, via = on_mach[0], 'mach'
                else:
                    skipped[key] = 'ambiguous-name'
                    continue
        if sid is not None:
            matches[key] = {'site_id': sid, 'via': via}
    # Collisions: two catalog items matched to the same site item.
    by_site = defaultdict(list)
    for key, m in matches.items():
        by_site[m['site_id']].append(key)
    by_key = {d['key']: d for d in desired}
    folded = []
    for sid, keys in by_site.items():
        if len(keys) < 2:
            continue
        ds = [by_key[k] for k in keys]
        # Foldable only when every colliding item is the same part:
        # same normalized name, at most one distinct New SAP, and no code
        # owned by a different site item.
        names = {norm(d['name']) for d in ds}
        newsaps = {norm(d['newsap']) for d in ds if d.get('newsap')}
        code_ok = True
        for d in ds:
            for fam in FAMILY_ORDER:
                for code in d['codes'].get(fam, []):
                    owners = site.by_code_value.get(norm(code), [])
                    if owners and sid not in owners:
                        code_ok = False
        if len(names) == 1 and len(newsaps) <= 1 and code_ok:
            # Keep the strongest match as the representative; the rest fold
            # into it (their desired states are merged in merge_folded()).
            keys.sort(key=lambda k: VIA_STRENGTH[matches[k]['via']])
            keep = keys[0]
            for k in keys[1:]:
                matches[k]['fold_into'] = keep
                folded.append({'keep': keep, 'absorb': k, 'site_id': sid})
        else:
            keys.sort(key=lambda k: VIA_STRENGTH[matches[k]['via']])
            for k in keys[1:]:
                skipped[k] = 'collision-different-part'
                del matches[k]
    new_keys = [d['key'] for d in desired
                if d['key'] not in matches and d['key'] not in skipped]
    return matches, skipped, new_keys, folded, sorted(stale)


def merge_folded(desired, matches, folded):
    """Combine the desired states of folded catalog items into their keep
    item (machines unioned with pcs summed, stock/ext re-pluralitied over
    the combined rows is approximated from the folded items' values)."""
    by_key = {d['key']: d for d in desired}
    for f in folded:
        keep = by_key[f['keep']]
        absorb = by_key[f['absorb']]
        for mid, pcs in absorb['machines'].items():
            keep['machines'][mid] = keep['machines'].get(mid, 0) + pcs
        for mid, flag in absorb['dup_flags'].items():
            keep['dup_flags'].setdefault(mid, flag)
        for fam, codes in absorb['codes'].items():
            have = set(keep['codes'].setdefault(fam, []))
            keep['codes'][fam] = sorted(have | set(codes))
        if not keep.get('newsap') and absorb.get('newsap'):
            keep['newsap'] = absorb['newsap']
        if keep.get('succ') is None:
            keep['succ'] = absorb.get('succ')
        if keep.get('prNo') is None:
            keep['prNo'] = absorb.get('prNo')
        # Stock/ext: re-plurality over the COMBINED rows of both items
        # (e.g. Contactor: keep stock 0, one absorbed row stock 2, another
        # absorbed row stock 0 -> combined plurality is 0, not ambiguous).
        for fld, vals_key in (('stock', 'stock_values'),
                              ('ext', 'ext_values')):
            combined = list(keep.get(vals_key) or []) + \
                list(absorb.get(vals_key) or [])
            keep[vals_key] = combined
            val, ok = plurality(combined)
            keep[fld] = val
            keep[fld + '_ambiguous'] = ok is False
    return [d for d in desired
            if d['key'] not in {f['absorb'] for f in folded}]


def resolve_dup_groups(desired, site, resolutions):
    """Confirm identical-code duplicate (item, machine) groups.

    Same-code duplicate rows are one position recorded twice (sum) only when
    the site's current pcs for that machine already equals the summed pcs,
    or Adora recorded 'sum' in resolutions.json. Otherwise the whole item
    is skipped. Returns {catalog key: reason} for items to skip.
    """
    skip = {}
    by_key = {d['key']: d for d in desired}
    for d in desired:
        for mid in d['dup_flags']:
            res_key = f"{d['key']}|dup|{mid}"
            if resolutions.get(res_key) == 'sum':
                continue
            # Find the matched site item (set by the caller via d['site_id'])
            sid = d.get('site_id')
            if not sid:
                skip[d['key']] = 'dup-pcs-new-item'
                break
            it = site.by_id.get(sid)
            cur = {m.get('id'): m.get('pcs')
                   for m in (it.get('machines') or [])} if it else {}
            if cur.get(mid) != d['machines'].get(mid):
                skip[d['key']] = 'dup-pcs-unconfirmed'
                break
    return skip


# ---------------------------------------------------------------------------
# Diff: desired state vs site item -> import changes
# ---------------------------------------------------------------------------

def _eq(a, b):
    """JSON-level equality, treating '' and None as equal for text fields."""
    if a is None and b in (None, ''):
        return True
    if b is None and a in (None, ''):
        return True
    return a == b


def diff_item(d, site_item):
    """Import changes for one matched item. Returns (changes, problems).

    problems are field-level (name disagreement skips only the name field);
    whole-item skips are decided by the caller.
    """
    changes, problems = [], []

    def add(field, before, after):
        if not _eq(before, after):
            changes.append({'itemId': site_item['id'], 'field': field,
                            'before': before, 'after': after})

    # Name: only when every workbook row agrees on one name.
    if len(d['names']) == 1:
        if not _eq(d['names'][0], norm(site_item.get('name'))):
            # Compare against the site name normalized; store the real name.
            add('name', site_item.get('name'), d['name'])
    elif len(d['names']) > 1:
        problems.append('name-conflict')
    # New SAP: add the code to the array (never remove codes). If the code
    # is already recorded anywhere on the item (a family code), leave the
    # site's structure alone -- the identity is already there.
    present_values = {norm(c) for c in (site_item.get('newSap') or []) if c}
    for cs in (site_item.get('codeFamilies') or {}).values():
        present_values |= {norm(c) for c in cs or [] if c}
    if d.get('newsap'):
        cur = list(site_item.get('newSap') or [])
        if d['newsap'] not in cur and norm(d['newsap']) not in present_values:
            add('newSap', cur, cur + [d['newsap']])
    # Family codes: add missing codes (never remove). A code already present
    # anywhere on the item stays where the site filed it: website_data.json
    # does not carry the per-row family, so the sync must not "correct" a
    # family label it cannot verify (24 of 25 apparent diffs on live data
    # were exactly this -- the code was already there under another family).
    cur_cf = site_item.get('codeFamilies') or {}
    new_cf = {f: list(c) for f, c in cur_cf.items()}
    changed_cf = False
    for fam in FAMILY_ORDER:
        for code in d['codes'].get(fam, []):
            if norm(code) in present_values:
                continue
            have = set(new_cf.get(fam, []))
            if code not in have:
                new_cf.setdefault(fam, []).append(code)
                changed_cf = True
                present_values.add(norm(code))
    if changed_cf:
        # Drop empty families for a clean object.
        new_cf = {f: v for f, v in new_cf.items() if v}
        add('codeFamilies', cur_cf if cur_cf else None,
            new_cf if new_cf else None)
    # Stock / EXT: desired value only (None = keep current).
    if not d['stock_ambiguous'] and d.get('stock') is not None:
        add('stock', site_item.get('stock'), d['stock'])
    if not d['ext_ambiguous'] and d.get('ext') is not None:
        add('ext', site_item.get('ext'), d['ext'])
    # Reference fields.
    if d.get('succ') is not None:
        add('successor', site_item.get('successor'), d['succ'])
    if d.get('prNo') is not None:
        add('prNo', site_item.get('prNo'), d['prNo'])
    # Machines: full-array replacement, preserving the site's order and
    # appending new links at the end (never removing a link).
    cur_m = list(site_item.get('machines') or [])
    new_m = [dict(m) for m in cur_m]
    by_mid = {m.get('id'): m for m in new_m}
    for mid in sorted(d['machines']):
        pcs = d['machines'][mid]
        if mid in by_mid:
            if by_mid[mid].get('pcs') != pcs:
                by_mid[mid]['pcs'] = pcs
        else:
            new_m.append({'id': mid, 'pcs': pcs})
    if new_m != cur_m:
        add('machines', cur_m, new_m)
    return changes, problems


def check_code_conflicts(desired, site):
    """A desired New SAP / family code owned by a DIFFERENT site item than
    the one the catalog item matched -> whole-item skip (never steal a code).
    Returns {catalog key: reason}."""
    skip = {}
    for d in desired:
        sid = d.get('site_id')
        if not sid:
            continue
        if d.get('newsap'):
            owners = site.by_newsap.get(norm(d['newsap']), [])
            if owners and sid not in owners:
                skip[d['key']] = 'code-conflict-newsap'
                continue
        for fam in FAMILY_ORDER:
            for code in d['codes'].get(fam, []):
                owners = site.by_code_value.get(norm(code), [])
                if owners and sid not in owners:
                    skip[d['key']] = 'code-conflict-family'
                    break
            if d['key'] in skip:
                break
    return skip


def build_add_payload(d):
    """Payload for the `add` command: a new site item, stock/ext 0.

    The server enforces stock == 0 (INVALID_ITEM otherwise); the stock and
    EXT the workbook records are applied right after, via import.
    """
    item = {
        'id': str(uuid.uuid4()),
        'name': d['name'],
        'newSap': [d['newsap']] if d.get('newsap') else [],
        'aliases': [],
        'stock': 0,
        'ext': 0,
        'min': None,
        'machines': [{'id': mid, 'pcs': d['machines'][mid]}
                     for mid in sorted(d['machines'])],
        'criticality': None,
        'leadDays': None,
        'warehouse': '',
        'rack': '',
        'bin': '',
        'successor': d.get('succ') or '',
        'prNo': d.get('prNo') or '',
        'cls': '',
        'codeFamilies': {f: codes for f, codes in d['codes'].items()
                         if codes},
    }
    return item


def chunk_changes(changes, max_n=IMPORT_MAX_CHANGES,
                  max_bytes=IMPORT_MAX_BYTES):
    """Split import changes into server-legal chunks (<=800 changes and
    <=400,000 serialized bytes per command). Deterministic order."""
    ordered = sorted(changes, key=lambda c: (c['itemId'], c['field']))
    chunks, cur, cur_bytes = [], [], len(b'{"changes":[]}')
    for ch in ordered:
        b = len(_json_bytes(ch)) + 1
        if (cur and (len(cur) >= max_n or cur_bytes + b > max_bytes)):
            chunks.append(cur)
            cur, cur_bytes = [], len(b'{"changes":[]}')
        cur.append(ch)
        cur_bytes += b
    if cur:
        chunks.append(cur)
    return chunks


def validate_payload(action, payload):
    """Check a command payload against the server's exact key sets."""
    keys = set(payload.keys())
    if keys != EXPECTED_KEYS[action]:
        raise ValueError(
            f'{action}: payload keys {sorted(keys)} != '
            f'expected {sorted(EXPECTED_KEYS[action])}')
    if action == 'add':
        item = payload['item']
        if not ADD_REQUIRED_KEYS <= set(item.keys()):
            raise ValueError('add: item missing required keys')
        if not set(item.keys()) <= ADD_ALLOWED_KEYS:
            raise ValueError('add: item has disallowed keys')
        if item.get('stock') != 0:
            raise ValueError('add: stock must be 0')
        if item.get('ext') != 0:
            raise ValueError('add: ext must be 0')
    if action == 'import':
        chs = payload['changes']
        if len(chs) > MAX_CHANGES_PER_CALL:
            raise ValueError('import: too many changes in one call')
        seen = set()
        for c in chs:
            if set(c.keys()) != {'itemId', 'field', 'before', 'after'}:
                raise ValueError('import: bad change shape')
            if c['field'] not in IMPORT_FIELDS:
                raise ValueError(f"import: field {c['field']} not allowed")
            k = (c['itemId'], c['field'])
            if k in seen:
                raise ValueError(f'import: duplicate {k}')
            seen.add(k)
    size = len(_json_bytes(payload))
    limit = IMPORT_MAX_BYTES + 100_000 if action == 'import' else NON_IMPORT_MAX_BYTES
    if size > limit:
        raise ValueError(f'{action}: payload {size} bytes exceeds {limit}')


# ---------------------------------------------------------------------------
# Supabase client (stdlib urllib; token lives in memory only)
# ---------------------------------------------------------------------------

class SyncError(Exception):
    pass


class ServerRejected(SyncError):
    def __init__(self, code):
        super().__init__(f'server rejected: {code}')
        self.code = code


class OutcomeUnknown(SyncError):
    pass


# Server error codes the transport treats as explicit rejections.
SAFE_CODES = {'RATE_LIMIT', 'CONFIRMATION_REQUIRED', 'INVALID_BACKUP',
              'FORBIDDEN', 'STALE_VERSION', 'STALE_VALUE', 'STALE_GENERATION',
              'DUPLICATE', 'IDEMPOTENCY_CONFLICT', 'INVALID_COMMAND',
              'INVALID_STOCK_PACKET', 'INVALID_PROPOSAL', 'INVALID_REQUEST',
              'INSUFFICIENT_STOCK', 'MERGE_CONFLICT', 'INVALID_MERGE',
              'INVALID_ITEM', 'INVALID_MACHINE', 'INVALID_LIST',
              'INVALID_PLAN', 'INVALID_QUANTITY', 'INVALID_SOURCE',
              'INVALID_RESOLUTION', 'INVALID_ASSESSMENT', 'INVALID_IMPORT',
              'INVALID_EDIT', 'INVALID_KEY', 'NOT_FOUND', 'UNINITIALIZED',
              'STALE_SOURCE', 'STALE_CODE_PLAN', 'STALE_GENERATION',
              'ISSUE_NO_LONGER_OPEN', 'CODE_PLAN_PENDING',
              'NO_SOURCE_CONFLICT', 'UNRESOLVED_SOURCE', 'BELOW_COMMITTED_RECEIPTS',
              'OVER_RECEIPT', 'INVALID_RECEIPT', 'DUPLICATE_REFERENCE',
              'INVALID_GENERATION', 'INVALID_SERVER_STATE'}


class Supabase:
    def __init__(self, url=SUPABASE_URL, anon_key=ANON_KEY):
        self.url = url.rstrip('/')
        self.anon_key = anon_key
        self.token = None
        self.token_at = 0.0
        self.token_expires = 0
        self.email = None
        self.password = None

    def _http(self, path, body, token=None, timeout=30):
        """POST with retries on transport errors (reads are safe to retry;
        commands are retried with the IDENTICAL body, so the server's
        idempotency key makes a replay return the original result)."""
        import http.client
        data = _json_bytes(body)
        req = urllib.request.Request(
            self.url + path, data=data, method='POST',
            headers={'Content-Type': 'application/json',
                     'apikey': self.anon_key,
                     **({'Authorization': 'Bearer ' + token}
                        if token else {})})
        last = None
        for attempt in (1, 2, 3, 4):
            try:
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    return resp.status, resp.read()
            except urllib.error.HTTPError as e:
                return e.code, e.read()
            except (urllib.error.URLError, TimeoutError,
                    http.client.IncompleteRead,
                    http.client.RemoteDisconnected) as e:
                last = e
                if attempt < 4:
                    warn(f'{path}: transport error ({e}); retry '
                         f'{attempt}/4')
                    time.sleep(2 * attempt)
        raise SyncError(f'network error calling {path} after 4 tries: {last}')

    def _rpc(self, name, args, token=None):
        status, raw = self._http(f'/rest/v1/rpc/{name}', args, token=token)
        try:
            parsed = json.loads(raw.decode('utf-8'))
        except Exception:
            raise SyncError(f'{name}: non-JSON response (HTTP {status})')
        if status in (401, 403):
            raise ServerRejected('FORBIDDEN')
        if status == 429:
            raise ServerRejected('RATE_LIMIT')
        if status >= 400:
            msg = parsed.get('message') if isinstance(parsed, dict) else None
            if msg in SAFE_CODES:
                raise ServerRejected(msg)
            raise SyncError(f'{name}: HTTP {status}: {str(parsed)[:300]}')
        return parsed

    def sign_in(self, email, password):
        self.email, self.password = email, password
        status, raw = self._http('/auth/v1/token?grant_type=password',
                                 {'email': email, 'password': password})
        try:
            d = json.loads(raw.decode('utf-8'))
        except Exception:
            raise SyncError('sign-in: non-JSON response')
        if status != 200 or not d.get('access_token'):
            raise SyncError('sign-in failed (check the sync user + secrets)')
        self.token = d['access_token']
        self.token_at = time.time()
        self.token_expires = int(d.get('expires_in') or 3600)
        log('signed in as the sync user (token in memory only)')
        return True

    def _ensure_token(self):
        if not self.token:
            raise SyncError('not signed in')
        if time.time() - self.token_at > max(60, self.token_expires - 600):
            log('token near expiry; re-signing in')
            self.sign_in(self.email, self.password)

    def read_team(self):
        return self._rpc('inventory_live_team', {})

    def read_owner(self):
        self._ensure_token()
        d = self._rpc('inventory_live_owner', {}, token=self.token)
        if not isinstance(d.get('state'), dict) or \
                not isinstance(d.get('state', {}).get('version'), int):
            raise SyncError('owner read: unexpected response shape')
        return d

    def safety_lite(self, reason):
        """Server-side safety copy before writes. The reason
        'before-workbook-sync' is not one the UI uses; if the server
        rejects it, warn and continue -- the full owner-state backup JSON
        (saved locally) is the primary safety net."""
        self._ensure_token()
        try:
            self._rpc('inventory_live_safety_lite', {'p_reason': reason},
                      token=self.token)
            log(f'safety_lite ok ({reason})')
            return True
        except (ServerRejected, SyncError) as e:
            warn(f'safety_lite failed ({e}); continuing -- the JSON backup '
                 'is the safety net')
            return False

    def command(self, action, payload, expected_version):
        """One command, with an idempotency-aware retry: on a transport
        error the outcome is unknown, so the IDENTICAL command (same p_key)
        is sent once more -- the server replays it from the receipt if it
        was already applied, or applies it now. Server rejections are
        never retried."""
        self._ensure_token()
        validate_payload(action, payload)
        key = str(uuid.uuid4())
        body = {'p_action': action, 'p_payload': payload,
                'p_expected': expected_version, 'p_key': key}
        try:
            result = self._rpc('inventory_live_command', body,
                               token=self.token)
        except SyncError as e:
            if isinstance(e, ServerRejected):
                raise
            warn(f'command {action}: transport error ({e}); retrying once '
                 'with the same idempotency key')
            try:
                result = self._rpc('inventory_live_command', body,
                                   token=self.token)
            except SyncError as e2:
                if isinstance(e2, ServerRejected):
                    raise
                raise OutcomeUnknown(
                    f'command {action}: outcome unknown after retry ({e2})')
        if not isinstance(result, dict) or \
                result.get('version') != expected_version + 1:
            raise OutcomeUnknown(
                f"command {action}: bad result version "
                f"(expected {expected_version + 1}, got {result})")
        return result


# ---------------------------------------------------------------------------
# Plan: matching + diff + adds + chunks + publish decision
# ---------------------------------------------------------------------------

def build_plan(desired, site, mapping, resolutions, data_generated,
               generation=None):
    """Compute the full sync plan from desired catalog state + site state."""
    matches, skipped, new_keys, folded, stale = match_items(
        desired, site, mapping, resolutions)
    by_key = {d['key']: d for d in desired}
    for key, m in matches.items():
        by_key[key]['site_id'] = m['site_id']
        by_key[key]['via'] = m['via']
    desired = merge_folded(desired, matches, folded)
    # Re-attach site ids after folding (keep items carry the merged state).
    for key, m in matches.items():
        if 'fold_into' not in m and key in by_key:
            by_key[key]['site_id'] = m['site_id']
    skip = dict(skipped)
    skip.update(resolve_dup_groups(desired, site, resolutions))
    skip.update(check_code_conflicts(desired, site))
    # Stock/EXT ambiguity skips the whole item (design 5.5) -- matched or
    # new: a new item with an ambiguous stock would otherwise be added
    # with stock 0 and the disagreement silently lost.
    for d in desired:
        if d['key'] in skip:
            continue
        if d.get('stock_ambiguous'):
            skip[d['key']] = 'stock-ambiguous'
        elif d.get('ext_ambiguous'):
            skip[d['key']] = 'ext-ambiguous'
    # Diffs for matched, non-skipped items.
    changes, field_problems = [], {}
    site_only_links = []
    matched_ids = {m['site_id'] for m in matches.values()}
    for d in desired:
        sid = d.get('site_id')
        if not sid or d['key'] in skip:
            continue
        matched_ids.add(sid)
        item = site.by_id[sid]
        chs, probs = diff_item(d, item)
        changes.extend(chs)
        if probs:
            field_problems[d['key']] = probs
        # Site machine links the workbook does not have: kept, reported.
        for m in item.get('machines') or []:
            if m.get('id') not in d['machines']:
                site_only_links.append({'site_id': sid,
                                        'name': item.get('name'),
                                        'machine': m.get('id'),
                                        'pcs': m.get('pcs')})
    # New items: add payload + follow-up stock/ext import changes.
    adds, add_changes = [], []
    for key in new_keys:
        d = by_key[key]
        if key in skip:
            continue
        item = build_add_payload(d)
        adds.append({'key': key, 'name': d['name'], 'item': item})
        if not d.get('stock_ambiguous') and d.get('stock') is not None:
            add_changes.append({'itemId': item['id'], 'field': 'stock',
                                'before': 0, 'after': d['stock']})
        if not d.get('ext_ambiguous') and d.get('ext') is not None:
            add_changes.append({'itemId': item['id'], 'field': 'ext',
                                'before': 0, 'after': d['ext']})
    all_changes = changes + add_changes
    chunks = chunk_changes(all_changes)
    site_only_items = [{'id': sid, 'name': it.get('name')}
                       for sid, it in site.by_id.items()
                       if sid not in matched_ids]
    clean = not skip and not field_problems
    plan = {
        'data_generated': data_generated,
        'generation': generation,
        'matched': len([d for d in desired if d.get('site_id')
                        and d['key'] not in skip]),
        'new': len(adds),
        'skipped': [{'key': k, 'name': by_key[k]['name'], 'reason': r}
                    for k, r in sorted(skip.items())],
        'folded': folded,
        'stale_mappings': stale,
        'field_problems': field_problems,
        'adds': adds,
        'import_changes': all_changes,
        'import_chunks': chunks,
        'site_only_items': site_only_items,
        'site_only_links': site_only_links,
        'clean': clean,
        'publish': clean,
        'via_counts': Counter(m.get('via') for m in matches.values()),
    }
    return plan


# ---------------------------------------------------------------------------
# Reports (JSON + Markdown) and the apply executor
# ---------------------------------------------------------------------------

def run_stamp():
    return datetime.now(timezone.utc).strftime('%Y-%m-%d-%H%M')


def packet_for_plan(plan):
    """The exact commands the run would send (dry-run artifact)."""
    cmds = [{'action': 'add', 'payload': {'item': a['item']}}
            for a in plan['adds']]
    cmds += [{'action': 'import', 'payload': {'changes': ch}}
             for ch in plan['import_chunks']]
    if plan['publish']:
        # Generation only moves on publish, so the plan-time generation is
        # the right expectedGeneration for the packet.
        cmds.append({'action': 'publish',
                     'payload': {'expectedGeneration': plan.get('generation')}})
    return cmds


def persist_mapping(out_dir, mapping, desired, plan, include_adds):
    """Persist mapping.json to the out-dir.

    The confirmed matches from this run (desired items with a site_id)
    plus the previously recorded mapping. In --apply mode the items
    just added are included too (they now exist on the site); in
    --dry-run they are NOT (their ids are only planned, the site items
    do not exist yet). Keys that no longer exist in the desired catalog
    are pruned. Written on EVERY run, even when nothing changed: the
    workflow commits this file on every run and the next run reads it.
    """
    new_mapping = dict(mapping)
    by_key = {d['key']: d for d in desired}
    for key, m in ((k, v) for k, v in
                   [(d['key'], d.get('site_id')) for d in desired
                    if d.get('site_id')]):
        new_mapping[key] = m
    if include_adds:
        for a in plan['adds']:
            new_mapping[a['key']] = a['item']['id']
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    (out / 'mapping.json').write_text(json.dumps(
        {'version': 1,
         'updated': datetime.now(timezone.utc).isoformat(),
         'items': {k: {'siteId': v,
                       'name': by_key[k]['name']} for k, v in
                   sorted(new_mapping.items()) if k in by_key}},
        ensure_ascii=False, indent=2), encoding='utf-8')
    log(f'mapping.json updated ({len(new_mapping)} entries)')


def persist_resolutions(out_dir, resolutions):
    """Persist resolutions.json to the out-dir, unchanged.

    Resolutions are Adora's recorded decisions (skip / sum / explicit
    site id); the script never invents them, but it must write the file
    back on EVERY run — even empty — so the file exists for the workflow
    to commit and for the next run to read.
    """
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    (out / 'resolutions.json').write_text(
        json.dumps(dict(resolutions), ensure_ascii=False, indent=2),
        encoding='utf-8')
    log(f'resolutions.json persisted ({len(resolutions)} entries)')


def write_reports(out_dir, plan, run_id, mode, version_before,
                  generation_before, version_after=None,
                  generation_after=None, errors=None):
    reports_dir = Path(out_dir) / 'reports'
    reports_dir.mkdir(parents=True, exist_ok=True)
    by_field = Counter(c['field'] for c in plan['import_changes'])
    report = {
        'run_id': run_id, 'mode': mode,
        'generated_at_utc': datetime.now(timezone.utc).isoformat(),
        'data_generated': plan['data_generated'],
        'owner_version_before': version_before,
        'owner_generation_before': generation_before,
        'owner_version_after': version_after,
        'owner_generation_after': generation_after,
        'matched': plan['matched'], 'new': plan['new'],
        'adds': [{'key': a['key'], 'name': a['name'],
                  'item_id': a['item']['id']} for a in plan['adds']],
        'import_change_count': len(plan['import_changes']),
        'import_changes_by_field': dict(by_field),
        'import_chunk_count': len(plan['import_chunks']),
        'skipped': plan['skipped'],
        'folded': plan['folded'],
        'stale_mappings': plan['stale_mappings'],
        'field_problems': plan['field_problems'],
        'site_only_items': plan['site_only_items'],
        'site_only_links': plan['site_only_links'],
        'clean': plan['clean'],
        'published': bool(plan['publish'] and mode == 'apply'
                          and not errors),
        'errors': errors or [],
        'packet': packet_for_plan(plan),
    }
    (reports_dir / f'{run_id}.json').write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    # Standalone import packet: the exact commands the run would send
    # (add/import/publish with their payloads), so the dry-run artifact
    # can be reviewed -- or applied by hand -- without the full report.
    (reports_dir / f'{run_id}-import-packet.json').write_text(
        json.dumps({'run_id': run_id, 'mode': mode,
                    'generated_at_utc': report['generated_at_utc'],
                    'commands': report['packet']},
                   ensure_ascii=False, indent=2), encoding='utf-8')
    lines = [
        f'# تقرير مزامنة الموقع — {run_id}',
        '',
        f'- الوضع: {mode} · بيانات الورك بوك بتاريخ {plan["data_generated"]}',
        f'- إصدار المسودة قبل التشغيل: {version_before} · الجيل: {generation_before}',
    ]
    if version_after is not None:
        lines.append(f'- إصدار المسودة بعد التشغيل: {version_after} · الجيل: {generation_after}')
    lines += [
        f'- أصناف مطابقة: {plan["matched"]} · أصناف جديدة: {plan["new"]} '
        f'(إضافة: {len(plan["adds"])}) · متخطاة: {len(plan["skipped"])}',
        f'- فروق import: {len(plan["import_changes"])} '
        f'({dict(by_field)}) في {len(plan["import_chunks"])} مجموعة',
        f'- التشغيل نظيف: {"نعم" if plan["clean"] else "لا"}',
        f'- تم النشر: {"نعم" if report["published"] else "لا"}',
        '',
    ]
    if plan['skipped']:
        lines.append('## المتخطاة (لم تتغير — تحتاج قرارك)')
        for s in plan['skipped'][:100]:
            lines.append(f'- {s["name"]} — {s["reason"]}')
        if len(plan['skipped']) > 100:
            lines.append(f'- ... و{len(plan["skipped"]) - 100} غيرها (انظر ملف JSON)')
        lines.append('')
    if plan['folded']:
        lines.append('## صفوف كتالوج اندمجت في صنف موقع واحد (نفس الصنف)')
        for f in plan['folded']:
            lines.append(f'- {f["absorb"]} ← {f["keep"]}')
        lines.append('')
    if plan['site_only_items']:
        lines.append(f'## أصناف في الموقع فقط (لم تحذف — للعلم): '
                     f'{len(plan["site_only_items"])}')
        for it in plan['site_only_items'][:20]:
            lines.append(f'- {it["name"]}')
        lines.append('')
    if plan['site_only_links']:
        lines.append(f'## روابط ماكينات في الموقع فقط (بقيت كما هي): '
                     f'{len(plan["site_only_links"])}')
        for li in plan['site_only_links'][:20]:
            lines.append(f'- {li["name"]} — {li["machine"]} ({li["pcs"]} PCS)')
        lines.append('')
    if errors:
        lines.append('## أخطاء')
        for e in errors:
            lines.append(f'- {e}')
        lines.append('')
    if mode == 'dry-run':
        lines += ['## الخطوة التالية',
                  'هذا تقرير فقط — لم يكتب شيء في Supabase. راجع المتخطاة '
                  'أعلاه، ولو كل شيء سليم شغّل الـ workflow بوضع apply.']
    (reports_dir / f'{run_id}.md').write_text(
        '\n'.join(lines), encoding='utf-8')
    return reports_dir / f'{run_id}.md'


def execute_apply(sb, plan, owner, out_dir, run_id, prune=False, prune_max=30):
    """Execute the plan: safety backup, adds, import chunks, publish iff
    clean. Returns (version_after, generation_after, errors)."""
    version = owner['state']['version']
    generation = owner['state']['generation']
    errors = []
    # 1. Safety: server-side copy + full owner-state backup JSON (the
    #    rollback artifact; same shape the site UI downloads).
    sb.safety_lite('before-workbook-sync')
    backup = {'kind': 'inventory.live.merge-backup', 'format': 1,
              'createdAt': datetime.now(timezone.utc).isoformat(),
              'version': version, 'generation': generation, 'owner': owner}
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    (out / 'last-owner-backup.json').write_text(
        json.dumps(backup, ensure_ascii=False), encoding='utf-8')
    log('owner-state backup saved (site-sync/last-owner-backup.json)')
    # 2. Adds (one command each, sequential).
    for a in plan['adds']:
        try:
            r = sb.command('add', {'item': a['item']}, version)
        except ServerRejected as e:
            if e.code == 'STALE_VERSION':
                raise
            errors.append(f"add {a['name']}: {e}")
            return version, generation, errors
        except (SyncError, OutcomeUnknown) as e:
            if isinstance(e, OutcomeUnknown):
                raise
            errors.append(f"add {a['name']}: {e}")
            return version, generation, errors
        version = r['version']
        generation = r.get('generation', generation)
        log(f"added {a['name']} (version {version})")
    # 3. Import chunks.
    for i, ch in enumerate(plan['import_chunks']):
        try:
            r = sb.command('import', {'changes': ch}, version)
        except ServerRejected as e:
            if e.code == 'STALE_VERSION':
                raise
            errors.append(f'import chunk {i + 1}/{len(plan["import_chunks"])}: {e}')
            return version, generation, errors
        except (SyncError, OutcomeUnknown) as e:
            if isinstance(e, OutcomeUnknown):
                raise
            errors.append(f'import chunk {i + 1}/{len(plan["import_chunks"])}: {e}')
            return version, generation, errors
        version = r['version']
        generation = r.get('generation', generation)
        log(f'import chunk {i + 1}/{len(plan["import_chunks"])} '
            f'({len(ch)} changes, version {version})')
      # 3b. Optional safe manual prune of site-only items (capped at prune_max).
    if prune and plan.get('site_only_items'):
        prune_ids = [it['id'] for it in plan['site_only_items'] if it.get('id')]
        if len(prune_ids) > prune_max:
            warn(f'PRUNE REFUSED: {len(prune_ids)} site-only items exceeds safety limit ({prune_max})')
        elif prune_ids:
            try:
                pr = sb._rpc('inventory_live_prune_items',
                             {'p_ids': prune_ids, 'p_expected': version, 'p_max': prune_max},
                             token=sb.token)
                version = pr.get('version', version)
                generation = pr.get('generation', generation)
                log(f"pruned {len(pr.get('deleted') or [])} site-only items "
                    f"(skipped_linked={len(pr.get('skipped_linked') or [])}, version {version})")
            except (ServerRejected, SyncError) as e:
                errors.append(f'prune: {e}')
                return version, generation, errors
    # 4. Publish only on a clean run.
    if plan['publish']:
        try:
            r = sb.command('publish',
                           {'expectedGeneration': generation}, version)
        except ServerRejected as e:
            if e.code == 'STALE_GENERATION':
                # Someone published concurrently; check whether the draft
                # is already the published snapshot.
                team = sb.read_team()
                if team.get('generation') == generation + 1:
                    log('already published by a concurrent publish')
                    return version, generation + 1, errors
            errors.append(f'publish: {e}')
            return version, generation, errors
        except (SyncError, OutcomeUnknown) as e:
            errors.append(f'publish: {e}')
            return version, generation, errors
        version = r['version']
        generation = r.get('generation', generation)
        log(f'published (generation {generation})')
    return version, generation, errors


def apply_with_retry(sb, plan_builder, out_dir, run_id, prune=False, prune_max=30):
    """Run the apply phase; on STALE_VERSION or an unknown command outcome,
    re-read the owner state and rebuild the plan once (already-executed
    commands are reflected in the fresh state, so they are not repeated).
    Returns (plan, first_version, first_generation, version_after,
    generation_after, errors)."""
    first_version = first_generation = None
    for attempt in (1, 2):
        owner = sb.read_owner()
        if first_version is None:
            first_version = owner['state']['version']
            first_generation = owner['state']['generation']
        plan, _ = plan_builder(owner)
        log(f'plan: matched {plan["matched"]}, new {plan["new"]}, '
            f'skipped {len(plan["skipped"])}, import changes '
            f'{len(plan["import_changes"])} in {len(plan["import_chunks"])} chunks')
        try:
            version, generation, errors = execute_apply(
                sb, plan, owner, out_dir, run_id, prune=prune, prune_max=prune_max)
            return (plan, first_version, first_generation, version,
                    generation, errors)
        except ServerRejected as e:
            if e.code == 'STALE_VERSION' and attempt == 1:
                warn('STALE_VERSION mid-run; re-reading owner state and '
                     'rebuilding the plan once')
                continue
            raise
        except OutcomeUnknown:
            if attempt == 1:
                warn('command outcome unknown; re-reading owner state and '
                     'rebuilding the plan once')
                continue
            raise
    raise SyncError('STALE_VERSION persisted after rebuild')


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description='Sync the inventory site from '
                                            'website_data.json')
    ap.add_argument('--check-matching', action='store_true',
                    help='match the catalog against the public team snapshot '
                         'only (no auth, no writes)')
    ap.add_argument('--dry-run', action='store_true',
                    help='sign in, read owner state, compute the diff, '
                         'write the report (DEFAULT; no writes)')
    ap.add_argument('--apply', action='store_true',
                    help='execute the sync (adds, imports, publish if clean)')
    ap.add_argument('--prune', action='store_true',
                    help='safely delete site-only items missing from workbook (manual only)')
    ap.add_argument('--prune-max', type=int, default=30,
                    help='max items allowed to be pruned in one run (default 30)')
    ap.add_argument('--data', default=str(DEFAULT_DATA))
    ap.add_argument('--out-dir', default=str(DEFAULT_OUT))
    ap.add_argument('--team-file', default=None,
                    help='testing hook: read the team snapshot from a JSON '
                         'file instead of the RPC (check-matching only)')
    args = ap.parse_args(argv)
    mode = 'apply' if args.apply else (
        'check-matching' if args.check_matching else 'dry-run')
    run_id = run_stamp()
    log(f'mode: {mode} (run {run_id})')

    data = load_json(args.data)
    if not data or 'catalog' not in data or 'usage' not in data:
        print(f'ERROR: {args.data} is not a valid website_data.json',
              file=sys.stderr)
        return 2
    log(f"data: generated {data.get('generated')}, catalog "
        f"{len(data['catalog'])}, usage {len(data['usage'])}")
    pairs = load_merges()
    catalog = data['catalog']
    rows = resolve_rows(data)
    catalog, rows, applied, merge_problems = apply_merges(
        catalog, rows, pairs)
    for p in merge_problems:
        warn(f'merges.json: {p}')
    desired = build_desired(catalog, rows)
    mapping = load_mapping(DEFAULT_MAPPING)
    resolutions = load_resolutions(DEFAULT_RESOLUTIONS)
    log(f'mapping.json: {len(mapping)} entries; '
        f'resolutions.json: {len(resolutions)} entries')

    if mode == 'check-matching':
        sb = Supabase()
        if args.team_file:
            team = load_json(args.team_file)
            if not team or 'items' not in team:
                print(f'ERROR: {args.team_file} is not a team snapshot',
                      file=sys.stderr)
                return 2
            log(f'team snapshot from file {args.team_file}')
        else:
            team = sb.read_team()
        log(f"team snapshot: generation {team.get('generation')}, "
            f"{len(team.get('items', []))} items, machineRows "
            f"{team.get('machineRows')}")
        site = SiteIndex(team.get('items', []))
        plan = build_plan(desired, site, mapping, resolutions,
                          data.get('generated'),
                          generation=team.get('generation'))
        print(f"MATCHED {plan['matched']}  NEW {plan['new']}  "
              f"SKIPPED {len(plan['skipped'])}  "
              f"FOLDED {len(plan['folded'])}")
        for s in plan['skipped'][:50]:
            print(f"  SKIP {s['name']} -- {s['reason']}")
        for f in plan['folded'][:20]:
            print(f"  FOLD {f['absorb']} into {f['keep']}")
        print(f"via: {dict(plan['via_counts'])}")
        print(f"site-only items: {len(plan['site_only_items'])}")
        return 0

    email = os.environ.get('SUPABASE_SYNC_EMAIL')
    password = os.environ.get('SUPABASE_SYNC_PASSWORD')
    if not email or not password:
        print('ERROR: SUPABASE_SYNC_EMAIL / SUPABASE_SYNC_PASSWORD are not '
              'set.\nSet them as GitHub Secrets in the repo (Settings -> '
              'Secrets and variables -> Actions); never put them in chat or '
              'in a file.', file=sys.stderr)
        return 2
    sb = Supabase()
    try:
        sb.sign_in(email, password)
    except SyncError as e:
        print(f'ERROR: {e}', file=sys.stderr)
        return 2

    def plan_builder(owner):
        # The draft generation must equal the published generation, or the
        # owner read is inconsistent with what the team sees.
        team = sb.read_team()
        if owner['state'].get('generation') != team.get('generation'):
            raise SyncError(
                'owner generation '
                f"({owner['state'].get('generation')}) != published "
                f"generation ({team.get('generation')}); refusing to sync "
                'until they agree (publish or refresh the site first)')
        site = SiteIndex(owner.get('items', []))
        plan = build_plan(desired, site, mapping, resolutions,
                          data.get('generated'),
                          generation=owner['state'].get('generation'))
        return plan, owner

    errors = []
    if mode == 'dry-run':
        try:
            owner = sb.read_owner()
            plan, _ = plan_builder(owner)
        except SyncError as e:
            print(f'ERROR: {e}', file=sys.stderr)
            return 2
        version_before = owner['state']['version']
        generation_before = owner['state']['generation']
        log(f"plan: matched {plan['matched']}, new {plan['new']}, "
            f"skipped {len(plan['skipped'])}, import changes "
            f"{len(plan['import_changes'])} in "
            f"{len(plan['import_chunks'])} chunks; "
            f"clean={plan['clean']}")
        report = write_reports(args.out_dir, plan, run_id, mode,
                               version_before, generation_before,
                               errors=errors)
        # Persist the state files on EVERY run, dry-run included: the
        # workflow commits mapping.json on every run, and the next run
        # reads it. (Planned adds are NOT persisted in dry-run — their
        # site items do not exist yet.)
        persist_mapping(args.out_dir, mapping, desired, plan,
                        include_adds=False)
        persist_resolutions(args.out_dir, resolutions)
        print(f'dry-run complete (no writes). Report: {report}')
        print(f"matched {plan['matched']} | new {plan['new']} | skipped "
              f"{len(plan['skipped'])} | import changes "
              f"{len(plan['import_changes'])} | publish would be "
              f"{'YES' if plan['publish'] else 'NO (dirty run)'}")
        return 0

    # --apply
    try:
        plan, version_before, generation_before, version_after, \
            generation_after, errors = apply_with_retry(
                sb, plan_builder, args.out_dir, run_id,
                prune=args.prune, prune_max=args.prune_max)
    except (SyncError, ServerRejected) as e:
        print(f'ERROR: apply failed: {e}', file=sys.stderr)
        return 2
    report = write_reports(args.out_dir, plan, run_id, mode,
                           version_before, generation_before,
                           version_after=version_after,
                           generation_after=generation_after,
                           errors=errors)
    print(f'apply complete. Report: {report}')
    print(f"matched {plan['matched']} | new {plan['new']} | skipped "
          f"{len(plan['skipped'])} | import changes "
          f"{len(plan['import_changes'])} | version {version_before} -> "
          f"{version_after} | generation {generation_before} -> "
          f"{generation_after}")
    if errors:
        print('ERRORS:', *errors, sep='\n  - ', file=sys.stderr)
        return 2
    # Persist the confirmed mapping (incl. the items just added) and the
    # resolutions, so the next run starts from them.
    persist_mapping(args.out_dir, mapping, desired, plan, include_adds=True)
    persist_resolutions(args.out_dir, resolutions)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
