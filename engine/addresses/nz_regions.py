"""New Zealand regions and the code the courier portal uses for each ('Auckland' -> AUCK). A New Zealand address's
region goes into the courier CSV as that code, whatever the file wrote: the name, the official ISO code (AUK), the
codes Toll used before (AUC) or the portal's own.

The codes start as the ones the user read off the portal (DEFAULT_CODES) and are kept in data/nz_region_codes.json.
Update in bulk keeps them current: when the portal's verified addresses give a New Zealand entry a different code
for its region, that code is learnt (learn()), so the next CSV uses it. Chatham Islands has no portal code yet: its
value is sent as written.
"""
import json
import os
import re
import threading

from engine.core import paths

# Each region: its names and the codes it is also written as (ISO 3166-2:NZ, then Toll's older city codes)
REGIONS = {
    'Northland': ('NTL',),
    'Auckland': ('AUK', 'AUC'),
    'Waikato': ('WKO',),
    'Bay of Plenty': ('BOP', 'MOU'),
    'Gisborne': ('GIS',),
    "Hawke's Bay": ('HKB', 'Hawkes Bay'),
    'Taranaki': ('TKI',),
    'Manawatū-Whanganui': ('MWT', 'Manawatu-Whanganui', 'Manawatu-Wanganui', 'Manawatu'),
    'Wellington': ('WGN', 'WEL'),
    'Tasman': ('TAS',),  # TAS on its own is Tasmania: only an address already known to be in NZ reads it as Tasman
    'Nelson': ('NSN',),
    'Marlborough': ('MBH',),
    'West Coast': ('WTC',),
    'Canterbury': ('CAN', 'CHR'),
    'Otago': ('OTA',),
    'Southland': ('STL',),
    'Chatham Islands': ('CIT', 'Chatham Islands Territory'),
}
# The portal's codes, as the user read them off it (2026-12-14)
DEFAULT_CODES = {
    'Northland': 'NORT', 'Auckland': 'AUCK', 'Waikato': 'WAIK', 'Bay of Plenty': 'BOPL', 'Gisborne': 'GISB',
    "Hawke's Bay": 'HAWK', 'Taranaki': 'TARA', 'Manawatū-Whanganui': 'MANA', 'Wellington': 'WELL', 'Tasman': 'TASM',
    'Nelson': 'NELS', 'Marlborough': 'MARL', 'West Coast': 'WEST', 'Canterbury': 'CANT', 'Otago': 'OTAG',
    'Southland': 'SOUT',
}
_CODE = re.compile(r'^[A-Z]{2,6}$')
_lock = threading.Lock()


def _key(text):
    """Comparison key: capitals, macrons, apostrophes and spacing ignored ('Manawatū-Whanganui' == 'manawatu whanganui')."""
    text = str(text or '').lower().replace('ū', 'u').replace('ā', 'a').replace('ō', 'o').replace('ē', 'e').replace('ī', 'i')
    return " ".join(re.sub(r"['’]", '', re.sub(r'[^0-9a-z\'’]+', ' ', text)).split())


def _path():
    # WAREHOUSE_NZ_REGION_CODES: the tests' own copy (tests/conftest.py), never the real data/ file
    return os.environ.get('WAREHOUSE_NZ_REGION_CODES') or os.path.join(paths.DATA_DIR, 'nz_region_codes.json')


def codes():
    """{region: portal code}: the defaults with what the file has learnt on top."""
    try:
        with open(_path(), encoding='utf-8') as f:
            saved = json.load(f)
        saved = {r: str(c).upper() for r, c in (saved.get('codes') or {}).items() if r in REGIONS and _CODE.match(str(c).upper())}
    except (OSError, ValueError, AttributeError):
        saved = {}
    return {**DEFAULT_CODES, **saved}


def region_of(text, with_tas=True):
    """The region a value names, by name, any code it's written as, or its portal code; else None."""
    k = _key(text)
    if not k or (not with_tas and k == 'tas'):
        return None
    current = codes()
    for region, also in REGIONS.items():
        if k == _key(region) or k in {_key(a) for a in also} or k == _key(current.get(region)):
            return region
    return None


def is_region(text):
    """A New Zealand region by any of its names or codes. TAS alone isn't one (it's Tasmania)."""
    return region_of(text, with_tas=False) is not None


def code_for(text):
    """The portal code for a New Zealand address's region ('Auckland', 'AUK' -> 'AUCK'), or None (not a region, or one
    with no portal code yet)."""
    region = region_of(text)
    return codes().get(region) if region else None


def learn(was, now):
    """Update in bulk: the portal verified a New Zealand address whose region was `was` with `now`. When `now` is a code
    and `was` names a region whose code differs, the portal's code is kept for that region. Returns the region learnt."""
    now = str(now or '').strip().upper()
    region = region_of(was) or region_of(now)
    if not region or not _CODE.match(now) or region_of(now) not in (None, region) or codes().get(region) == now:
        return None
    if _key(now) in {_key(region)} | {_key(a) for a in REGIONS[region]} - {_key(codes().get(region))}:
        return None  # a name or an old code (AUK), not the portal's code
    with _lock:
        try:
            with open(_path(), encoding='utf-8') as f:
                data = json.load(f)
        except (OSError, ValueError):
            data = {}
        data.setdefault('codes', {})[region] = now
        os.makedirs(os.path.dirname(_path()), exist_ok=True)
        with open(_path() + '.tmp', 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(_path() + '.tmp', _path())
    return region
