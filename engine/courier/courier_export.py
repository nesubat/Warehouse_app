"""Courier consignment CSV and label-map JSON for the Packing Labels tool.

One CSV row per pack (= one packing label = one carton). Packs going to the same delivery address
form one consignment: the first row of a consignment carries the consignment reference, later rows
leave it blank and repeat the exact same address so the courier joins them.
"""
from engine.core import paths
import csv
import json
import os
import re
from collections import Counter
from datetime import date

from engine.packing_labels.packing_label_generator import _address_key, _norm, assign_label_numbers, assign_barcodes, normalize_postcode, STREET_TYPES
from engine.courier.packing_specs import SpecStore, MAX_KG, _num as _round_to, split_count
from engine.addresses import nz_regions

AU_STATES = {'VIC', 'NSW', 'QLD', 'SA', 'WA', 'TAS', 'NT', 'ACT'}
# New Zealand regions: the official ISO 3166-2:NZ codes, plus the codes Toll's portal uses
# (AUC Auckland, CHR Christchurch, WEL Wellington, MOU Mount Maunganui). TAS is also Tasmania,
# so on its own it means Australia.
NZ_REGIONS = {'AUK', 'BOP', 'CAN', 'CIT', 'GIS', 'HKB', 'MBH', 'MWT', 'NSN', 'NTL', 'OTA', 'STL', 'TAS',
              'TKI', 'WGN', 'WKO', 'WTC',
              'AUC', 'CHR', 'WEL', 'MOU'}
STATES = AU_STATES | NZ_REGIONS
_STATE_PATTERN = "|".join(sorted(STATES))
COUNTRIES = {'australia': 'AU', 'au': 'AU', 'aus': 'AU', 'new zealand': 'NZ', 'nz': 'NZ', 'nzl': 'NZ'}


def _is_nz_region(text):
    """A New Zealand region, by code ('AUK', the portal's 'AUCK') or name ('Auckland'). TAS is Tasmania: on its own it
    means Australia."""
    return _tidy(text).upper() in NZ_REGIONS - AU_STATES or nz_regions.is_region(text)


def _nz_code(state, country):
    """A New Zealand address's region as the courier portal's code ('Auckland', 'AUK' -> 'AUCK': nz_regions); any other
    state as it is."""
    return (nz_regions.code_for(state) or state) if country == 'NZ' and state else state


def _country(column_value, state):
    """Country column if given, else NZ for a New Zealand-only region (code or name), else AU."""
    named = COUNTRIES.get(_norm(column_value))
    if named:
        return named
    if _tidy(column_value):
        return _tidy(column_value).upper()
    return 'NZ' if _is_nz_region(state) else 'AU'


def pick_state(state, region, country=''):
    """The state from a State column and a Region column, which are one field under two names: a New Zealand address
    takes the Region, an Australian one the State, and either stands in for the other when only one is filled.
    An Australian list's Region is often Metro / Regional, so for Australia a Region is used only when it is a
    state ('VIC', 'Victoria'): otherwise the state stays blank (the official data and verified addresses can fill it)
    rather than wrong. The country is the Country column's, else NZ when a New Zealand region is given and the State
    isn't Australian, else AU. Returns the text as the file has it."""
    state, region = _tidy(state), _tidy(region)
    country = COUNTRIES.get(_norm(country)) or _tidy(country).upper()
    if not country:
        australian = _state_code(state) in AU_STATES
        country = 'NZ' if not australian and (_is_nz_region(region) or _is_nz_region(state)) else 'AU'
    if country == 'NZ':
        return region or state
    if country == 'AU':
        return state or (region if _state_code(region) in AU_STATES else '')
    return state or region
COMPANY_WORDS = {
    'sign', 'signs', 'signage', 'storage', 'pty', 'ltd', 'group', 'services', 'service', 'print', 'printing',
    'display', 'displays', 'install', 'installs', 'installations', 'solutions', 'co', 'company', 'graphics',
    'media', 'studio', 'industries', 'trading', 'enterprises', 'logistics', 'optical', 'eyewear', 'shop', 'store',
}
LINE_LIMIT = 30  # longer street text is split into Address Line 1 / Line 2 at its last separator

# Carton size, weight and item type come from the Packing Specs page (packing_specs.py)

CSV_HEADER = [
    'Dispatch Date', 'Reference', 'Receiver Name', 'Receiver Address Line 1', 'Receiver Address Line 2',
    'Receiver Suburb', 'Receiver State', 'Receiver Postcode', 'Receiver Country', 'Receiver Contact Name',
    'Receiver Phone', 'Receiver Email', 'Authority To Leave Flag', 'Special Instructions', 'Who Pays',
    'Charge Account (3rd Party)', 'Service Code', 'No Items', 'Total Weight', 'Total Cubic', 'Item Type',
    'Item Length', 'Item Width', 'Item Height', 'Item EDN', 'Commercial Value (0/1)', 'Export Desc',
    'Export Origin', 'Contents Desc', 'Contents Qty', 'Contents $AUD', 'Contents Weight', 'Tariff Code',
    'Sender Name', 'Sender Address 1', 'Sender Address 2', 'Sender Town', 'Sender State', 'Sender Postcode',
    'Sender Country', 'Sender Contact', 'Sender Phone', 'Sender Email', 'Reference',
]

DEFAULT_FIXED = {'who_pays': 'S', 'charge_account': '', 'service_code': ''}

# OpenFreight CSV, a delivery outside Australia: what the goods are for customs. Edited per job in the preview, with
# defaults saved in data/export_details.json; these are the built-in ones. The tariff code is HS 4911.10, "trade
# advertising material, commercial catalogues and the like" (printed posters, banners and display signs).
# Contents Weight is always the row's weight.
EXPORT_DEFAULTS = {
    'commercial_value': 1, 'export_desc': 'Signage, poster, banners', 'export_origin': 'AU',
    'contents_desc': 'Signage, poster, banners', 'contents_qty': 1, 'contents_aud': 5, 'tariff_code': '491110',
}
EXPORT_COLUMNS = {  # field -> OpenFreight column
    'commercial_value': 'Commercial Value (0/1)', 'export_desc': 'Export Desc', 'export_origin': 'Export Origin',
    'contents_desc': 'Contents Desc', 'contents_qty': 'Contents Qty', 'contents_aud': 'Contents $AUD',
    'tariff_code': 'Tariff Code',
}


def clean_export(values):
    """The export details as the CSV takes them: exactly what's in the fields (an emptied field stays empty, numbers as
    typed), only tidied: spaces trimmed, Export Origin in capitals, Commercial Value 1 or 0. A field that isn't given
    at all is the built-in default. Returns (values, problems); problems lists numbers that aren't numbers."""
    values, out, problems = values or {}, {}, []
    given = lambda key: str(values[key]).strip() if key in values and values[key] is not None else None
    cv = given('commercial_value')
    out['commercial_value'] = EXPORT_DEFAULTS['commercial_value'] if cv is None else (1 if cv.lower() in ('1', 'yes', 'true') else 0)
    for key in ('export_desc', 'contents_desc', 'tariff_code'):
        v = given(key)
        out[key] = EXPORT_DEFAULTS[key] if v is None else " ".join(v.split())[:120]
    v = given('export_origin')
    out['export_origin'] = EXPORT_DEFAULTS['export_origin'] if v is None else v.upper()[:3]
    for key, kind in (('contents_qty', int), ('contents_aud', float)):
        v = given(key)
        if v is None:
            out[key] = EXPORT_DEFAULTS[key]
        elif v == '':
            out[key] = ''
        else:
            try:
                n = kind(float(v)) if kind is int else float(v)
                out[key] = int(n) if float(n).is_integer() else round(n, 2)
            except ValueError:
                out[key] = v  # written as typed
                problems.append(key)
    return out, problems


def load_export_defaults(path):
    """The saved export defaults (data/export_details.json), else the built-in ones."""
    try:
        with open(path, encoding='utf-8') as f:
            return clean_export({**EXPORT_DEFAULTS, **json.load(f)})[0]
    except (OSError, ValueError, AttributeError, TypeError):
        return dict(EXPORT_DEFAULTS)


def save_export_defaults(path, values):
    """Keeps these export details as the defaults for future jobs. Returns (saved values, problems)."""
    clean, problems = clean_export(values)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = f"{path}.tmp"
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(clean, f, indent=2)
    os.replace(tmp, path)
    return clean, problems

# Courier service codes offered in the preview: kept in data/courier_services.json (engine.courier.courier_services),
# where they can be added, edited, grouped and given a logo from the Address Book page.

def load_service_usage(path, codes=None):
    """{code: times used}; codes (the service list's) leaves out services that aren't in the list any more."""
    try:
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
        return {k: int(v) for k, v in data.items() if codes is None or k in codes}
    except (OSError, ValueError, AttributeError):
        return {}


def service_options(usage, services):
    """Service codes for the dropdowns, most used first; unused ones keep the list's order.
    services: [{'code', 'name', 'group_name'}] from ServiceStore.services()."""
    order = {s['code']: i for i, s in enumerate(services)}
    ranked = sorted(services, key=lambda s: (-usage.get(s['code'], 0), order[s['code']]))
    return [{'code': s['code'], 'description': s['name'], 'group': s.get('group_name', ''), 'used': usage.get(s['code'], 0)}
            for s in ranked]


def record_service_usage(path, consignments, codes):
    """After a Generate: count each consignment's service code, so the most used rise to the top."""
    usage = load_service_usage(path, codes)
    for c in consignments:
        code = c['service_code_used']
        if code in codes:
            usage[code] = usage.get(code, 0) + 1
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(usage, f, indent=2)


# ---------- address parsing ----------

def _tidy(text):
    return re.sub(r'\s+', ' ', str(text or '')).strip(' ,;.-')


def _is_company(name):
    words = re.findall(r"[a-z&]+", name.lower())
    return len(words) > 3 or any(w in COMPANY_WORDS or w == '&' for w in words) or bool(re.search(r'\d', name))


STATE_NAMES = {
    'new south wales': 'NSW', 'victoria': 'VIC', 'queensland': 'QLD', 'south australia': 'SA',
    'western australia': 'WA', 'tasmania': 'TAS', 'northern territory': 'NT', 'australian capital territory': 'ACT',
}
# Words that end a street name ('27 Sirius Road | Lane Cove'), full and short forms
STREET_WORDS = set(STREET_TYPES) | set(STREET_TYPES.values()) | {
    'way', 'close', 'cl', 'circuit', 'cct', 'grove', 'gr', 'square', 'sq', 'walk', 'esplanade', 'esp', 'rise', 'row',
    'track', 'trail', 'av', 'bvd', 'cr', 'crt', 'parkway', 'pkwy', 'loop', 'link', 'gardens', 'gdns', 'mews',
}
# Words that make a part of the cell an address rather than a name ('Westfield Knox', 'Shop 12', 'PO Box 9')
ADDRESS_WORDS = {
    'shop', 'shops', 'unit', 'level', 'lvl', 'suite', 'lot', 'tenancy', 'po', 'gpo', 'locked', 'box', 'building', 'bldg',
    'westfield', 'centre', 'center', 'plaza', 'mall', 'arcade', 'shopping', 'warehouse', 'floor', 'cnr', 'corner',
    'kiosk', 'dfo', 'outlet', 'outlets', 'marketplace', 'complex', 'precinct', 'factory', 'dock',
}
_PHONE = re.compile(r'(?<![\d/])(?:\+?61\s?|\+?64\s?|0)[2-9](?:[\s-]?\d){7,8}(?![\d/])')
_ATTN = re.compile(r'^\(?\s*(?:attn|atnn|attention|att)\b[:.]?\s*(.*?)\s*\)?$', re.I)


def _split_name_address(raw):
    """'Steven Priestley - Wilson Storage, 68 Ricketts Rd, Mount Waverley, Vic, 3149 - Attn Ben ATL'
    -> ('Steven Priestley', 'Wilson Storage, 68 Ricketts Rd, Mount Waverley, Vic, 3149', 'Ben', True)
    Line breaks are kept: they separate parts of the address like commas do."""
    text = re.sub(r'[^\S\n]+', ' ', str(raw or '')).strip()
    atl = bool(re.search(r'\bATL\b', text, re.I))
    text = re.sub(r'\bATL\b', '', text, flags=re.I)
    attn = ''
    m = re.search(r'\(?\b(?:attn|atnn|attention|att)\b[:.]?\s*([^()\n,;|]*?)\s*\)?\s*$', text, re.I)
    if m:
        attn = _tidy(m.group(1))
        text = text[:m.start()]
    text = re.sub(r'[\s\-–,()|;/]+$', '', text)
    head = ''
    m = re.match(r'^([^\d\n,;|]+?)\s+[-–]\s+(.*)$', text, re.S)
    if m:
        head, text = _tidy(m.group(1)), m.group(2)
    return head, text, attn, atl


def _split_lines(street):
    street = _tidy(street)
    if len(street) <= LINE_LIMIT:
        return street, ''
    cuts = [m.end() for m in re.finditer(r'[,;]\s|\.\s', street)]
    if not cuts:
        return street, ''
    cut = cuts[-1]
    return _tidy(street[:cut]), _tidy(street[cut:])


def _segments(text):
    """Splits a whole address in one cell into its parts. Commas, semicolons, |, line breaks, tabs, ' - ' and
    ' / ' all separate; '4-10', 'Shop 1 - 3' and '3/27' stay whole."""
    text = re.sub(r'(\d)\s+[-–—]\s+(\d)', r'\1-\2', text)
    parts = re.split(r'\s*(?:[,;|\n\r\t]+|\s[-–—]\s|\s/\s)\s*', text)
    return [_tidy(p) for p in parts if _tidy(p)]


def _state_code(text):
    t = _norm(text)
    if t.upper() in STATES:
        return t.upper()
    return STATE_NAMES.get(t, '')


def _ends_with_state(text):
    """('Lane Cove', 'NSW') for 'Lane Cove NSW' / 'Lane Cove New South Wales', else (text, '')."""
    words = text.split()
    for size in (3, 2, 1):
        if len(words) >= size:
            code = _state_code(" ".join(words[-size:]))
            if code:
                return " ".join(words[:-size]), code
    return text, ''


def _ends_with_country(text):
    """('Albany', 'NZ') for 'Albany NZ' / 'Lower Hutt New Zealand', else (text, ''): a country written after the
    suburb in the same part of the cell, not as a part of its own."""
    words = text.split()
    for size in (2, 1):
        if len(words) > size and _norm(" ".join(words[-size:])) in COUNTRIES:
            return " ".join(words[:-size]), " ".join(words[-size:])
    return text, ''


def _split_street_suburb(text):
    """'27 Sirius Road Lane Cove' -> ('27 Sirius Road', 'Lane Cove'): the suburb starts after the last street
    word that follows a name word (so 'Lane Cove' and 'St Kilda' stay suburbs). ('', '') if there's no street."""
    words = text.split()
    cut = None
    for i, w in enumerate(words[:-1]):
        prev = words[i - 1].lower() if i else ''
        if w.lower().strip('.') in STREET_WORDS and i and prev.isalpha() and prev not in STREET_WORDS:
            cut = i
    if cut is None:
        return '', ''
    return " ".join(words[:cut + 1]), " ".join(words[cut + 1:])


def _is_name(part):
    """A part of an address cell that names someone ('Andrew', 'Acme Signs Pty Ltd'), not a place."""
    words = [w.lower().strip('.') for w in part.split()]
    return (bool(words) and not re.search(r'\d', part) and not any(w in ADDRESS_WORDS for w in words)
            and words[-1] not in STREET_WORDS and not _state_code(part) and _norm(part) not in COUNTRIES)


def parse_address_text(raw, names=True):
    """A whole address in one cell -> its parts:
    'Andrew, 27 sirius road, lan cove NSW, 2067' / 'Andrew | 27 Sirius Rd | Lane Cove NSW 2067' /
    'Andrew 27 Sirius Road Lane Cove New South Wales 2067' -> person Andrew, line 27 Sirius Road, suburb Lane Cove,
    state NSW, postcode 2067.

    Read from the end: [country], postcode, state (code or full name), suburb. Then from the front: the parts
    naming someone (only when names=True, i.e. the file has no store/receiver column; a 'Name - address' head is
    always read). Phone numbers are dropped. Returns {head, names, attn, atl, street, suburb, state, postcode, country}."""
    head, text, attn, atl = _split_name_address(raw)
    text = _PHONE.sub(' ', text)
    parts = []
    for part in _segments(text):
        m = _ATTN.match(part)
        if m:
            attn = ", ".join(x for x in (attn, _tidy(m.group(1))) if x)
        else:
            parts.append(part)

    country = postcode = state = suburb = ''
    if len(parts) > 1 and _norm(parts[-1]) in COUNTRIES:
        country = parts.pop()
    # A country written at the end of the last part, before or after its postcode ('Albany NZ', 'Lower Hutt NZ 5010',
    # 'Lower Hutt 5010 NZ'): taken off, so the suburb before it is read and the address is checked in that country
    if parts and not country:
        parts[-1], country = _ends_with_country(parts[-1])
    # Postcode: a part of its own, or the end of the last part ('Lane Cove NSW 2067')
    if parts:
        m = re.fullmatch(r'(.*?)[\s,]*\b(\d{4})', parts[-1])
        if m:
            postcode = m.group(2)
            parts[-1] = _tidy(m.group(1))
            if not parts[-1]:
                parts.pop()
    if parts and not country:
        parts[-1], country = _ends_with_country(parts[-1])
    # State: a part of its own, or the end of the last part
    if parts and (postcode or len(parts) > 1):
        rest, code = _ends_with_state(parts[-1])
        if code:
            state = code
            parts[-1] = _tidy(rest)
            if not parts[-1]:
                parts.pop()
    # The postcode before the state ('Wiley Park, 2195, NSW, Australia', as some portals export it): a part of its
    # own, or after a suburb with no number in it, so a 'PO Box 1234' or a street number isn't taken for one
    if parts and state and not postcode:
        m = re.fullmatch(r'([^\d]*?)[\s,]*\b(\d{4})', parts[-1])
        if m and 'box' not in m.group(1).lower().split():
            postcode = m.group(2)
            parts[-1] = _tidy(m.group(1))
            if not parts[-1]:
                parts.pop()
    # Suburb: what's left of the last part, unless it's the street itself (a country written after it counts too:
    # 'Billboard Solutions, 3F Miro Place, Albany NZ' has Albany as its suburb)
    if parts and (postcode or state or country):
        last = parts[-1]
        street, after = _split_street_suburb(last)
        if after:
            parts[-1], suburb = street, after          # '27 Sirius Road Lane Cove'
        elif len(parts) > 1 and not re.match(r'^\d', last) and not street:
            suburb = parts.pop()                       # 'Lane Cove' on its own
        elif len(parts) > 1 and not re.search(r'\d', last):
            suburb = parts.pop()

    # Names at the front
    found = []
    if names:
        while len(parts) > 1 and _is_name(parts[0]):
            found.append(parts.pop(0))
        if not found and parts:
            # 'Andrew 27 Sirius Road': the words before the street number
            m = re.match(r'^([^\d]+?)\s+(\d.*)$', parts[0])
            if m and _is_name(m.group(1)):
                found.append(_tidy(m.group(1)))
                parts[0] = m.group(2)
    elif head and len(parts) > 1 and not re.search(r'\d', parts[0]):
        found.append(parts.pop(0))  # 'Steven Priestley - Wilson Storage, 68 Ricketts Road'
    return {'head': head, 'names': found, 'attn': attn, 'atl': atl, 'street': ", ".join(parts),
            'suburb': suburb, 'state': state, 'postcode': postcode, 'country': country}


_COLLECT = re.compile(r'\b(?:collect(?:s|ed|ing|ion)?|pick\s*-?\s*ups?|picks\s+up|picking\s+up)\b', re.I)
# Words before 'collect' that aren't who collects ('to be collected', 'please collect from warehouse')
_NOT_A_COLLECTOR = {'to', 'will', 'be', 'from', 'please', 'for', 'the', 'at', 'warehouse', 'client', 'customer', 'store',
                    'by', 'pick', 'up', 'and', 'or', 'is', 'are', 'can', 'attn', 'note', 'notes', 'via', 'our', 'we'}


def collect_note(text):
    """'KYLE TO COLLECT' for a store whose packs are collected rather than sent: an address cell that says so
    ('Kyle collect from warehouse', 'Kyle to collect', 'pick up from warehouse' -> 'TO BE COLLECTED') and has no
    street number or postcode, so a real address naming a 'Collection' centre isn't one. '' for any other."""
    t = " ".join(str(text or '').split())
    # 'Click & Collect desk' names a store counter, not packs collected from the warehouse
    t = re.sub(r'\bclick\s*(?:&|and|n|\'n\')\s*collect\b', ' ', t, flags=re.I)
    m = _COLLECT.search(t)
    if not m or re.search(r'\d', t):
        return ''
    words = [w.strip('.,:;-()') for w in t[:m.start()].split()]
    names = [w for w in words if w and w.lower() not in _NOT_A_COLLECTOR]
    who = " ".join(names[-2:]).upper()
    return f"{who} TO COLLECT" if who else "TO BE COLLECTED"


def collect_receiver(text):
    """collect_note() as a receiver name: 'Kyle to collect', 'John Smith to collect', 'To be collected'."""
    return _note_as_name(collect_note(text))


def _note_as_name(note):
    """'KYLE TO COLLECT' -> 'Kyle to collect', 'TO BE COLLECTED' -> 'To be collected'."""
    if note.endswith(" TO COLLECT"):
        return note[:-len(" TO COLLECT")].title() + " to collect"
    return note.capitalize()


def collection(dest, edit=None):
    """Whether a consignment's packs are collected from the warehouse, and by whom: {'on', 'name', 'auto', 'suggested'}.
    Every consignment has the preview's "Collect from warehouse" box. It ticks itself (auto) only when the address
    says Kyle collects and has no postcode ('Kyle collect from warehouse'); everyone else is ticked by hand. Another
    name the file gives ('John Smith will collect') is 'suggested': filled in for the user if they tick the box.
    The box ticked or unticked by hand (edit 'collect': True / False, 'collect_by': name) wins."""
    from engine.addresses.collectors import KYLE, clean_name, name_key
    edit, dest = edit or {}, dest or {}
    note = '' if dest.get('postcode') else collect_note(dest.get('raw') or one_line(dest))
    named = clean_name(note[:-len(" TO COLLECT")]) if note.endswith(" TO COLLECT") else ''
    if 'collect' in edit:
        on = bool(edit['collect'])
        name = clean_name(edit['collect_by'] if 'collect_by' in edit else named) if on else ''
        return {'on': on, 'name': name, 'auto': False, 'suggested': named}
    auto_on = name_key(named) == KYLE
    return {'on': auto_on, 'name': named if auto_on else '', 'auto': auto_on, 'suggested': named}
def _who_key(x):
    """A pack's receiver and Attn as one comparison key: 'King Living Bondi' + 'John' is someone else than + 'Amy'."""
    return (_norm(x.get('receiver')), _norm(x.get('contact')))


def pallet_token(c, edit):
    """Which pallet a consignment is on, or None. Any rows can share a pallet: each names it by a token. Its edit's
    'pallet' decides when it has one (the preview's pallet switch and picker, script.js section 32: the id of the row
    that started the pallet; False: taken off; True, from before tokens: its address's pallet). With none, the Bulk
    packs cell of its packs in the distribution file decides ('file:Running Zones!P7', c['file_pallet'])."""
    edit = edit or {}
    if 'pallet' not in edit:
        return (c.get('file_pallet') or {}).get('token')
    value = edit['pallet']
    if not value:
        return None
    if value is True:
        return f"set:{c['pallet_set']['id']}" if c.get('pallet_set') else str(c['id'])
    return str(value)


# What a carton's 'pallet' carries of its pallet (mark_pallets), with its own place on it
PALLET_KEYS = ('no', 'name', 'colour', 'token', 'where', 'mixed', 'addresses', 'spec', 'cells')


def mark_pallets(consignments, cartons, edits, resolve_spec=None, weights=None, specs=None, pallet_edits=None):
    """Pallets (bulk packs): packs put together on one pallet, which goes in the courier CSV as one entry of its own
    (bulk_entries). The packs on it have no CSV row and no courier label of their own: the bulk pack's courier label
    goes on the pallet, so Stitch Labels doesn't stitch it.

    Suggested: consignments at one address for 2 or more people (receivers or Attn names; the address written alike,
    merged across rows, or a typo apart: similar_addresses; one with no postcode yet counts when it has a street) are a
    pallet set, shown together in the preview under a banner. c['pallet_set'] = {'id', 'where', 'members': [{'number',
    'id', 'receiver'}], 'people': [{'receiver', 'contact', 'packs'}], 'packs'} on each member (the same dict), else None.

    From the file: the Bulk packs column (c['file_pallet'], a merged cell over the stores that go together) puts a
    consignment on that cell's pallet. Chosen: any consignment can go on a pallet, alone or with any others, at any
    address, or come off one (edit 'pallet': its pallet's token or False, pallet_token): the preview wins over the
    file. The ones with the same token are one pallet: c['pallet'] = {'no', 'name': 'BULK PACK 1', 'colour', 'where',
    'token', 'mixed', 'addresses', 'cells'}, numbered by their lowest consignment number, each with a colour of its own
    (collectors.pallet_colour). 'mixed': its consignments aren't all at one address (similar_addresses): the preview and
    the job report say so. Collect from warehouse wins: a collected consignment is never on a pallet.

    Each pallet's courier CSV entry, on c['pallet'] too: 'spec' (typed in the preview: specs {token: spec}; else the
    file's Bulk packs cell; else none, a pallet of the Packing Specs page's weight and item type with no size), 'size_cm',
    'weight_kg' (weights {'pallet:<token>': kg} typed in the preview), 'weight_default', 'item_type', 'spec_kind',
    'goes_to' (the consignment whose number, address and service it takes: the lowest-numbered with a complete address),
    'destination' (that address with the bulk pack's own edits on top: pallet_edits {token: {receiver, contact, line1 …,
    authority_to_leave}}, typed in its card; None while it has no postcode, and then 'goes_to' is None),
    'service_code_used', 'suggested' (consignments at its address left out of it: [{'number', 'id', 'receiver',
    'address', 'packs'}], shown in its card to Add or Keep separate). A consignment kept separate (its edit's
    'bulk_separate', the card's Keep separate) is never suggested again: it's sent on its own, every pack its own row.
    Each carton on one gets x['pallet'] = {..., 'x', 'n', 'receiver', 'contact'}: 'PACK 3 OF 5', its packs counted in
    label order (a '2 x' pack is one pack: one label, no BOX watermark). Returns the warnings: rows at a pallet's address
    left off it, people at one address on no pallet, pallets with no address, no size or several addresses."""
    from engine.addresses.collectors import pallet_colour
    from engine.packing_labels.packing_label_generator import similar_addresses
    from engine.courier.packing_specs import DEFAULT_FORMULA
    resolve_spec = resolve_spec or SpecStore(None).resolver()
    weights, specs, pallet_edits, warnings = weights or {}, specs or {}, pallet_edits or {}, []
    for c in consignments:
        c['pallet_set'], c['pallet'] = None, None
    sets = []
    for c in consignments:
        d = c['destination']
        if (edits.get(c['id']) or {}).get('bulk_separate') and not pallet_token(c, edits.get(c['id'])):
            continue  # kept separate in a bulk pack's card: never suggested again
        # An address with no postcode yet is still a place when it has a street: its neighbours are suggested too
        if c.get('no_address') and not (d.get('line1') or d.get('line2')):
            continue
        text = one_line(d)
        home = next((s for s in sets if any(similar_addresses(text, one_line(o['destination'])) for o in s)), None)
        if home is None:
            sets.append([c])
        else:
            home.append(c)
    for n, members in enumerate(sets, 1):
        packs = [x for c in members for x in c['cartons']]
        people = {}
        for x in packs:
            person = people.setdefault(_who_key(x), {'receiver': x['receiver'], 'contact': x['contact'], 'packs': 0})
            person['packs'] += 1
        if len(people) < 2:
            continue  # one person: an ordinary consignment (or a same-name merge, _receiver_groups)
        found = {'id': f"pallet-set-{n}", 'packs': len(packs), 'people': list(people.values()),
                 'where': one_line(members[0]['destination']),
                 'members': [{'number': c['number'], 'id': c['id'], 'receiver': c['destination']['receiver']} for c in members]}
        for c in members:
            c['pallet_set'] = found

    pallets = {}
    for c in sorted(consignments, key=lambda c: c['number']):
        token = pallet_token(c, edits.get(c['id']))
        if not token or (c.get('collection') or {}).get('on'):
            continue
        if token not in pallets:
            no = len(pallets) + 1
            d = c['destination']
            pallets[token] = {'no': no, 'name': f"BULK PACK {no}", 'colour': pallet_colour(no), 'token': token,
                              'where': ", ".join(p for p in (d['line1'] or d['line2'], d['suburb']) if p),
                              'mixed': False, 'addresses': [], 'members': []}
        p = pallets[token]
        here = one_line(c['destination']) or 'no address'
        if not any(here == a or similar_addresses(here, a) for a in p['addresses']):
            p['addresses'].append(here)
        p['mixed'] = len(p['addresses']) > 1
        p['members'].append(c)
        c['pallet'] = p
    for p in pallets.values():
        members = p.pop('members')  # in number order
        from_file = next((c['file_pallet'] for c in members if (c.get('file_pallet') or {}).get('token') == p['token']), None)
        typed = _tidy(specs.get(p['token']))
        spec = typed or (from_file or {}).get('spec', '')
        if spec:
            r = resolve_spec(spec)
        else:  # a pallet made in the preview with no spec typed yet: the Packing Specs page's pallet, size unknown
            f = (getattr(resolve_spec, 'formula', None) or DEFAULT_FORMULA)['PALLET']
            r = {'size_cm': None, 'weight_kg': f['weight'], 'item_type': f['item_type'], 'kind': 'PALLET'}
        # The bulk pack's courier CSV entry goes to its first consignment with a complete address (else its first), with
        # what was typed in its card on top (another receiver, Attn, address, ATL)
        home = next((c for c in members if not c.get('no_address')), members[0])
        own = pallet_edits.get(p['token']) or {}
        dest = _apply_edit(home['destination'], own) if own else home['destination']
        if not dest.get('postcode'):
            home = None
        p.update({'spec': spec, 'spec_from': 'preview' if typed else 'file' if from_file and spec else '',
                  'cells': (from_file or {}).get('cells', ''), 'size_cm': r['size_cm'],
                  'weight_kg': carton_weight(weights.get(f"pallet:{p['token']}"), r['weight_kg']),
                  'weight_default': r['weight_kg'], 'item_type': r['item_type'], 'spec_kind': r['kind'],
                  'goes_to': home['number'] if home else None, 'destination': dest if home else None,
                  'first_destination': dest,  # as far as it goes, for the labels while it isn't complete
                  'edited': bool(own), 'suggested': [],
                  'service_code_used': home.get('service_code_used', '') if home else '',
                  'numbers': [c['number'] for c in members]})
    pallet_of = {c['number']: c['pallet'] for c in consignments if c['pallet']}
    on = {}
    for x in cartons:  # label order
        x['pallet'] = None
        if x['consignment'] in pallet_of:
            on.setdefault(pallet_of[x['consignment']]['no'], []).append(x)
    for packs in on.values():
        for i, x in enumerate(packs, 1):
            p = pallet_of[x['consignment']]
            # 'to': who and where the bulk pack goes, as its courier CSV entry has it: its labels' courier box says so
            # (every pack in it goes there). 'receiver' / 'contact': who this pack itself is for (the label's Deliver
            # to line). Packs are counted, not boxes ('2 x' is one)
            d = p['destination'] or p['first_destination']
            x['pallet'] = {**{k: p[k] for k in PALLET_KEYS}, 'x': i, 'boxes': 1, 'n': len(packs),
                           'receiver': x['receiver'], 'contact': x['contact'],
                           'to': {'receiver': d.get('receiver', ''), 'contact': d.get('contact', ''),
                                  'address': one_line(d) + ('' if (d.get('country') or 'AU').upper() == 'AU'
                                                            else f", {d['country']}"),
                                  'complete': bool(p['destination'])}}

    # Suggestions: people at a pallet's address left off it, and people at one address on no pallet at all
    seen = set()
    for c in consignments:
        s = c['pallet_set']
        if not s or s['id'] in seen:
            continue
        seen.add(s['id'])
        members = [m for m in consignments if m['pallet_set'] is s]
        loose = [m for m in members if not m['pallet'] and not (m.get('collection') or {}).get('on')]
        on_one = sorted({m['pallet']['no']: m['pallet']['name'] for m in members if m['pallet']}.items())
        names = " / ".join(name for _, name in on_one)
        who = ", ".join(f"#{m['number']} {m['destination']['receiver']}" for m in loose)
        if on_one and loose:
            for m in loose:  # shown in the bulk pack's card, to Add or Keep separate
                for c2 in members:
                    p = c2['pallet']
                    if p and not any(s['id'] == m['id'] for s in p['suggested']):
                        p['suggested'].append({'number': m['number'], 'id': m['id'], 'receiver': m['destination']['receiver'],
                                               'address': one_line(m['destination']), 'packs': len(m['cartons'])})
            one = len(loose) == 1
            warnings.append(f"Same address as {names}, not in it: {who} ({s['where']}). Add {'it' if one else 'them'} in "
                            f"{names}'s card, or Keep separate to send {'it' if one else 'them'} on {'its' if one else 'their'} "
                            f"own.")
        elif not on_one and len(loose) > 1:
            warnings.append(f"Same address, not in a bulk pack: {who} ({s['where']}). Combine into a bulk pack if they go "
                            f"together.")
    for p in sorted(pallets.values(), key=lambda p: p['no']):
        numbers = ", ".join(f"#{n}" for n in p['numbers'])
        if p['goes_to'] is None:
            warnings.append(f"{p['name']} has no complete address ({numbers}): type it with ✏️ in its card under Bulk packs. "
                            f"Until then it's left out of the courier CSV.")
        elif p['size_cm'] is None:
            warnings.append(f"No size for {p['name']} ({p['spec'] or 'no Packing Spec yet'}, {numbers}): type its Packing "
                            f"Spec in its card under Bulk packs (e.g. Pallet1200800500). Until then its dimensions are left "
                            f"blank in the courier CSV.")
        if p['mixed'] and p['goes_to'] is not None:
            warnings.append(f"Different addresses in {p['name']} ({numbers}): its courier CSV entry goes to "
                            f"#{p['goes_to']}'s, {one_line(p['destination'])}.")
    return warnings


def pallet_summary(consignments):
    """The pallets (bulk packs) of a job, in order: [{'no', 'name', 'colour', 'where', 'mixed', 'addresses', 'token',
    'cells', 'numbers' (consignments), 'packs', 'boxes', 'people': [{'receiver', 'contact', 'packs'}], 'rows',
    'members': [{'number', 'receiver', 'contact', 'packs': [{'label', 'spec'}]}], and the courier CSV entry: 'spec',
    'spec_from', 'size_cm', 'cubic', 'weight_kg', 'weight_default', 'item_type', 'spec_kind', 'goes_to', 'destination',
    'service_code_used'}] for the preview and the job report. Packs, not boxes: a '2 x' pack is one ('boxes' counts
    them all)."""
    out = {}
    for c in sorted(consignments, key=lambda c: c['number']):
        p = c.get('pallet')
        if not p:
            continue
        row = out.setdefault(p['no'], {**p, 'numbers': [], 'packs': 0, 'boxes': 0, 'people': {}, 'rows': [], 'members': []})
        row['numbers'].append(c['number'])
        d = c['destination']
        member = {'number': c['number'], 'receiver': d['receiver'], 'contact': d.get('contact', ''), 'packs': []}
        for x in c['cartons']:
            row['packs'] += 1
            row['boxes'] += split_count(x['packing_spec'])[0]
            person = row['people'].setdefault(_who_key(x), {'receiver': x['receiver'], 'contact': x['contact'], 'packs': 0})
            person['packs'] += 1
            row['rows'] += x.get('excel_rows') or []
            member['packs'].append({'label': x.get('label_name') or x['item_reference'], 'spec': x['packing_spec']})
        row['members'].append(member)
    for r in out.values():
        size, count = r.get('size_cm'), split_count(r.get('spec') or '')[0]
        r['cubic'] = round(count * size[0] * size[1] * size[2] / 1_000_000, 3) if size else None
    return [{**r, 'people': list(r['people'].values()), 'rows': sorted(set(r['rows']))} for _, r in sorted(out.items())]


def bulk_entries(consignments):
    """The courier CSV's bulk-pack rows: one per pallet that has an address (mark_pallets' 'goes_to'), as (consignments,
    cartons) shaped like build_consignments', so the CSV writers, the recipe and the address book take them as they
    are. Each goes to its 'goes_to' consignment's address with its service, under that consignment's number (that
    consignment is in the bulk pack, so it has no rows of its own). Its Item Reference ('BULK PACK 1 - Rebel Miranda',
    Courier Import's) is replaced in the labels' CSVs by the Generate's own ('BULKPACK1QWXK Rebel Miranda',
    bulk_item_references), which Stitch Labels knows as a bulk pack's: never stitched onto a packing label."""
    by_number = {c['number']: c for c in consignments}
    out_c, out_x = [], []
    for p in pallet_summary(consignments):
        if p['goes_to'] is None:
            continue
        home = by_number[p['goes_to']]
        d = p['destination']  # its first addressed consignment's, with the card's own edits on top
        carton = {
            'pack_key': f"pallet:{p['token']}", 'source_id': home['cartons'][0]['source_id'] if home['cartons'] else home['id'],
            'store': d['receiver'], 'packing_spec': p['spec'] or 'Bulk pack', 'label_no': None, 'label_total': None,
            'item_reference': f"{p['name']} - {d['receiver']}", 'install': False, 'excel_rows': p['rows'],
            'job_numbers': [], 'barcodes': [], 'size_cm': p['size_cm'], 'weight_kg': p['weight_kg'],
            'weight_default': p['weight_default'], 'item_type': p['item_type'], 'spec_kind': p['spec_kind'],
            'consignment': p['goes_to'], 'first_in_consignment': True, 'receiver': d['receiver'],
            'contact': d.get('contact', ''), 'bulk': p['name'], 'pallet': None, 'collect': '',
        }
        out_x.append(carton)
        out_c.append({'number': p['goes_to'], 'id': f"pallet:{p['token']}", 'destination': d, 'original': home['original'],
                      'edited': home['edited'] or p.get('edited', False), 'service_code_used': p['service_code_used'],
                      'cartons': [carton],
                      'no_address': False, 'collection': {'on': False}, 'collect': '', 'pallet': None, 'bulk': p['name'],
                      'packages': split_count(carton['packing_spec'])[0], 'sno': home.get('sno', '')})
    return out_c, out_x


def bulk_item_references(bulk_cartons, taken=()):
    """[(Item Reference, code)] of the bulk-pack rows: 'BULKPACK1QWXK Rebel Miranda', the bulk pack's name, a random code
    of this Generate (none of the packs' codes: taken) and the receiver. Stitch Labels finds 'BULKPACK1QWXK' on a
    courier label and sets it aside (label_stitcher.find_bulk_code): it goes on the bulk pack, not on a packing label."""
    # The letters of each code already used ('03T1P2QWXK' -> 'QWXK'), so a pallet never shares one with a pack
    taken = {m.group(0) for t in taken for m in [re.search(r'[A-Z]{4,}$', str(t).upper())] if m}
    codes = [c for c in unique_codes(len(bulk_cartons) + len(taken) + 8) if c not in taken][:len(bulk_cartons)]
    out = []
    for x, code in zip(bulk_cartons, codes):
        name = re.sub(r'\s+', '', x['bulk']).upper()
        out.append((f"{name}{code} {x['store']}", f"{name}{code}"))
    return out


def collect_summary(consignments, pack_groups):
    """The packs collected rather than sent, by who collects: [{'who': 'Kyle to collect', 'labels': 6,
    'packs': [('Pack 1', 2), ('Pack 2', 4)], 'numbers': [3, 7]}] (packs: horizontal files, 'Tab 2 Pack 1' when more
    than one tab). They have no courier label by design: counted here, never as consignments with no address."""
    tabs = {g.get('tab_no', 1) for g in pack_groups.values()}
    out = {}
    for c in consignments:
        if not c.get('collect'):
            continue
        row = out.setdefault(c['collect'], {'who': _note_as_name(c['collect']), 'labels': 0, 'packs': Counter(), 'numbers': []})
        row['numbers'].append(c['number'])
        for x in c['cartons']:
            row['labels'] += 1
            g = pack_groups.get(x['pack_key']) or {}
            if g.get('pack_no') is not None:
                row['packs'][(g.get('tab_no', 1), g['pack_no'])] += 1
    for row in out.values():
        row['packs'] = [((f"Tab {t} " if len(tabs) > 1 else '') + f"Pack {p}", n) for (t, p), n in sorted(row['packs'].items())]
    return list(out.values())


def _looks_like_address(text):
    """A whole address ('Andrew, 27 Sirius Rd, Lane Cove NSW 2067') rather than a store name."""
    p = parse_address_text(text)
    return bool(p['postcode'] and (p['state'] or p['street']))


def fill_store_names(pack_groups):
    """For files whose only address information is one combined cell. Run right after reading the file.

    - A store / receiver column that holds whole addresses ('Ship To') with no address column is read as the address.
    - A pack with no store name takes the receiver named in its address cell ('Andrew, 27 Sirius Rd…' -> Andrew),
      or failing that its street, so labels are numbered per receiver and headed with a name."""
    for g in pack_groups.values():
        has_address = any(_tidy(g.get(k)) for k in ('address_1', 'address_2', 'suburb', 'postcode'))
        if not has_address and _looks_like_address(g.get('store_name')):
            g['address_1'], g['store_name'] = g['store_name'], ''
        if _tidy(g.get('store_name')) or not has_address and not _tidy(g.get('address_1')):
            continue
        g['store_from_address'] = True
        dest = resolve_destination(g)
        if dest:
            g['store_name'] = dest['receiver'] or dest['line1'] or dest['suburb']
            g['receiver_unknown'] = not dest['receiver']
    return pack_groups


def resolve_destination(group):
    """Delivery address for a pack group, or None when it has no address at all. The address can be in
    separate columns, all in one cell ('Andrew, 27 Sirius Rd, Lane Cove NSW 2067'), or a mix; columns win."""
    texts = [str(group.get(k) or '').strip() for k in ('address_1', 'address_2')]
    raw = " ".join(_tidy(t) for t in texts if _tidy(t))
    col_suburb, col_state, col_postcode = (_tidy(group.get(k)) for k in ('suburb', 'state', 'postcode'))
    if not raw and not (col_suburb or col_postcode):
        return None
    from_address = group.get('store_from_address')  # the store name was itself taken from this address
    store = '' if from_address else _tidy(group.get('store_name'))
    given = _tidy(group.get('receiver_name'))  # a Receiver Name column
    # An installer pack (Install = Y) with no Receiver Name goes to whoever its address cell names first
    # ('M. Hazelton, 34 Robinson St North…', 'Aurora Signs, 1/39 Grimwade St…'), else its Attn person, never the
    # store: one installer takes several stores' packs, and they're one consignment only under one receiver. Install
    # N or blank: the store, as always
    installer = bool(group.get('install')) and not given
    p = parse_address_text("\n".join(t for t in texts if t), names=not (store or given) or installer)

    people = [n for n in ([p['head']] if p['head'] else []) + p['names']]
    company = next((n for n in people if _is_company(n)), '')
    person = next((n for n in people if n != company), '')
    if p['head'] and not company and len(people) > 1:
        company = people[1]
    attn = attn_text(group.get('contact')) or p['attn']
    # Who the courier delivers to: the Receiver Name column, else a name in the address cell, else the store
    receiver = given or company or person
    if installer and not receiver:
        # 'Kyle collect from warehouse': the installer is Kyle, collecting ('Installer: Kyle to collect'). With no
        # name or Attn at all it stays blank, for the preview to ask for (the courier needs one)
        receiver = collect_receiver(raw) if collect_note(raw) else attn
    receiver = receiver or ('' if installer else store)
    others = [n for n in (company, person) if n and _norm(n) != _norm(receiver)]
    contact = ", ".join(x for x in ((others[-1] if others and (company or given) else ''),
                                    attn if _norm(attn) != _norm(receiver) else '') if x)

    line1, line2 = _split_lines(p['street'])
    # As always: what the address cell spells out wins over the Suburb / State / Postcode columns. State and Region
    # columns are one field: Region for New Zealand, State for Australia (pick_state)
    country_given = _tidy(group.get('country')) or p['country']
    state = p['state'] or pick_state(col_state, group.get('region'), country_given)
    state = _state_code(state) or _tidy(state).upper()
    country = _country(country_given, state)
    state = _nz_code(state, country)
    postcode = normalize_postcode(p['postcode'] or col_postcode, country)  # 3149.0 / 803 from numeric cells -> 3149 / 0803
    return {
        'receiver': receiver, 'contact': contact,
        'line1': line1, 'line2': line2,
        'suburb': (_tidy(p['suburb']) or col_suburb).upper(), 'state': state, 'postcode': postcode, 'country': country,
        'authority_to_leave': p['atl'], 'raw': raw,
    }


def attn_text(value):
    """An Attn column's person: 'Attn: Manager on duty' -> 'Manager on duty'."""
    m = _ATTN.match(str(value or '').strip())
    return _tidy(m.group(1) if m else value)


def one_line(dest):
    return ", ".join(x for x in (dest['line1'], dest['line2'], dest['suburb'], dest['state'], dest['postcode']) if x)


# ---------- cartons ----------

def carton_weight(override, default):
    """A weight typed in the preview, if it's a usable number, else the spec's weight."""
    try:
        v = float(str(override).strip())
    except (TypeError, ValueError):
        return default
    return _round_to(v, 2) if 0 < v <= MAX_KG else default


def _num(v):
    return int(v) if float(v).is_integer() else round(v, 1)


# ---------- consignments ----------

def job_series(job_no):
    """The job a Job Number belongs to, used as the Consignment Reference: strictly J + 6 digits at the start
    ('J477161-17' -> 'J477161'). Anything else ('477161-17', 'J47716-1', 'J4771612') -> ''."""
    m = re.match(r'J\d{6}(?!\d)', str(job_no or '').strip(), re.I)
    return m.group(0).upper() if m else ''


def detect_series(pack_groups):
    """(the Consignment Reference: the job most Job Numbers in the distribution file belong to, every job seen)."""
    found = Counter()
    for g in pack_groups.values():
        for item in g['items']:
            job = job_series(item.get('job_no'))
            if job:
                found[job] += 1
    return found.most_common(1)[0][0] if found else '', sorted(found)


EDITABLE_FIELDS = ('receiver', 'contact', 'line1', 'line2', 'suburb', 'state', 'postcode', 'country')


def _apply_edit(dest, edit):
    """The user's corrections from the preview table, on top of what was read from Excel."""
    if not any(k in edit for k in EDITABLE_FIELDS + ('authority_to_leave',)):
        return dest
    dest = {**dest, **{k: _tidy(edit[k]) for k in EDITABLE_FIELDS if k in edit}}
    dest['state'], dest['suburb'] = dest['state'].upper(), dest['suburb'].upper()  # suburbs always in capitals
    if _tidy(edit.get('country')):
        # Typed in the form ('NZ', 'New Zealand'): it decides, e.g. an address overseas with no state
        dest['country'] = _country(edit['country'], dest['state'])
    elif 'state' in edit and dest['country'] in ('AU', 'NZ'):
        dest['country'] = _country('', dest['state'])
    dest['state'] = _nz_code(dest['state'], dest['country'])
    dest['postcode'] = normalize_postcode(dest['postcode'], dest['country'])
    if 'authority_to_leave' in edit:
        dest['authority_to_leave'] = bool(edit['authority_to_leave'])
    return dest


def pack_destination(group):
    """(consignment id, address as read from Excel) for a pack, or None when it has neither an address nor a
    store / receiver name. A pack with a name but no postcode (a file with only receiver names) still gets a
    consignment, so its address can be filled in from the address book or typed in the preview. The id is the
    Excel address and who it's for (receiver | Attn), or 'name:' + the receiver when there's no postcode, so it's
    the same on every refresh."""
    dest = resolve_destination(group)
    given, store = _tidy(group.get('receiver_name')), _tidy(group.get('store_name'))
    installer = bool(group.get('install')) and not given
    if dest is None:
        if not (given or store):
            return None
        receiver = '' if installer else given or store  # an installer is never the store (resolve_destination)
        dest = {'receiver': receiver, 'contact': attn_text(group.get('contact')), 'line1': '', 'line2': '', 'suburb': '', 'state': '', 'postcode': '',
                'country': 'AU', 'authority_to_leave': False, 'raw': ''}
    if dest['postcode']:
        # The address and who it's for: two people at one address are two consignments, each with its own edits
        # (build_consignments, mark_pallets); the same person's packs there share it
        person = f"{_norm(dest['receiver'] or store)}|{_norm(dest.get('contact'))}"
        return f"{_address_key(one_line(dest))}|{person}", dest
    if dest['receiver']:
        return f"name:{_norm(dest['receiver'])}|{_address_key(one_line(dest))}", dest
    if installer and store:
        # An installer with no name and no postcode yet: one consignment per store until they're filled in in the
        # preview (the same installer address typed in for each then makes them one)
        return f"installer:{_norm(store)}|{_address_key(one_line(dest))}", dest
    return None


def source_destinations(pack_groups):
    """{consignment id: address as read from Excel} for every pack that can be sent (for the address book)."""
    found = {}
    for g in pack_groups.values():
        source = pack_destination(g)
        if source:
            found.setdefault(*source)
    return found


def build_consignments(pack_groups, edits=None, default_service='', resolve_spec=None, weights=None, verified_place=None,
                       pallet_specs=None, pallet_edits=None):
    """Groups packs by delivery address and person (receiver and Attn): someone else at the same address is a
    consignment of their own. Returns (consignments, cartons, warnings).

    edits: {consignment id: {address fields..., 'service_code': ...}} from the preview table. The id is the
    address as read from Excel, so it stays the same however often the preview is refreshed. Edits apply before
    grouping, so changing an address to match another consignment's merges them, as the courier would.
    resolve_spec: Packing Spec text -> size/weight/item type (SpecStore.resolver(); built-in defaults if None).
    weights: {pack key: kg} typed in the preview's weight boxes ('pallet:<token>': a bulk pack's, mark_pallets).
    pallet_specs: {pallet token: Packing Spec} typed in the preview's Bulk packs boxes (mark_pallets).
    pallet_edits: {pallet token: {receiver, contact, line1 …, authority_to_leave}}: a bulk pack's courier CSV entry
    edited in its card (mark_pallets).
    verified_place: (suburb, state, country) -> {'postcode', 'state'} the courier-verified addresses settle for that
    suburb, or None (AddressBook.verified_place). Put in straight away, before grouping, over the file's postcode or
    none, and the state when there was none: verified addresses are the last word. Not over a postcode typed in ✏️,
    and not on an address with no street. The consignment keeps 'postcode_from' = (what the file said, the verified
    postcode) and 'state_from' (the state put in, or None) for the preview's tag.

    Each consignment gets 'collection' (collection(): collected from the warehouse, by whom) and 'packages', its
    boxes counted ('2 x OB…' is two), 'file_pallet' (the Bulk packs cell of its packs: {'token', 'spec', 'cells'}, or
    None) and 'pallet_set' / 'pallet' (mark_pallets: the bulk packs, from the file's Bulk packs column or made in the
    preview, each one courier CSV entry; and people at one address suggested for one)."""
    edits, weights = edits or {}, weights or {}
    resolve_spec = resolve_spec or SpecStore(None).resolver()
    # A pack named after its street (no name in its address cell) takes the receiver the address book or an
    # edit gave it, before labels are numbered, so its label and item reference carry that name
    for g in pack_groups.values():
        if g.get('receiver_unknown'):
            source = pack_destination(g)
            final = _apply_edit(source[1], edits.get(source[0], {})) if source else None
            if final and final['receiver']:
                g['store_name'], g['receiver_unknown'] = final['receiver'], False
    assign_label_numbers(pack_groups)
    assign_barcodes(pack_groups)
    consignments, cartons, warnings = {}, [], []
    skipped, unsized, unread = [], [], []

    # Where each consignment comes in the distribution file: its first pack's tab and the store's number there (S.No,
    # horizontal files' store_no), else the pack's place in the file (vertical files list packs in file order)
    in_file = {}
    for index, (key, g) in enumerate(pack_groups.items()):
        in_file[key] = (g.get('tab_no') or 1, g.get('store_no') or 0, index)

    for key, g in pack_groups.items():
        store = _tidy(g['store_name'])
        source = pack_destination(g)
        rows = g.get('excel_rows', [])
        if source is None:
            skipped.append(f"(no store) ({_tidy(g['pack_spec_name'])}, row {g.get('excel_rows', ['?'])[0]})")
            continue
        source_id, dest = source
        spec = resolve_spec(g['pack_spec_name'])
        size = spec['size_cm']
        if size is None:
            (unread if spec['kind'] in ('OB', 'CS', 'PALLET', 'FP') else unsized).append(_tidy(g['pack_spec_name']))
        weight = carton_weight(weights.get(key), spec['weight_kg'])
        edit = edits.get(source_id, {})
        final = _apply_edit(dest, edit)
        edited = final is not dest
        postcode_from = state_from = None
        # A postcode the official data filled in by itself (edit source 'official', app._postcode_fills) isn't the
        # user's: the verified addresses come first. One typed in ✏️ is.
        typed = 'postcode' in edit and edit.get('source') != 'official'
        if verified_place and not typed and final['suburb'] and (final['line1'] or final['line2']):
            place = verified_place(final['suburb'], final['state'], final['country']) or {}
            pc = normalize_postcode(place.get('postcode') or '', final['country'])
            if pc and pc != final['postcode']:
                postcode_from = (final['postcode'], pc)
                final = {**final, 'postcode': pc}
            if place.get('state') and not final['state'] and not ('state' in edit and edit.get('source') != 'official'):
                state_from = place['state']
                final = {**final, 'state': place['state']}
                postcode_from = postcode_from or (final['postcode'], final['postcode'])
        # Packs still without a postcode stay apart (one consignment per receiver) until an address is given
        # One consignment per address and person: packs for the same receiver and Attn at one address go together,
        # someone else's at that address are a consignment of their own (their own name on the courier label). They
        # can still go on one pallet together (mark_pallets).
        addr_key = (_address_key(one_line(final)), _norm(final['receiver'] or store), _norm(final.get('contact'))) \
            if final['postcode'] else source_id
        if addr_key not in consignments:
            consignments[addr_key] = {
                'number': len(consignments) + 1, 'id': source_id,
                'destination': final, 'original': dest, 'edited': edited,
                'edit_source': edit.get('source', '') if edited else '',
                'service_code': _tidy(edit.get('service_code')),
                'no_address': not final['postcode'],
                'postcode_from': postcode_from, 'state_from': state_from,
                'cartons': [],
            }
        con = consignments[addr_key]
        if in_file[key] < con.get('_place', in_file[key] + (1,)):
            con['_place'], con['_first'] = in_file[key], key
        carton = {
            'pack_key': key, 'source_id': source_id, 'store': store, 'packing_spec': _tidy(g['pack_spec_name']),
            'label_no': g['label_no'], 'label_total': g['label_total'],
            'item_reference': f"Label {g['label_no']} - {store}",
            'install': bool(g.get('install')), 'excel_rows': rows,
            'job_numbers': [i['job_no'] for i in g['items']],
            'barcodes': [i['barcode'] for i in g['items']],
            'size_cm': size, 'weight_kg': weight, 'weight_default': spec['weight_kg'],
            'item_type': spec['item_type'], 'spec_kind': spec['kind'],
            'consignment': con['number'], 'first_in_consignment': not con['cartons'],
            'bulk': g.get('bulk'),  # the file's Bulk packs cell for this pack ({'id', 'spec', 'cells'}), or None
            # Who this pack is for, its own (a consignment shows its first pack's): a pallet lists each of them
            'receiver': final['receiver'] or store, 'contact': final.get('contact', ''),
        }
        con['cartons'].append(carton)
        cartons.append(carton)

    # Numbered in the distribution file's order (tab, then S.No), not the packing sheet's: #1 is the first store in
    # the file, so the preview, the job report and the courier CSV follow the distro. Each keeps its 'sno' ('01T1', its
    # first store's serial without the pack) to show beside it
    cons = sorted(consignments.values(), key=lambda c: c['_place'])
    renumber = {c['number']: n for n, c in enumerate(cons, 1)}
    for c in cons:
        c['number'] = renumber[c['number']]
        c['sno'] = re.sub(r'P\d+$', '', str(pack_groups[c.pop('_first')].get('serial') or ''))
        del c['_place']
    for x in cartons:
        x['consignment'] = renumber[x['consignment']]
    for c in cons:
        c['service_code_used'] = c['service_code'] or _tidy(default_service)
        c['collection'] = collection(c['destination'], edits.get(c['id'], {}))
        c['packages'] = sum(split_count(x['packing_spec'])[0] for x in c['cartons'])
        # Collected rather than sent (the Collect from warehouse box): no address needed, so never a missing one. The
        # label's courier region says who collects ('KYLE TO COLLECT'); collect_summary counts them by that
        from engine.addresses.collectors import label_text
        c['collect'] = label_text(c['collection']['name']) if c['collection']['on'] else ''
        for x in c['cartons']:
            x['collect'] = c['collect']
        # The bulk pack its packs' Bulk packs cell puts it on: its first pack's (one consignment is one pallet's)
        cells = list(dict.fromkeys(x['bulk']['id'] for x in c['cartons'] if x.get('bulk')))
        first = next((x['bulk'] for x in c['cartons'] if x.get('bulk')), None)
        c['file_pallet'] = {'token': f"file:{first['id']}", 'spec': first['spec'], 'cells': first['cells']} if first else None
        if first and (len(cells) > 1 or any(not x.get('bulk') for x in c['cartons'])):
            rows = ", ".join(str(r) for x in c['cartons'] for r in (x.get('excel_rows') or [])[:1])
            warnings.append(f"#{c['number']} {c['destination']['receiver']}: its packs (rows {rows}) aren't all in one "
                            f"Bulk packs cell; all of them go in the bulk pack of {first['cells']}.")
    pallet_warnings = mark_pallets(cons, cartons, edits, resolve_spec, weights, pallet_specs, pallet_edits)
    if skipped:
        warnings.append(f"No store / receiver name and no address, left out of the courier CSV: {'; '.join(skipped)}")
    def who(c):  # an installer with no name yet: by the store its packs are for
        return c['destination']['receiver'] or f"installer for {c['cartons'][0]['store']}"
    # Collected ones are counted by collect_summary (preview, job report, stitch report), never as "No address"
    missing = [c for c in cons if c['no_address'] and not c['collect']]
    if missing:
        warnings.append(f"No address for {len(missing)} consignment{'s' if len(missing) != 1 else ''} "
                        f"({', '.join(f'#{c['number']} {who(c)}' for c in missing)}): pick a saved address "
                        f"or type one in with ✏️. Without one they're left out of the courier CSV.")
    if unsized:
        warnings.append(f"No size saved for packing spec {', '.join(sorted(set(unsized)))}: add it on the Packing Specs page "
                        f"and Update Previews. Until then its dimensions are left blank.")
    if unread:
        warnings.append(f"Couldn't read the size from {', '.join(sorted(set(unread)))} (expected e.g. OB1370170170, "
                        f"FP120170). Dimensions are left blank.")
    nameless = [c for c in cons if not c['destination']['receiver']]
    if nameless:
        warnings.append(f"No receiver name for {', '.join(f'#{c['number']} {one_line(c['destination']) or who(c)}' for c in nameless)}: "
                        f"add it with ✏️ (the courier needs one).")
    for c in cons:
        d = c['destination']
        if d['postcode'] and not (d['suburb'] and d['state']):
            warnings.append(f"Consignment {c['number']} ({d['receiver']}): incomplete address '{one_line(d)}'.")

    # Possible duplicates the tool shouldn't merge on its own
    by_receiver, by_street = {}, {}
    for c in cons:
        d = c['destination']
        by_receiver.setdefault(_norm(d['receiver']), []).append(c)
        by_street.setdefault(_address_key(f"{d['line1']} {d['line2']}"), []).append(c)
    for group in by_receiver.values():
        if len(group) > 1 and any(c['cartons'][0]['install'] for c in group):
            warnings.append(f"{group[0]['destination']['receiver']} has {len(group)} different addresses: "
                            + " · ".join(f"#{c['number']} {one_line(c['destination'])}" for c in group))
    for street, group in by_street.items():
        # Only when the suburb or postcode really differ (one is likely a typo). Several receivers at one identical
        # address are normal (shops in one centre): the preview's same-address banner offers to combine them on a pallet
        places = {(_address_key(c['destination']['suburb']), _norm(c['destination']['postcode'])) for c in group}
        if street and len(group) > 1 and len(places) > 1:
            warnings.append("Same street, different suburb/postcode: "
                            + " · ".join(f"#{c['number']} {one_line(c['destination'])}" for c in group))
    return cons, cartons, warnings + pallet_warnings


# ---------- output ----------

def dispatch_date(today=None):
    today = today or date.today()
    return f"{today.day}-{today.strftime('%b')}"


def sendable(consignments, cartons):
    """The consignments (and their cartons) that have an address, aren't collected from the warehouse and aren't on a
    pallet: the rest are left out of the courier CSV, the label map's packs and the address book. A pallet goes in the
    courier CSV as one entry of its own (bulk_entries), not as its packs."""
    keep = [c for c in consignments if not c.get('no_address') and not (c.get('collection') or {}).get('on')
            and not c.get('pallet')]
    numbers = {c['number'] for c in keep}
    return keep, [x for x in cartons if x['consignment'] in numbers]


SENDER_COLUMNS = {  # CSV column -> sender field: one sender for the whole file, on every row
    'Sender Name': 'name', 'Sender Address 1': 'line1', 'Sender Address 2': 'line2', 'Sender Town': 'suburb',
    'Sender State': 'state', 'Sender Postcode': 'postcode', 'Sender Country': 'country', 'Sender Contact': 'contact',
    'Sender Phone': 'phone', 'Sender Email': 'email',
}


def write_courier_csv(path, cartons, consignments, reference, fixed, sender=None, item_refs=None, export=None):
    """The OpenFreight courier CSV (CSV_HEADER): one row per packing label. item_refs: {item reference: the Open360
    Item Reference ('01T1QWXK Store')}, used as this file's Reference too, so courier labels booked from either
    file carry the same codes for Stitch Labels. A pack of several boxes ('2 x OB170170170') is No Items 2, with
    the weight and cubic of both boxes. A delivery outside Australia gets the export details (export: the
    preview's values, clean_export; the built-in EXPORT_DEFAULTS when not given), with Contents Weight = the row's
    weight."""
    from engine.courier.packing_specs import split_count
    by_number = {c['number']: c for c in consignments}
    item_refs = item_refs or {}
    export = clean_export(export or EXPORT_DEFAULTS)[0]
    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.writer(f)
        writer.writerow(CSV_HEADER)
        for carton in cartons:
            d = by_number[carton['consignment']]['destination']
            size = carton['size_cm']
            row = [''] * len(CSV_HEADER)
            row[0] = dispatch_date()
            row[1] = reference if carton['first_in_consignment'] else ''
            row[2:10] = [d['receiver'], d['line1'], d['line2'], d['suburb'], d['state'], d['postcode'], d['country'], d['contact']]
            row[12] = 'Y' if d['authority_to_leave'] else ''
            row[14] = fixed['who_pays']
            row[15] = fixed['charge_account']
            row[16] = by_number[carton['consignment']]['service_code_used']
            boxes = split_count(carton['packing_spec'])[0]
            row[17] = boxes
            row[18] = round(boxes * float(carton['weight_kg'] or 0), 2) if boxes > 1 else carton['weight_kg']
            row[20] = carton['item_type']
            if size:
                row[19] = round(boxes * size[0] * size[1] * size[2] / 1_000_000, 3)
                row[21:24] = [_num(v) for v in size]
            if (d.get('country') or 'AU').upper() != 'AU':
                for field, column in EXPORT_COLUMNS.items():
                    row[CSV_HEADER.index(column)] = export[field]
                row[CSV_HEADER.index('Contents Weight')] = row[18]
            if sender and sender.get('name'):
                for column, field in SENDER_COLUMNS.items():
                    row[CSV_HEADER.index(column)] = sender.get(field, '')
            row[-1] = item_refs.get(carton['item_reference'], carton['item_reference'])
            writer.writerow(row)


# ---------- TIG Open360 bulk upload ----------

# TIG Open360's standard bulk-upload header, exactly as its template has it (including the spaces in front of a few
# names), so the portal recognises every column.
OPEN360_HEADER = (
    "Receiver Name, Receiver Address Line1,Receiver Address Line2,Receiver Suburb,Receiver State,Receiver Postcode,"
    "Receiver Country,Receiver Contact Email,Receiver Contact Phone,Receiver Contact Name,Despatch Date,"
    "Special Instructions,Service,Shipment Reference,Is Receiver Residential,Internal Reference,Cost Centre,"
    "Item Quantity,Item Weight,Item Length,Item Width,Item Height,Item Type,Item Description,Item Reference,"
    "Total Items,Total Weight,Total Volume,Sender Address Line1,Sender Suburb,Sender State,Sender Postcode,"
    " Is Sender Residential,Authority To Leave,Is Dangerous Goods,DG Reference,DG Weight,DG Quantity,DG Type,"
    "DG Package Type,Special Service, Sender Name, Sender Address Line 2, Sender Country, Sender Contact Phone,"
    " Sender Contact Name"
).split(',')


def open360_items(cartons, consignments, tab_of=None, serials=None):
    """The cartons as Open360 rows, in the distribution file's order: [{consignment, destination, service,
    item_reference, packing_spec, weight_kg, size_cm, item_type, tab}]. tab_of: {pack key: tab number}, 1 for the
    first selected tab, counting to the right (every row is tab 1 when it's not given). serials: {pack key: '01T1'},
    the serial printed on its packing label, which starts its Item Reference."""
    by_number = {c['number']: c for c in consignments}
    tab_of, serials = tab_of or {}, serials or {}
    return [{'consignment': x['consignment'], 'destination': by_number[x['consignment']]['destination'],
             'service': by_number[x['consignment']]['service_code_used'], 'item_reference': x['item_reference'],
             'packing_spec': x['packing_spec'], 'weight_kg': x['weight_kg'], 'size_cm': x['size_cm'], 'item_type': x['item_type'],
             'label_no': x['label_no'], 'store': x['store'], 'tab': tab_of.get(x['pack_key'], 1),
             'serial': serials.get(x['pack_key'])}
            for x in cartons]


def unique_codes(count, length=4):
    """count different random codes of capital letters (QWXK). 4 letters, longer when there are so many rows that
    a repeat would get likely (26^4 = 456,976 codes; a code length is kept at least 1,000 times the rows)."""
    import secrets
    import string
    while 26 ** length < 1000 * max(count, 1):
        length += 1
    codes = set()
    while len(codes) < count:
        codes.add("".join(secrets.choice(string.ascii_uppercase) for _ in range(length)))
    return list(codes)


def open360_item_references(items, numbering='row'):
    """The Open360 Item Reference of each row and its unique code: '01T1QWXK Provision Clayton'
    = the label's serial in its tab ('01T1': the count in its tab, 'T' + the tab, T1 being the first selected tab;
    the same serial is printed on the packing label), the row's own random code, a space, the store. The serial is
    zero-padded within the tab (01..42, 001..150). Every row gets a different code (01T1QWXK, 02T1HBRM …), and
    serial + code ('01T1QWXK') is what Stitch Labels reads back off the courier label to find its packing label
    (label_stitcher.find_code). Codes are new on every Generate, so a label of another job, or of an earlier Generate
    of the same job, can't land on a packing label of this one.
      numbering='row'       01T1, 02T1 ... 01T2: the count of the label in its tab
      numbering='shipment'  01.1, 01.2 ... 02.1 (the older layout '01.1-QWXK-L-1-Store'): shipment, then its cartons
    Returns [(item reference, code)]."""
    if numbering == 'shipment':
        first, seen = {}, {}
        for x in items:
            first.setdefault(x['consignment'], len(first) + 1)
        most = max([sum(1 for y in items if y['consignment'] == c) for c in first] or [1])
        w_s, w_i = len(str(len(first))), len(str(most))
        prefixes = []
        for x in items:
            seen[x['consignment']] = seen.get(x['consignment'], 0) + 1
            prefixes.append(f"{first[x['consignment']]:0{w_s}d}.{seen[x['consignment']]:0{w_i}d}")
        codes = unique_codes(len(items))
        return [(f"{p}-{code}-L-{x['label_no']}-{x['store']}", code) for p, code, x in zip(prefixes, codes, items)]
    per_tab = Counter(x.get('tab', 1) for x in items)
    seen = Counter()
    codes = unique_codes(len(items))  # a different code on every row
    out = []
    for x, code in zip(items, codes):
        tab = x.get('tab', 1)
        seen[tab] += 1
        width = max(2, len(str(per_tab[tab])))  # 42 labels in a tab -> 01..42, 150 -> 001..150
        serial = x.get('serial') or f"{seen[tab]:0{width}d}T{tab}"  # the packing label's own serial when given
        out.append((f"{serial}{code} {x['store']}", f"{serial}{code}"))
    return out


def write_open360_csv(path, items, reference, despatch=None, numbering='row', item_refs=None):
    """TIG Open360's standard bulk-upload file, in the format the portal accepted (J477161 - Lux Test 30 - Open360.csv):
    one row per packing label, in the distribution file's order.

      Shipment Reference   the reference chosen in the preview, on every row (the portal joins a receiver's rows)
      Item Reference       '01T1QWXK Provision Clayton': the label's count in its tab, T + the tab (T1 = the first
                           selected tab), a unique code for Stitch Labels, then the store
      Internal Reference   kept but empty
      Item Quantity        boxes on that row: 2 for a Packing Spec '2 X OB170170170', else 1; Total Items the same
      Total Weight/Volume  the whole consignment's (all its rows, counting each box)
      Sender columns       kept but empty: the portal uses the account's sender
    Dates are d/m/yyyy, as Excel saves them; UTF-8 without a BOM, CRLF line endings.
    Returns [(Item Reference, code)] per row."""
    from engine.courier.packing_specs import split_count
    item_refs = item_refs or open360_item_references(items, numbering)  # given when the OpenFreight CSV shares them
    despatch = despatch or date.today()
    yes_no = lambda v: 'Y' if v else 'N'
    count = {id(x): split_count(x['packing_spec'])[0] for x in items}
    totals = {}
    for x in items:
        t = totals.setdefault(x['consignment'], {'weight': 0.0, 'volume': 0.0})
        t['weight'] += count[id(x)] * float(x['weight_kg'] or 0)
        if x['size_cm']:
            t['volume'] += count[id(x)] * x['size_cm'][0] * x['size_cm'][1] * x['size_cm'][2] / 1_000_000
    dim = lambda v: _num(v) if v not in ('', None) else ''
    with open(path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f, lineterminator='\r\n')
        writer.writerow(OPEN360_HEADER)
        for n, x in enumerate(items, start=1):
            d = x['destination']
            size = x['size_cm'] or ('', '', '')
            t = totals[x['consignment']]
            row = {
                'Receiver Name': d['receiver'], 'Receiver Address Line1': d['line1'], 'Receiver Address Line2': d['line2'],
                'Receiver Suburb': d['suburb'], 'Receiver State': d['state'], 'Receiver Postcode': d['postcode'],
                'Receiver Country': d.get('country') or 'AU', 'Receiver Contact Name': d.get('contact', ''),
                'Despatch Date': f"{despatch.day}/{despatch.month}/{despatch.year}", 'Service': x['service'],
                'Shipment Reference': reference, 'Is Receiver Residential': 'N',
                'Item Quantity': count[id(x)], 'Item Weight': x['weight_kg'],
                'Item Length': dim(size[0]), 'Item Width': dim(size[1]), 'Item Height': dim(size[2]),
                'Item Type': x['item_type'], 'Item Description': x['packing_spec'], 'Item Reference': item_refs[n - 1][0],
                'Total Items': count[id(x)], 'Total Weight': _num(round(t['weight'], 2)),
                'Total Volume': round(t['volume'], 3) if t['volume'] else '',
                'Authority To Leave': yes_no(d.get('authority_to_leave')), 'Is Dangerous Goods': 'N',
            }
            writer.writerow([row.get(h.strip(), '') for h in OPEN360_HEADER])
    return item_refs


def project_open360_items(project_dir):
    """Rebuilds an already generated project's Open360 rows from its courier CSV as last saved (address-book fills,
    edits, weights, service codes, a changed reference) and its label map, in the courier CSV's (= the distribution
    file's) order. Boxes whose size wasn't known then are sized now from the Packing Specs page.
    Returns (items, reference)."""
    import glob
    from engine.courier.packing_specs import SpecStore
    map_path = next(iter(glob.glob(os.path.join(project_dir, '*.labelmap.json'))), None)
    if not map_path:
        raise ValueError("This project has no label map (it was made before courier CSVs were added).")
    with open(map_path, encoding='utf-8') as f:
        label_map = json.load(f)
    with open(os.path.join(project_dir, label_map['files']['courier_csv']), encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    if rows and [h.strip() for h in rows[0]] == [h.strip() for h in OPEN360_HEADER]:
        raise ValueError("This project's courier CSV is already in the Open360 format.")
    col = {name: i for i, name in enumerate(rows[0]) if name != 'Reference'}
    ref_col = len(rows[0]) - 1  # the last 'Reference' column holds the item reference
    carton_of = {pk['item_reference']: {**pk, 'store': store} for store, packs in label_map['stores'].items() for pk in packs}
    con_of = {c['number']: c for c in label_map['consignments']}
    resolve = SpecStore(os.path.join(paths.DATA_DIR, 'packing_specs.json')).resolver()
    items = []
    for r in rows[1:]:
        pk = carton_of.get(r[ref_col])
        if not pk:
            continue
        get = lambda name: r[col[name]] if name in col else ''
        size = tuple(float(get(n)) for n in ('Item Length', 'Item Width', 'Item Height')) if get('Item Length') else None
        if size is None:
            size = resolve(pk.get('packing_spec', ''))['size_cm']
        items.append({'consignment': pk['consignment'], 'destination': dict(con_of[pk['consignment']]['destination']),
                      'service': get('Service Code'), 'item_reference': r[ref_col], 'packing_spec': pk.get('packing_spec', ''),
                      'weight_kg': get('Total Weight'), 'size_cm': size, 'item_type': get('Item Type') or 'Carton',
                      'label_no': pk['label'], 'store': pk['store']})
    # The CSV as last saved wins (it may have been edited after Generate, e.g. a changed reference)
    reference = next((r[1] for r in rows[1:] if len(r) > 1 and r[1]), label_map.get('consignment_reference', ''))
    return items, reference


def write_label_map(path, cartons, consignments, reference, pdf_name, csv_name, page_info, left_out=(), sender=None,
                    open360=None, project=None, bulk=()):
    """Everything needed to match courier labels to packing-label pages before stitching. left_out: cartons
    that have packing labels but aren't in the courier CSV (no complete address, collected, or on a pallet), listed so
    nothing goes missing. open360: {'file', 'shipment_reference', 'item_references': {item reference: (Open360 Item
    Reference, code)}}. csv_name: the courier file (the Open360 CSV); csv_row is each label's row in it.
    bulk: the bulk-pack rows (bulk_entries' cartons), after the packs' rows in the CSV: listed under 'bulk_packs' with
    their codes, so Stitch Labels knows their courier labels and sets them aside (they go on the pallet)."""
    open360 = open360 or {}
    o360_refs = open360.get('item_references', {})
    # A pack of several boxes ('2 x OB170170170') has a set of pages per box; each box takes its own courier label,
    # on the first page of its set (all boxes share the one CSV row and code: Item Quantity 2)
    box_pages = lambda key: [box[0] + 1 for box in (page_info.get('copies') or {}).get(key, []) if box]
    stores = {}
    for csv_row, carton in enumerate(cartons, start=2):  # row 1 is the header
        pages = page_info['pages'].get(carton['pack_key'], [])
        dest = next(c['destination'] for c in consignments if c['number'] == carton['consignment'])
        stores.setdefault(carton['store'], []).append({
            'item_reference': carton['item_reference'],
            'open360_item_reference': (o360_refs.get(carton['item_reference']) or (None, None))[0],
            'open360_code': (o360_refs.get(carton['item_reference']) or (None, None))[1],
            'label': carton['label_no'], 'of': carton['label_total'],
            'packing_spec': carton['packing_spec'],
            'pdf_pages': [p + 1 for p in pages],
            'courier_label_page': pages[0] + 1 if pages else None,
            'boxes': max(1, len(box_pages(carton['pack_key']))),
            'box_pages': box_pages(carton['pack_key']) or ([pages[0] + 1] if pages else []),
            'consignment': carton['consignment'],
            'headed_to': {'receiver': dest['receiver'], 'address': one_line(dest), 'installer': carton['install']},
            'csv_row': csv_row,
            'excel_rows': carton['excel_rows'],
            'job_numbers': carton['job_numbers'],
            'barcodes': carton['barcodes'],
        })
    data = {
        'consignment_reference': reference,
        'project': project,
        'sender': sender if sender and sender.get('name') else None,
        'dispatch_date': date.today().isoformat(),
        'files': {'packing_labels_pdf': pdf_name, 'courier_csv': csv_name, 'open360_csv': open360.get('file'),
                  'courier_csvs': open360.get('csv_files') or [csv_name]},
        'open360_shipment_reference': open360.get('shipment_reference'),
        'page_size_mm': page_info['page_size_mm'],
        'courier_label_region_mm': page_info['courier_region_mm'],
        'logo_region_mm': page_info.get('logo_region_mm'),
        'consignments': [{
            'number': c['number'],
            'destination': {k: v for k, v in c['destination'].items() if k != 'raw'},
            'service_code': c['service_code_used'],
            'edited_in_preview': c['edited'],
            'source_address': c['destination']['raw'],
            'cartons': [x['item_reference'] for x in c['cartons']],
        } for c in consignments],
        'stores': stores,
        'not_in_courier_csv': [{
            'item_reference': x['item_reference'], 'store': x['store'], 'packing_spec': x['packing_spec'],
            'label': x['label_no'], 'of': x['label_total'],
            'pdf_pages': [p + 1 for p in page_info['pages'].get(x['pack_key'], [])],
            'boxes': max(1, len(box_pages(x['pack_key']))),
            'box_pages': box_pages(x['pack_key']) or [p + 1 for p in page_info['pages'].get(x['pack_key'], [])][:1],
            'excel_rows': x['excel_rows'], 'job_numbers': x['job_numbers'],
            # Collected rather than sent ('KYLE TO COLLECT'): no courier label by design, not a missing address
            'reason': (f"collected: {x['collect']}" if x.get('collect') else
                       f"in {x['pallet']['name'].lower()}: its courier label goes on the bulk pack" if x.get('pallet')
                       else 'no complete delivery address'),
            'collect': x.get('collect', ''),
            'pallet': (x.get('pallet') or {}).get('name', ''),
        } for x in left_out],
        # One courier CSV entry per pallet: its courier label goes on the pallet, never on a packing label
        'bulk_packs': [{
            'name': x['bulk'], 'item_reference': x['item_reference'],
            'open360_item_reference': (o360_refs.get(x['item_reference']) or (None, None))[0],
            'open360_code': (o360_refs.get(x['item_reference']) or (None, None))[1],
            'packing_spec': x['packing_spec'], 'size_cm': x['size_cm'], 'weight_kg': x['weight_kg'],
            'item_type': x['item_type'], 'consignment': x['consignment'],
            'headed_to': {'receiver': d['receiver'], 'address': one_line(d)},
            'packs': [y['item_reference'] for y in left_out if (y.get('pallet') or {}).get('name') == x['bulk']],
            'csv_row': len(cartons) + 2 + n, 'excel_rows': x['excel_rows'],
        } for n, x in enumerate(bulk) for d in [next((c['destination'] for c in consignments if c['number'] == x['consignment']),
                                                    None) or {'receiver': x['store'], 'line1': '', 'line2': '', 'suburb': '',
                                                              'state': '', 'postcode': ''}]],
    }
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


# ---------- the other courier CSV, later ----------
# Generate (labels or Courier Import) keeps what both courier CSVs are made from in '<base>.courier.json' beside them,
# so the kind not chosen then can be made later in a moment, the same as it would have been: same rows, same Item
# References (so courier labels booked from either still stitch by code), same service codes, weights and export details.
RECIPE_SUFFIX = '.courier.json'
CSV_KINDS = {'open360': 'Open360', 'openfreight': 'OpenFreight'}


def _plain(value):
    """Tuples (sizes, item references) as lists for JSON."""
    if isinstance(value, dict):
        return {k: _plain(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_plain(v) for v in value]
    return value


def write_csv_recipe(path, base_name, reference, shipment_reference, fixed, export, cartons, consignments, items,
                     open360_refs, openfreight_refs, made):
    """Everything both courier CSVs are written from. made: {kind: file name} of the ones written now."""
    data = {
        'version': 1, 'base_name': base_name, 'reference': reference, 'shipment_reference': shipment_reference,
        'fixed': fixed, 'export': export, 'made': made,
        'cartons': [{k: v for k, v in x.items()} for x in cartons],
        # what the writers read of each consignment (its cartons are the list above)
        'consignments': [{'number': c['number'], 'destination': {k: v for k, v in c['destination'].items() if k != 'raw'},
                          'service_code_used': c['service_code_used']} for c in consignments],
        'open360': {'items': items, 'item_refs': open360_refs},
        'openfreight': {'item_refs': openfreight_refs},
    }
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(_plain(data), f, ensure_ascii=False)


def csv_from_recipe(project_dir, recipe_name, kind):
    """Writes the courier CSV of this kind from the project's recipe, beside the others. Returns its file name."""
    if kind not in CSV_KINDS:
        raise ValueError("Choose Open360 or OpenFreight.")
    with open(os.path.join(project_dir, os.path.basename(recipe_name)), encoding='utf-8') as f:
        r = json.load(f)
    name = f"{r['base_name']} - {CSV_KINDS[kind]}.csv"
    from engine.core.core_math import unused_name
    name = unused_name(project_dir, name)  # never over a file already there: the user may have edited it
    path = os.path.join(project_dir, name)
    if kind == 'open360':
        items = [{**i, 'size_cm': tuple(i['size_cm']) if i.get('size_cm') else None} for i in r['open360']['items']]
        write_open360_csv(path, items, r['shipment_reference'], item_refs=[tuple(x) for x in r['open360']['item_refs']])
    else:
        cartons = [{**x, 'size_cm': tuple(x['size_cm']) if x.get('size_cm') else None} for x in r['cartons']]
        write_courier_csv(path, cartons, r['consignments'], r['reference'], r['fixed'],
                          item_refs=r['openfreight']['item_refs'], export=r.get('export'))
    r.setdefault('made', {})[kind] = name
    with open(os.path.join(project_dir, os.path.basename(recipe_name)), 'w', encoding='utf-8') as f:
        json.dump(r, f, ensure_ascii=False)
    return name
