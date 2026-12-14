"""State and Region are one field under two names: a New Zealand address takes the Region, an Australian one the State,
and either stands in for the other when only one is given. An Australian list's Region is often Metro / Regional:
it is never saved or sent as the state."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.addresses.address_import import map_columns, _row_address  # noqa: E402
from engine.courier.courier_export import pick_state, resolve_destination  # noqa: E402
from engine.packing_labels.packing_label_generator import _header_field  # noqa: E402


def _states(rows):
    """The state each data row of an address list gives (Update in bulk)."""
    header, cols = map_columns(rows)
    return [_row_address(r, cols).get('state') for r in rows[header + 1:]]


def test_an_australian_list_takes_the_state_not_its_metro_region():
    assert _states([["Store Name", "Address 1", "Suburb", "State", "Postcode", "Region"],
                    ["Northside", "Shop 14, 300 Swan St", "Richmond", "VIC", "3121", "Metro"],
                    ["Seaview", "Shop 2, 23 Esplanade", "Cairns", "QLD", "4870", "Regional"]]) == ["VIC", "QLD"]
    # the same with Region first
    assert _states([["Store Name", "Address 1", "Suburb", "Region", "Postcode", "State"],
                    ["Northside", "Shop 14, 300 Swan St", "Richmond", "Metro", "3121", "VIC"]]) == ["VIC"]


def test_a_new_zealand_list_takes_the_region():
    assert _states([["Receiver", "Address 1", "Suburb", "Region", "Postcode"],
                    ["Ponsonby", "12 Ponsonby Rd", "Grey Lynn", "Auckland", "1011"]]) == ["Auckland"]
    # a State column beside it (an export that always has one): the Region still wins for New Zealand
    assert _states([["Receiver", "Address 1", "Suburb", "State", "Region", "Postcode", "Country"],
                    ["Ponsonby", "12 Ponsonby Rd", "Grey Lynn", "AUK", "Auckland", "1011", "New Zealand"]]) == ["Auckland"]


def test_a_mixed_list_picks_per_row_by_country():
    rows = [["Store Name", "Address 1", "Suburb", "State", "Region", "Postcode", "Country"],
            ["Northside", "Shop 14, 300 Swan St", "Richmond", "VIC", "Metro", "3121", "AU"],
            ["Ponsonby", "12 Ponsonby Rd", "Grey Lynn", "", "Auckland", "1011", "NZ"],
            ["Riccarton", "129 Riccarton Rd", "Riccarton", "", "Canterbury", "8011", ""]]  # no country: by its region
    assert _states(rows) == ["VIC", "Auckland", "Canterbury"]


def test_region_stands_in_for_state_in_australia_only_when_it_is_a_state():
    assert _states([["Store Name", "Address 1", "Suburb", "Region", "Postcode"],
                    ["Northside", "Shop 14, 300 Swan St", "Richmond", "VIC", "3121"],
                    ["Westgate", "9 Barkly St", "Footscray", "Metro", "3011"]]) == ["VIC", ""]


def test_every_other_column_is_still_found():
    header = ["Store Code", "Store Name", "Attn", "Address 1", "Suburb", "State", "Postcode", "Region", "Phone"]
    _, cols = map_columns([header, ["S101", "Northside", "Store Manager", "Shop 14", "Richmond", "VIC", "3121", "Metro", "03 9000"]])
    assert {f: header[c] for f, c in cols.items()} == {
        'receiver': "Store Name", 'contact': "Attn", 'line1': "Address 1", 'suburb': "Suburb", 'state': "State",
        'region': "Region", 'postcode': "Postcode"}


def test_pick_state():
    assert pick_state("VIC", "Metro") == "VIC"
    assert pick_state("", "Metro") == ""                      # Australia: Metro is not a state
    assert pick_state("", "Victoria") == "Victoria"           # a state by name stands in
    assert pick_state("", "Auckland") == "Auckland"           # a New Zealand region: NZ
    assert pick_state("", "AUK") == "AUK"
    assert pick_state("AUK", "Auckland", "NZ") == "Auckland"  # NZ takes the Region
    assert pick_state("TAS", "") == "TAS"                     # TAS on its own is Tasmania
    assert pick_state("NSW", "Auckland") == "NSW"             # an Australian state: AU, so the State


def test_distribution_files_read_region_as_the_states_other_name():
    assert _header_field("Region") == 'region' and _header_field("State") == 'state'
    store = {'store_name': "Northside", 'address_1': "Shop 14, 300 Swan St", 'suburb': "Richmond", 'postcode': "3121"}
    assert resolve_destination({**store, 'state': "VIC", 'region': "Metro"})['state'] == "VIC"
    au = resolve_destination({**store, 'state': "", 'region': "Metro"})
    assert au['state'] == "" and au['country'] == "AU"        # never METRO on the courier CSV
    nz = resolve_destination({'store_name': "Ponsonby", 'address_1': "12 Ponsonby Rd", 'suburb': "Grey Lynn",
                              'postcode': "1011", 'state': "", 'region': "Auckland"})
    assert nz['state'] == "AUCKLAND" and nz['country'] == "NZ"
