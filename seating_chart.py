#!/usr/bin/env python3
"""
Beneduce Vineyards Seating Chart Generator
==========================================
Usage:
    python seating_chart.py <manifest.csv> <template.pptx> [output_name]

    output_name defaults to "seating_chart_output"

Outputs:
    <output_name>.pptx  — updated seating chart presentation
    <output_name>.html  — interactive HTML visual seating chart

Assignment priorities:
    1. Resolve join groups (parties wanting to sit together)
    2. Large groups with specific placement notes assigned first
    3. Honor first-preference area; overflow to second preference
    4. Shade preference (notes containing shade/umbrella keywords) → SU tables
    5. Consecutive tables for groups needing multiple tables
    6. Remaining overflow goes to Picnic area

Table areas:
    stone_patio  → SC1–SC16       (Slide 1)
    lawn         → L50–L61, NU10–NU19, SU0–SU5, L0–L10, L11–L43  (Slides 2–3)
    crush_pad    → CP1–CP8, CP11–CP22  (Slide 5)
    picnic       → P1–P24         (Slide 4)

Note: SU6–SU9 are reserved for private events and skipped.
"""

import csv
import re
import sys
import copy
import json
from pathlib import Path
from collections import defaultdict
from lxml import etree
from pptx import Presentation

# ─── TABLE CONFIGURATION ─────────────────────────────────────────────────────

TABLE_CONFIG = {}

# Stone Patio: SC1–SC16, capacity 6 each (shaded / hard surface)
for _i in range(1, 17):
    TABLE_CONFIG[f"SC{_i}"] = {"capacity": 6, "area": "stone_patio", "shade": True}

# Lawn upper round tables: L50–L61, capacity 4
for _i in range(50, 62):
    TABLE_CONFIG[f"L{_i}"] = {"capacity": 4, "area": "lawn", "shade": False}

# No-umbrella tables: NU10–NU19, capacity 4
for _i in range(10, 20):
    TABLE_CONFIG[f"NU{_i}"] = {"capacity": 4, "area": "lawn", "shade": False}

# Sun-umbrella tables: SU0–SU5 available, SU6–SU9 reserved for private event
for _i in range(0, 6):
    TABLE_CONFIG[f"SU{_i}"] = {"capacity": 4, "area": "lawn", "shade": True}
for _i in range(6, 10):
    TABLE_CONFIG[f"SU{_i}"] = {"capacity": 4, "area": "lawn", "shade": True, "reserved": True}

# Small lawn tables: L0–L10, L20, L30, L40, capacity 4
# (L20/L30/L40 are small square tables at the end of each row, not large rectangular)
for _i in list(range(0, 11)) + [20, 30, 40]:
    TABLE_CONFIG[f"L{_i}"] = {"capacity": 4, "area": "lawn", "shade": False}

# Large rectangular lawn tables (verified by shape width ≥ 861600 EMU):
#   Bottom row: L11–L17 | Middle row: L21–L26 | Upper row: L31–L36 | Top row: L41–L43
for _i in list(range(11, 18)) + list(range(21, 27)) + list(range(31, 37)) + list(range(41, 44)):
    TABLE_CONFIG[f"L{_i}"] = {"capacity": 10, "area": "lawn", "shade": False}

# Picnic: P1–P10 (capacity 4), P11–P24 (capacity 6)
for _i in range(1, 11):
    TABLE_CONFIG[f"P{_i}"] = {"capacity": 4, "area": "picnic", "shade": False}
for _i in range(11, 25):
    TABLE_CONFIG[f"P{_i}"] = {"capacity": 6, "area": "picnic", "shade": False}

# Crush Pad: CP1–CP8 (small, capacity 3), CP11–CP22 (large, capacity 8)
for _i in range(1, 9):
    TABLE_CONFIG[f"CP{_i}"] = {"capacity": 3, "area": "crush_pad", "shade": True}
for _i in range(11, 23):
    TABLE_CONFIG[f"CP{_i}"] = {"capacity": 8, "area": "crush_pad", "shade": True}

# Preference text → area key
AREA_ALIASES = {
    "stone patio seating": "stone_patio",
    "stone patio":         "stone_patio",
    "lawn seating":        "lawn",
    "lawn":                "lawn",
    "crush pad seating":   "crush_pad",
    "crush pad":           "crush_pad",
    "picnic":              "picnic",
    "":                    None,
}

# Assignment order within each area (preferred → last resort)
# Stone Patio: SC13–16 first so groups requesting "near stage" (Kip Cleverley) land there
_SC_ORDER = [
    "SC13","SC14","SC15","SC16",# col 4 — far right / near stage
    "SC9","SC10","SC11","SC12", # col 3 — center-right
    "SC5","SC6","SC7","SC8",   # col 2 — center-left
    "SC1","SC2","SC3","SC4",   # col 1 — far left
]

# Lawn: large tables ordered by physical row so multi-table groups stay adjacent.
# Within each row tables are listed left→right (ascending left coordinate).
# Bottom row (top ≈ 3713–3745): L17 L16 L15 L14  [gap]  L13 L12 L11
# Middle row (top ≈ 2900–2916): L26 L25 L24 L23  L22 L21
# Upper row  (top ≈ 1377–1399): L36 L35 L34 L33  L32 L31
# Top row    (top ≈  624– 656): L43 L42 L41
_LAWN_LARGE = (
    ["L17","L16","L15","L14","L13","L12","L11"] +  # bottom row
    ["L26","L25","L24","L23","L22","L21"]       +  # middle row
    ["L36","L35","L34","L33","L32","L31"]       +  # upper row
    ["L43","L42","L41"]                            # top row
)
_LAWN_ORDER = (
    _LAWN_LARGE +
    [f"L{i}" for i in [58,59,60,61, 57,56,55,54,53,52,51,50]] +
    [f"NU{i}" for i in [14,15,16,17,18,19, 10,11,12,13]] +
    [f"SU{i}" for i in [0,1,2,3,4,5]] +
    ["L20","L30","L40"] +
    [f"L{i}" for i in range(0, 11)]
)

AREA_TABLE_ORDER = {
    "stone_patio": _SC_ORDER,
    "lawn":        _LAWN_ORDER,
    "crush_pad":   [f"CP{i}" for i in range(11, 23)] + [f"CP{i}" for i in range(1, 9)],
    "picnic":      [f"P{i}" for i in range(11, 25)] + [f"P{i}" for i in range(1, 11)],
}

# ─── CSV PARSING ─────────────────────────────────────────────────────────────

def parse_csv(path: str) -> list[dict]:
    """Parse the Beneduce manifest CSV into reservation dicts."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        rows = list(reader)

    # Find the header row (contains "Booking ID")
    hdr_idx = None
    for i, row in enumerate(rows):
        cleaned = [c.strip().strip('"') for c in row]
        if "Booking ID" in cleaned:
            hdr_idx = i
            break
    if hdr_idx is None:
        raise ValueError("Cannot find 'Booking ID' header in CSV")

    headers = [c.strip().strip('"') for c in rows[hdr_idx]]
    ci = {h: i for i, h in enumerate(headers)}

    def col(row, name, default=""):
        idx = ci.get(name)
        return row[idx].strip().strip('"') if idx is not None and idx < len(row) else default

    reservations = []
    for row in rows[hdr_idx + 1:]:
        cleaned = [c.strip().strip('"') for c in row]
        if not cleaned or not cleaned[0].startswith("#"):
            continue

        contact = col(cleaned, "Contact")
        name_parts = contact.strip().split()
        # Normalize to title case (handles "EMILIE BROWN", "therese gonzales", etc.)
        name_parts = [p.capitalize() for p in name_parts]
        last_name  = name_parts[-1] if name_parts else contact
        first_name = name_parts[0]  if len(name_parts) > 1 else ""

        pax_raw = col(cleaned, "Pax", "1")
        pax_match = re.search(r"\d+", pax_raw)
        pax = int(pax_match.group()) if pax_match else 1

        pref1_key = col(cleaned, "First preference (picnic)").lower().strip()
        pref2_key = col(cleaned, "Second preference (1-3)").lower().strip()
        join_raw  = col(cleaned, "Name of party to join")
        notes_raw = col(cleaned, "Notes")

        reservations.append({
            "id":         cleaned[0],
            "contact":    contact,
            "first_name": first_name,
            "last_name":  last_name,
            "pax":        pax,
            "pref1":      AREA_ALIASES.get(pref1_key),
            "pref2":      AREA_ALIASES.get(pref2_key),
            "join_raw":   join_raw,
            "notes":      notes_raw,
            "tables":     [],
        })
    return reservations

# ─── GROUP BUILDING ──────────────────────────────────────────────────────────

# Known party name → canonical group key
_PARTY_PATTERNS = [
    ("krause",     r"krause"),
    ("cindy_house", r"cindy house|judy ender"),
    ("cleverley",  r"cleverley|aysan"),
    ("karp",       r"\bkarp\b"),
    ("rooney",     r"\brooney\b"),
]

def _extract_key(text: str) -> str | None:
    text = text.lower()
    for key, pat in _PARTY_PATTERNS:
        if re.search(pat, text):
            return key
    return None

_KNOWN_PATTERN_KEYS = {"krause", "cindy_house", "cleverley", "karp", "rooney"}

def build_groups(reservations: list[dict]) -> list[list[dict]]:
    """
    Cluster reservations into seating groups.
    Logic:
      1. join_raw field → party key (e.g. "Michele Krause" → "krause")
      2. Contact name matching a known party → host of that party
      3. Duplicate contact names → same group (handles split bookings by one person),
         BUT only if neither booking already belongs to a known named party.
    """
    # Step 1: initial key assignment
    for res in reservations:
        join_key    = _extract_key(res["join_raw"]) if res["join_raw"] else None
        contact_key = _extract_key(res["contact"])
        res["_gkey"] = join_key or contact_key or res["id"]

    # Step 2: merge duplicate contact names, but never break a known pattern group
    name_map: dict[str, list] = defaultdict(list)
    for res in reservations:
        name_map[res["contact"].lower().strip()].append(res)
    for name, grp in name_map.items():
        if len(grp) > 1:
            existing_keys = {r["_gkey"] for r in grp}
            pattern_keys  = existing_keys & _KNOWN_PATTERN_KEYS
            if pattern_keys:
                # Keep all under the known pattern key
                shared = next(iter(pattern_keys))
            else:
                shared = f"_dup_{name}"
            for r in grp:
                r["_gkey"] = shared

    # Build groups
    grouped: dict[str, list] = defaultdict(list)
    for res in reservations:
        grouped[res["_gkey"]].append(res)
    groups = list(grouped.values())

    # Annotate each group member with collective totals / host name
    for group in groups:
        gkey = group[0]["_gkey"]
        total_pax = sum(r["pax"] for r in group)
        # Majority-vote on area preferences (weighted by pax)
        pref1_votes: dict[str, int] = defaultdict(int)
        pref2_votes: dict[str, int] = defaultdict(int)
        for res in group:
            if res["pref1"]: pref1_votes[res["pref1"]] += res["pax"]
            if res["pref2"]: pref2_votes[res["pref2"]] += res["pax"]
        pref1 = max(pref1_votes, key=pref1_votes.get) if pref1_votes else None
        pref2 = max(pref2_votes, key=pref2_votes.get) if pref2_votes else None

        # Host selection:
        #  - For named pattern groups: prefer the reservation whose contact IS the party
        #    (i.e., contact_key matches the group key) over joiners.
        #  - Fallback: largest booking, then earliest booking ID.
        if gkey in _KNOWN_PATTERN_KEYS:
            natural_hosts = [r for r in group if _extract_key(r["contact"]) == gkey]
            host = (max(natural_hosts, key=lambda r: r["pax"])
                    if natural_hosts
                    else sorted(group, key=lambda r: (-r["pax"], r["id"]))[0])
        else:
            host = sorted(group, key=lambda r: (-r["pax"], r["id"]))[0]

        notes_combined = " | ".join(r["notes"] for r in group if r["notes"])
        for res in group:
            res["_group_pax"]   = total_pax
            res["_group_pref1"] = pref1
            res["_group_pref2"] = pref2
            res["_host_last"]   = host["last_name"]
            res["_host_first"]  = host["first_name"]
            res["_notes"]       = notes_combined

    return groups

# ─── TABLE ASSIGNMENT ────────────────────────────────────────────────────────

def assign_tables(groups: list[list[dict]]) -> dict[str, dict]:
    """
    Assign tables to groups; returns {table_id: assignment_info}.
    Modifies each reservation dict's 'tables' list in place.
    """
    used: set[str] = set()

    def available_tables(area: str, prefer_shade: bool = False) -> list[str]:
        order = AREA_TABLE_ORDER.get(area, [])
        tables = [t for t in order if t not in used and not TABLE_CONFIG.get(t, {}).get("reserved")]
        if prefer_shade:
            shade = [t for t in tables if TABLE_CONFIG[t].get("shade")]
            no_shade = [t for t in tables if not TABLE_CONFIG[t].get("shade")]
            return shade + no_shade
        return tables

    assignments: dict[str, dict] = {}

    # Sort: larger groups first; groups with specific notes first within same size
    def sort_key(group):
        total = group[0]["_group_pax"]
        has_note = bool(group[0]["_notes"])
        return (-total, 0 if has_note else 1)

    for group in sorted(groups, key=sort_key):
        total        = group[0]["_group_pax"]
        host_last    = group[0]["_host_last"]
        host_first   = group[0]["_host_first"]
        pref1        = group[0]["_group_pref1"]
        pref2        = group[0]["_group_pref2"]
        notes        = group[0]["_notes"]

        # Detect special needs from notes
        wants_shade  = bool(re.search(r"shade|umbrella|cover", notes.lower()))
        # (accessibility handled by keeping all tables accessible; extend if needed)

        # Build area priority list
        areas = []
        if pref1: areas.append(pref1)
        if pref2 and pref2 != pref1: areas.append(pref2)
        for fallback in ["lawn", "stone_patio", "crush_pad", "picnic"]:
            if fallback not in areas:
                areas.append(fallback)

        assigned = False
        for area in areas:
            pool = available_tables(area, prefer_shade=wants_shade)
            # Greedily pick consecutive tables until capacity is met
            picked, cap_total = [], 0
            for tid in pool:
                if cap_total >= total:
                    break
                picked.append(tid)
                cap_total += TABLE_CONFIG[tid]["capacity"]

            if cap_total >= total:
                # Distribute pax across picked tables
                remaining = total
                for tid in picked:
                    sub = min(remaining, TABLE_CONFIG[tid]["capacity"])
                    assignments[tid] = {
                        "host_last":  host_last,
                        "host_first": host_first,
                        "total_pax":  total,
                        "sub_pax":    sub,
                        "area":       area,
                        "notes":      notes,
                    }
                    used.add(tid)
                    for res in group:
                        res["tables"].append(tid)
                    remaining -= sub
                assigned = True
                break

        if not assigned:
            print(f"  ⚠ WARNING: no space for {host_last} ({total} guests) — check capacity")

    return assignments

# ─── PPTX UPDATE ─────────────────────────────────────────────────────────────

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

def _display_id(tid: str) -> str:
    """CP12 → 'CP 12', everything else unchanged."""
    if tid.startswith("CP"):
        return f"CP {tid[2:]}"
    return tid

def _set_shape_text(shape, new_text: str):
    """
    Replace the text of a shape while preserving all run formatting (font,
    size, color, bold).  Handles one-paragraph / one-run shapes as used in
    the Beneduce template.
    """
    txBody = shape.text_frame._txBody
    ns = _NS_A
    paras = txBody.findall(f"{{{ns}}}p")

    # Capture existing rPr from the first run (if any)
    rPr_copy = None
    if paras:
        runs = paras[0].findall(f"{{{ns}}}r")
        if runs:
            rPr = runs[0].find(f"{{{ns}}}rPr")
            if rPr is not None:
                rPr_copy = copy.deepcopy(rPr)

    # Remove all paragraphs
    for p in paras:
        txBody.remove(p)

    # Build a fresh paragraph / run / text node
    p_new = etree.SubElement(txBody, f"{{{ns}}}p")
    r_new = etree.SubElement(p_new, f"{{{ns}}}r")
    if rPr_copy is not None:
        r_new.insert(0, rPr_copy)
    t_new = etree.SubElement(r_new, f"{{{ns}}}t")
    t_new.text = new_text


def update_pptx(template_path: str, output_path: str, assignments: dict):
    """
    Load template PPTX, clear last week's names from all table shapes,
    write new assignments, and save.
    """
    prs = Presentation(template_path)

    table_id_re = re.compile(r"^(SC\d+|L\d+|NU\d+|SU\d+|P\d+|CP\s*\d+)")

    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            raw_text = shape.text_frame.text.strip()
            m = table_id_re.match(raw_text)
            if not m:
                continue

            tid = re.sub(r"\s+", "", m.group(1))  # normalise "CP 12" → "CP12"

            if tid in assignments:
                a = assignments[tid]
                fi = f"{a['host_first'][0]}." if a["host_first"] else ""
                label = _display_id(tid)
                if fi:
                    new_text = f"{label} {fi} {a['host_last']} ({a['sub_pax']})"
                else:
                    new_text = f"{label} {a['host_last']} ({a['sub_pax']})"
            else:
                # Clear to bare table ID
                new_text = _display_id(tid)

            _set_shape_text(shape, new_text)

    prs.save(output_path)
    print(f"  ✓ PPTX saved → {output_path}")

# ─── HTML OUTPUT ─────────────────────────────────────────────────────────────

# Coordinate data for HTML layout (from PPTX EMU coords)
# Format: tid → (left, top, width, height) in EMU
_SHAPE_COORDS = {
    # — Stone Patio (Slide 1) ——————————————
    "SC4":  (1986950,794600,792300,789000),  "SC3":  (1986950,1996211,792300,789000),
    "SC2":  (1986950,3001234,792300,789000), "SC1":  (1986950,4136164,792300,789000),
    "SC9":  (6048087,4136164,792300,789000), "SC5":  (4042502,4136164,792300,789000),
    "SC6":  (4042502,3001234,792300,789000), "SC10": (6048087,3001234,792300,789000),
    "SC11": (6048087,1917586,792300,789000), "SC7":  (4042502,1996211,792300,789000),
    "SC8":  (4042502,794600,792300,789000),  "SC12": (6048087,794600,792300,789000),
    "SC13": (7899208,4136164,792300,789000), "SC14": (7890644,3001234,792300,789000),
    "SC15": (7890644,1917586,792300,789000), "SC16": (7890644,794600,792300,789000),
    # — Lawn Upper (Slide 2) ———————————————
    "L50":  (4790541,3258287,634200,645900), "L51":  (4790541,2259837,634200,645900),
    "L52":  (4790541,1343612,634200,645900), "L53":  (4752191,416600,634200,645900),
    "L58":  (248691,416600,634200,645900),   "L59":  (210341,1381475,634200,645900),
    "L60":  (210341,2409262,634200,645900),  "L61":  (210341,3437050,634200,645900),
    "L57":  (1176391,316125,634200,645900),  "L56":  (2138941,316125,634200,645900),
    "L55":  (3049166,316125,634200,645900),  "L54":  (3846829,316125,634200,645900),
    "NU10": (3598291,2927425,634200,645900), "NU11": (3049166,3733525,634200,645900),
    "NU13": (2047666,3733525,634200,645900), "NU14": (1413466,2927425,634200,645900),
    "NU12": (2505891,2989275,634200,645900), "NU16": (2047666,1381475,634200,645900),
    "NU15": (1413466,2027375,634200,645900), "NU18": (3017391,1381475,634200,645900),
    "NU19": (3514716,2097800,634200,645900), "NU17": (2526991,2024837,634200,645900),
    "SU1":  (7803566,3258275,634200,645900), "SU2":  (7050216,2673275,634200,645900),
    "SU4":  (5932854,2673275,634200,645900), "SU5":  (5943416,1705275,634200,645900),
    "SU3":  (6687654,3372800,634200,645900), "SU7":  (7096291,1705275,634200,645900),
    "SU6":  (6563691,1059375,634200,645900), "SU9":  (8209816,1705275,634200,645900),
    "SU0":  (8267391,2571750,634200,645900), "SU8":  (7575616,1059387,634200,645900),
    # — Lawn Main (Slide 3) ————————————————
    "L22":  (5539330,2904312,911100,324000), "L13":  (5060250,3713633,911100,324000),
    "L11":  (7304007,3713626,911100,324000), "L21":  (6790724,2904320,911100,324000),
    "L3":   (5082541,4431354,576600,506700), "L2":   (6356549,4431300,576600,506700),
    "L1":   (7095990,4431300,576600,506700), "L0":   (8369963,4431329,576600,506700),
    "L12":  (6212516,3745863,911100,324000), "L20":  (8279780,2846038,576600,506700),
    "L14":  (3538785,3722632,861600,306000), "L16":  (1544313,3721762,861600,306000),
    "L17":  (547096,3721745,861600,306000),  "L15":  (2541538,3721758,861600,306000),
    "L7":   (1673235,4445090,545100,479100), "L6":   (2393933,4445149,545100,479100),
    "L5":   (3114623,4445158,545100,479100), "L4":   (4349950,4445224,545100,479100),
    "L8":   (917017,4445090,545100,479100),  "L9":   (160825,4445090,545100,479100),
    "L32":  (5206592,1377300,911100,324000), "L43":  (4895050,624346,911100,324000),
    "L41":  (7138807,624338,911100,324000),  "L31":  (6457986,1377308,911100,324000),
    "L42":  (6047316,656575,911100,324000),  "L40":  (8230280,533000,576600,506700),
    "L30":  (8119305,1377300,576600,506700), "L23":  (3538785,2916770,861600,306000),
    "L25":  (1544313,2915899,861600,306000), "L26":  (547096,2915882,861600,306000),
    "L24":  (2541538,2915895,861600,306000), "L33":  (3591060,1399095,861600,306000),
    "L35":  (1596588,1398224,861600,306000), "L36":  (599371,1398207,861600,306000),
    "L34":  (2593813,1398220,861600,306000), "L10":  (8479155,3638675,576600,506700),
    # — Picnic (Slide 4) ——————————————————
    "P24":  (3056070,1099627,751200,752400), "P18":  (2592039,2370762,751200,752400),
    "P12":  (3485170,3391379,751200,752400), "P22":  (2085882,1436415,751200,752400),
    "P14":  (2417351,3391367,751200,752400), "P20":  (924600,1976795,751200,752400),
    "P16":  (1385738,2855160,751200,752400), "P23":  (4586273,1193564,751200,752400),
    "P17":  (5337479,2207950,751200,752400), "P19":  (6616186,1676694,751200,752400),
    "P21":  (5601227,1233389,751200,752400), "P15":  (6616172,2700833,751200,752400),
    "P11":  (4625455,3270158,751200,752400), "P13":  (5694705,3182512,751200,752400),
    "P10":  (1601280,4143779,751200,698400), "P5":   (7685610,2724661,751200,698400),
    "P7":   (6833541,3724986,751200,698400), "P9":   (5434460,4325565,751200,698400),
    "P1":   (5191671,248958,751200,698400),  "P2":   (2521964,209169,751200,698400),
    "P4":   (1334671,589196,751200,698400),  "P3":   (6533973,709724,751200,698400),
    "P6":   (262921,1220571,751200,698400),  "P8":   (354155,3418379,751200,698400),
    # — Crush Pad (Slide 5) ———————————————
    "CP12": (890606,2299442,959100,452400),  "CP13": (890606,3264192,959100,452400),
    "CP11": (890606,1340249,959100,452400),  "CP14": (2572326,1337474,959100,452400),
    "CP17": (4254065,1343024,959100,452400), "CP18": (4254065,2302217,959100,452400),
    "CP19": (4254065,3266967,959100,452400), "CP15": (2572326,2296667,959100,452400),
    "CP16": (2572326,3261417,959100,452400), "CP20": (5935777,1340249,959100,452400),
    "CP22": (5935777,3264192,959100,452400), "CP21": (5935777,2299442,959100,452400),
    "CP1":  (251200,4295801,618600,482100),  "CP8":  (7253807,1255196,618600,482100),
    "CP3":  (3583440,4295801,618600,482100), "CP2":  (1914295,4295801,618600,482100),
    "CP7":  (7252939,2135329,618600,482100), "CP6":  (7281282,3152801,618600,482100),
    "CP5":  (6350979,4295801,618600,482100), "CP4":  (5087475,4295801,618600,482100),
}

_AREA_SLIDES = {
    "stone_patio": "Stone Patio",
    "lawn_upper":  "Lawn — Upper",
    "lawn_main":   "Lawn — Main",
    "picnic":      "Picnic",
    "crush_pad":   "Crush Pad",
}

_AREA_COLORS = {
    "stone_patio": ("#6b5b45", "#f5f0ea"),   # warm stone
    "lawn_upper":  ("#2d6a4f", "#d8f3dc"),   # deep green
    "lawn_main":   ("#40916c", "#d8f3dc"),
    "picnic":      ("#b5451b", "#fde8de"),   # terracotta
    "crush_pad":   ("#7b2d8b", "#f3e8fa"),   # grape / burgundy
}

_SLIDE_FOR_TABLE = {
    **{f"SC{i}": "stone_patio"  for i in range(1, 17)},
    **{f"L{i}":  "lawn_upper"   for i in range(50, 62)},
    **{f"NU{i}": "lawn_upper"   for i in range(10, 20)},
    **{f"SU{i}": "lawn_upper"   for i in range(0, 10)},
    **{f"L{i}":  "lawn_main"    for i in list(range(0, 11)) + list(range(11, 18)) +
                                         list(range(20, 27)) + list(range(30, 37)) + list(range(40, 44))},
    **{f"P{i}":  "picnic"       for i in range(1, 25)},
    **{f"CP{i}": "crush_pad"    for i in list(range(1, 9)) + list(range(11, 23))},
}


# Map zone definitions — calibrated against the 2600 × 1427 Beneduce venue illustration.
#
# ZONE CORRECTION: "Stone Patio Seating" (SC tables) maps to the LEFT circular
# shade-cloth areas on the venue map ("Shaded Patios").  The center stone-paved
# circle ("Stone Patio" on the map) holds the umbrella tables (lawn_upper / SU/NU).
#
# map_box_pct: (left%, top%, width%, height%) as % of the 2600 × 1427 map image.
# slide_bounds: (min_left_emu, min_top_emu, max_right_emu, max_bottom_emu) from PPTX.

_MAP_ZONES: dict = {
    "stone_patio": {
        "label":        "Stone Patio",
        "map_box_pct":  (1.2, 27.7, 16.2, 22.8),   # LEFT shade-cloth circles
        "slide_bounds": (1986950, 794600, 8682944, 4925164),
        "color":        "#3B4443",
        "bg":           "rgba(59,68,67,0.22)",
    },
    "lawn_upper": {
        "label":        "Stone Circle",
        "map_box_pct":  (20.9, 17.4, 25.6, 22.2),   # CENTER stone circle + umbrellas
        "slide_bounds": (210341, 316125, 8901591, 4379425),
        "color":        "#5c6e5c",
        "bg":           "rgba(92,110,92,0.22)",
    },
    "lawn_main": {
        "label":        "Lawn",
        "map_box_pct":  (18.1, 32.9, 43.5, 20.3),   # CENTER-LOWER picnic tables
        "slide_bounds": (160825, 624338, 8946563, 4924324),
        "color":        "#7d9178",
        "bg":           "rgba(125,145,120,0.22)",
    },
    "crush_pad": {
        "label":        "Crush Pad",
        "map_box_pct":  (1.5, 2.6, 22.5, 18.2),     # TOP-LEFT covered pavilion
        "slide_bounds": (251200, 1255196, 7872407, 4777901),
        "color":        "#2c3535",
        "bg":           "rgba(44,53,53,0.22)",
    },
    "picnic": {
        "label":        "Oasis",
        "map_box_pct":  (67.5, 9.0, 27.5, 23.6),    # TOP-RIGHT barn
        "slide_bounds": (262921, 209169, 8436810, 5023965),
        "color":        "#7a6855",
        "bg":           "rgba(122,104,85,0.22)",
    },
}


def _table_map_pos(tid: str) -> tuple[float, float]:
    """Return (x_svg, y_svg) in the 2600 × 1427 SVG coordinate space."""
    zone_key = _SLIDE_FOR_TABLE.get(tid, "")
    zone     = _MAP_ZONES.get(zone_key)
    coords   = _SHAPE_COORDS.get(tid)
    if not zone or not coords:
        return (1300.0, 713.0)
    l, t, w, h = coords
    cx, cy = l + w / 2, t + h / 2
    sl, st, sr, sb = zone["slide_bounds"]
    nx = max(0.0, min(1.0, (cx - sl) / (sr - sl)))
    ny = max(0.0, min(1.0, (cy - st) / (sb - st)))
    mb = zone["map_box_pct"]
    return ((mb[0] + nx * mb[2]) / 100 * 2600,
            (mb[1] + ny * mb[3]) / 100 * 1427)


def generate_html(assignments: dict, output_path: str, event_date: str = ""):
    """Generate a branded, map-integrated interactive HTML seating chart."""

    # ── Table data ──────────────────────────────────────────────────────────
    table_data = []
    for tid in sorted(_SHAPE_COORDS.keys()):
        zone_key = _SLIDE_FOR_TABLE.get(tid, "")
        z        = _MAP_ZONES.get(zone_key, {})
        x_svg, y_svg = _table_map_pos(tid)
        asgn   = assignments.get(tid)
        cfg    = TABLE_CONFIG.get(tid, {})
        cap    = cfg.get("capacity", 4)
        r      = 28 if cap >= 8 else 22 if cap >= 6 else 17 if cap >= 4 else 13
        if asgn:
            fi        = f"{asgn['host_first'][0]}." if asgn["host_first"] else ""
            host_disp = f"{fi} {asgn['host_last']}".strip()
            host_short= asgn["host_last"]
        else:
            host_disp = None; host_short = None
        table_data.append({
            "id":tid,"disp":_display_id(tid),"zone":zone_key,
            "x":round(x_svg,1),"y":round(y_svg,1),"r":r,"cap":cap,
            "reserved":cfg.get("reserved",False),"assigned":asgn is not None,
            "host":host_disp,"host_short":host_short,
            "pax":asgn["sub_pax"] if asgn else None,
            "total":asgn["total_pax"] if asgn else None,
            "notes":(asgn["notes"] or "") if asgn else "",
            "color":z.get("color","#888"),
        })

    tables_json = json.dumps(table_data, separators=(",",":"))
    zones_json  = json.dumps(
        {k:{"label":v["label"],"color":v["color"],"bg":v["bg"]}
         for k,v in _MAP_ZONES.items()}, separators=(",",":"))

    # ── Derived stats ───────────────────────────────────────────────────────
    total_guests = sum(a["sub_pax"] for a in assignments.values())
    seen: dict = {}
    for tid,a in assignments.items():
        key = f"{a['host_last']}_{a['total_pax']}"
        if key not in seen: seen[key] = {**a,"tables":[tid]}
        else: seen[key]["tables"].append(tid)
    total_parties = len(seen)
    total_tables  = len(assignments)

    zone_counts: dict = {}
    for a in assignments.values():
        zone_counts[a["area"]] = zone_counts.get(a["area"],0) + a["sub_pax"]

    stats_extra = "".join(
        f'<div class="stat"><span class="num">{zone_counts.get(z,0)}</span>'
        f'<span class="lbl">{_MAP_ZONES[z]["label"]}</span></div>'
        for z in _MAP_ZONES if zone_counts.get(z,0)
    )

    # ── Legend ──────────────────────────────────────────────────────────────
    legend_html = ""
    for z_key,z_def in _MAP_ZONES.items():
        zt = [t for t in table_data if t["zone"]==z_key]
        legend_html += (
            f'<div class="legend-item">'
            f'<span class="swatch" style="background:{z_def["color"]}"></span>'
            f'<span class="lbl-name">{z_def["label"]}</span>'
            f'<span class="lbl-cnt">{sum(1 for t in zt if t["assigned"])}/{len(zt)}</span>'
            f'</div>'
        )

    # ── Assignments table ───────────────────────────────────────────────────
    area_lbl = {"stone_patio":"Stone Patio","lawn":"Lawn","crush_pad":"Crush Pad",
                "picnic":"Oasis","lawn_upper":"Stone Circle","lawn_main":"Lawn"}
    tbl_rows = ""
    for _,g in sorted(seen.items(), key=lambda x:(x[1]["area"],x[1]["host_last"])):
        fi  = f"{g['host_first'][0]}. " if g["host_first"] else ""
        tbl_rows += (
            f"<tr><td>{fi}{g['host_last']}</td>"
            f"<td class='c'>{g['total_pax']}</td>"
            f"<td>{area_lbl.get(g['area'],g['area'])}</td>"
            f"<td><code>{', '.join(sorted(g['tables']))}</code></td>"
            f"<td class='n'>{(g.get('notes') or '')[:90]}</td></tr>\n"
        )

    # ── Template ────────────────────────────────────────────────────────────
    subtitle = f"Group Therapy · {event_date + ' · ' if event_date else ''}5:00 – 9:00 PM"

    part_a = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Beneduce Vineyards — Seating Chart</title>
<style>
:root{{--df:#3B4443;--cm:#F0ECE6;--sage:#ABB39C;--ink:#1e2826;
  --card:#fff;--bdr:rgba(59,68,67,.14);--r:5px;
  --fh:'Optima','Palatino Linotype','Book Antiqua',Georgia,serif;
  --fb:system-ui,-apple-system,sans-serif}}
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:var(--fb);background:var(--cm);color:var(--ink);line-height:1.5}}
header{{background:var(--df);color:var(--cm);padding:18px 28px 14px;
  display:flex;align-items:flex-end;justify-content:space-between;flex-wrap:wrap;gap:10px}}
.brand{{font-family:var(--fh);font-size:1.45rem;letter-spacing:.09em;text-transform:uppercase;font-weight:400}}
.sub{{font-size:.8rem;opacity:.65;letter-spacing:.07em;margin-top:3px}}
.stats{{background:var(--df);border-top:1px solid rgba(171,179,156,.2);
  padding:8px 28px 14px;display:flex;gap:26px;flex-wrap:wrap}}
.stat{{text-align:center;color:var(--cm)}}
.stat .num{{font-family:var(--fh);font-size:1.45rem;display:block}}
.stat .lbl{{font-size:.68rem;letter-spacing:.1em;text-transform:uppercase;opacity:.6}}
.mwrap{{padding:20px 28px;max-width:1280px;margin:0 auto}}
.mbox{{position:relative;border-radius:var(--r);overflow:hidden;
  box-shadow:0 3px 18px rgba(59,68,67,.18);line-height:0;background:var(--cm)}}
#venue-map{{width:100%;display:block}}
#overlay{{position:absolute;top:0;left:0;width:100%;height:100%;pointer-events:none}}
.tm{{cursor:pointer;pointer-events:all}}
.tm circle{{transition:opacity .1s}}
.tm:hover circle{{opacity:.8}}
#no-map{{display:none;min-height:420px;align-items:center;justify-content:center;
  flex-direction:column;gap:12px;border:2px dashed var(--sage);border-radius:var(--r);
  background:var(--cm);padding:40px;text-align:center}}
#no-map.show{{display:flex}}
#no-map p{{color:var(--df);opacity:.7;font-size:.9rem}}
#no-map code{{background:rgba(59,68,67,.1);padding:2px 6px;border-radius:3px;font-size:.87em}}
.fbtn{{display:inline-block;margin-top:4px;padding:8px 22px;background:var(--df);
  color:var(--cm);border-radius:var(--r);cursor:pointer;font-size:.87rem;letter-spacing:.05em}}
.fbtn input{{display:none}}
#tip{{position:absolute;background:var(--df);color:var(--cm);padding:6px 11px;
  border-radius:var(--r);font-size:.8rem;white-space:nowrap;z-index:20;display:none;
  pointer-events:none;box-shadow:0 2px 10px rgba(0,0,0,.28)}}
#detail{{max-width:1280px;margin:0 auto;padding:0 28px 6px}}
.dcard{{background:var(--card);border:1px solid var(--bdr);border-left:4px solid var(--df);
  border-radius:var(--r);padding:14px 18px;display:flex;justify-content:space-between;
  align-items:flex-start;gap:14px;flex-wrap:wrap}}
.dname{{font-family:var(--fh);font-size:1.1rem;color:var(--df)}}
.dmeta{{font-size:.83rem;color:#666;margin-top:3px}}
.dtbls{{margin-top:7px}}
.dtbls code{{background:var(--cm);border:1px solid var(--bdr);padding:2px 7px;
  border-radius:3px;font-size:.84em;margin-right:4px}}
.dnotes{{font-size:.78rem;color:#777;font-style:italic;margin-top:5px}}
.dclose{{background:none;border:none;font-size:1rem;cursor:pointer;
  color:var(--df);opacity:.45;padding:0 3px}}
.dclose:hover{{opacity:1}}
.legend{{max-width:1280px;margin:0 auto;padding:6px 28px 18px;display:flex;gap:18px;flex-wrap:wrap}}
.legend-item{{display:flex;align-items:center;gap:6px;font-size:.8rem}}
.swatch{{width:11px;height:11px;border-radius:50%;flex-shrink:0}}
.lbl-name{{color:var(--ink)}}
.lbl-cnt{{color:var(--sage);font-size:.73em;margin-left:2px}}
.asgn{{max-width:1280px;margin:0 auto;padding:0 28px 40px}}
.sh{{font-family:var(--fh);font-size:.95rem;font-weight:400;letter-spacing:.07em;
  text-transform:uppercase;color:var(--df);margin-bottom:11px;padding-bottom:6px;
  border-bottom:1px solid var(--bdr)}}
table{{width:100%;border-collapse:collapse;font-size:.875rem}}
th{{background:var(--df);color:var(--cm);padding:9px 12px;text-align:left;
  font-family:var(--fh);font-weight:400;letter-spacing:.05em;font-size:.78rem}}
td{{padding:8px 12px;border-bottom:1px solid var(--bdr);vertical-align:top}}
tr:nth-child(even) td{{background:rgba(171,179,156,.1)}}
td.c{{text-align:center}} td.n{{color:#777;font-size:.78rem;font-style:italic}}
code{{background:rgba(59,68,67,.08);padding:1px 5px;border-radius:3px;font-size:.84em}}
hr.d{{max-width:1280px;margin:0 auto 18px;padding:0 28px;border:none;border-top:1px solid var(--bdr)}}
footer{{text-align:center;padding:14px;font-size:.72rem;color:var(--sage);letter-spacing:.06em}}
</style>
</head>
<body>
<header>
  <div><div class="brand">Beneduce Vineyards</div><div class="sub">{subtitle}</div></div>
  <div class="sub" style="opacity:.35">Seating Chart · Internal Use</div>
</header>
<div class="stats">
  <div class="stat"><span class="num">{total_guests}</span><span class="lbl">Guests</span></div>
  <div class="stat"><span class="num">{total_parties}</span><span class="lbl">Parties</span></div>
  <div class="stat"><span class="num">{total_tables}</span><span class="lbl">Tables Used</span></div>
  {stats_extra}
</div>
<div class="mwrap">
  <div class="mbox" id="mbox">
    <img id="venue-map" src="beneduce_map.png" alt="Beneduce Venue Map">
    <svg id="overlay" viewBox="0 0 2600 1427" preserveAspectRatio="xMidYMid meet"
         xmlns="http://www.w3.org/2000/svg"></svg>
    <div id="tip"></div>
  </div>
  <div id="no-map">
    <p>To display the venue map, save the Beneduce illustration as</p>
    <p><code>beneduce_map.png</code> in the same folder as this file and reload.</p>
    <p style="margin-top:4px">Or load it directly:</p>
    <label class="fbtn">Choose Image <input type="file" id="img-pick" accept="image/*"></label>
  </div>
</div>
<div id="detail"></div>
<div class="legend">{legend_html}</div>
<hr class="d">
<section class="asgn">
  <h2 class="sh">All Assignments</h2>
  <table>
    <thead><tr><th>Party</th><th>Guests</th><th>Area</th><th>Table(s)</th><th>Notes</th></tr></thead>
    <tbody>{tbl_rows}</tbody>
  </table>
</section>
<footer>Beneduce Vineyards &nbsp;·&nbsp; Seating Chart Generator</footer>
<script>
"""

    part_b = "const TABLES=" + tables_json + ";\nconst ZONES=" + zones_json + ";\n"

    part_c = r"""
const svg=document.getElementById('overlay'),tip=document.getElementById('tip'),
      det=document.getElementById('detail'),img=document.getElementById('venue-map'),
      noMap=document.getElementById('no-map'),mbox=document.getElementById('mbox');

function onLoaded(){mbox.style.display='block';noMap.classList.remove('show');renderMarkers();}
function onError(){mbox.style.display='none';noMap.classList.add('show');}
img.addEventListener('load',onLoaded); img.addEventListener('error',onError);
if(img.complete){if(img.naturalWidth>0)onLoaded();else onError();}

document.getElementById('img-pick').addEventListener('change',e=>{
  img.src=URL.createObjectURL(e.target.files[0]);
  mbox.style.display='block'; noMap.classList.remove('show');
});

const ZP={stone_patio:[1.2,27.7,16.2,22.8],lawn_upper:[20.9,17.4,25.6,22.2],
           lawn_main:[18.1,32.9,43.5,20.3],crush_pad:[1.5,2.6,22.5,18.2],picnic:[67.5,9.0,27.5,23.6]};

function renderMarkers(){
  svg.innerHTML='';
  // Zone tints
  Object.entries(ZP).forEach(([k,p])=>{
    const z=ZONES[k]; if(!z)return;
    const r=document.createElementNS('http://www.w3.org/2000/svg','rect');
    r.setAttribute('x',(p[0]/100*2600).toFixed(1)); r.setAttribute('y',(p[1]/100*1427).toFixed(1));
    r.setAttribute('width',(p[2]/100*2600).toFixed(1)); r.setAttribute('height',(p[3]/100*1427).toFixed(1));
    r.setAttribute('fill',z.bg); r.setAttribute('rx','10'); r.setAttribute('pointer-events','none');
    svg.appendChild(r);
  });
  // Table markers
  TABLES.forEach(t=>{
    const g=document.createElementNS('http://www.w3.org/2000/svg','g');
    g.classList.add('tm'); g.dataset.id=t.id;
    const ok=t.assigned&&!t.reserved, res=t.reserved;
    const fill=res?'#c8c3bc':ok?t.color:'rgba(240,236,230,0.88)';
    const stroke=res?'#a8a39c':t.color, sw=ok?'2.5':'1.5', tc=ok?'#F0ECE6':'#9aada9';
    const c=document.createElementNS('http://www.w3.org/2000/svg','circle');
    c.setAttribute('cx',t.x); c.setAttribute('cy',t.y); c.setAttribute('r',t.r);
    c.setAttribute('fill',fill); c.setAttribute('stroke',stroke); c.setAttribute('stroke-width',sw);
    const l=document.createElementNS('http://www.w3.org/2000/svg','text');
    l.setAttribute('x',t.x); l.setAttribute('y',t.y);
    l.setAttribute('text-anchor','middle'); l.setAttribute('dominant-baseline','middle');
    l.setAttribute('font-size',Math.round(t.r*.6));
    l.setAttribute('font-family','system-ui,sans-serif');
    l.setAttribute('font-weight',ok?'bold':'normal');
    l.setAttribute('fill',tc); l.setAttribute('pointer-events','none');
    l.setAttribute('letter-spacing','-0.3'); l.textContent=t.disp;
    g.appendChild(c); g.appendChild(l);
    if(ok&&t.r>=20&&t.host_short){
      const nl=document.createElementNS('http://www.w3.org/2000/svg','text');
      nl.setAttribute('x',t.x); nl.setAttribute('y',t.y+t.r+11);
      nl.setAttribute('text-anchor','middle');
      nl.setAttribute('font-size',Math.min(Math.round(t.r*.5),11));
      nl.setAttribute('font-family','system-ui,sans-serif');
      nl.setAttribute('fill',t.color); nl.setAttribute('pointer-events','none');
      nl.textContent=t.host_short.slice(0,14); g.appendChild(nl);
    }
    g.addEventListener('mouseenter',e=>showTip(t,e));
    g.addEventListener('mousemove', e=>movTip(e));
    g.addEventListener('mouseleave',hidTip);
    g.addEventListener('click',()=>showDet(t));
    svg.appendChild(g);
  });
}

function showTip(t,e){
  const z=ZONES[t.zone]||{};
  tip.innerHTML=t.assigned
    ?`<strong>${t.disp}</strong> &nbsp;·&nbsp; ${t.host} (${t.pax}) &nbsp;·&nbsp; ${z.label||t.zone}`
    :`<strong>${t.disp}</strong> &nbsp;·&nbsp; ${t.reserved?'Reserved':'Available'} &nbsp;·&nbsp; ${z.label||t.zone}`;
  tip.style.display='block'; movTip(e);
}
function movTip(e){
  const r=mbox.getBoundingClientRect();
  tip.style.left=(e.clientX-r.left+14)+'px'; tip.style.top=(e.clientY-r.top-10)+'px';
}
function hidTip(){tip.style.display='none';}

function showDet(t){
  if(!t.assigned){det.innerHTML='';return;}
  const z=ZONES[t.zone]||{};
  const tbls=[...new Set(TABLES.filter(o=>o.host_short===t.host_short&&o.assigned).map(o=>o.disp))]
    .map(d=>`<code>${d}</code>`).join(' ');
  const notes=t.notes?`<div class="dnotes">&#128203; ${t.notes.slice(0,120)}</div>`:'';
  det.innerHTML=`<div class="dcard" style="border-left-color:${t.color}">
    <div>
      <div class="dname">${t.host}</div>
      <div class="dmeta">${t.total} guests &nbsp;·&nbsp; ${z.label||t.zone}</div>
      <div class="dtbls">${tbls}</div>${notes}
    </div>
    <button class="dclose" onclick="document.getElementById('detail').innerHTML=''">&#10005;</button>
  </div>`;
}
</script>
</body>
</html>"""

    html = part_a + part_b + part_c
    Path(output_path).write_text(html, encoding="utf-8")
    print(f"  ✓ HTML saved  → {output_path}")

# ─── MAIN ────────────────────────────────────────────────────────────────────

def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    csv_path  = sys.argv[1]
    pptx_path = sys.argv[2]
    out_name  = sys.argv[3] if len(sys.argv) > 3 else "seating_chart_output"

    out_pptx  = str(Path(out_name).with_suffix(".pptx"))
    out_html  = str(Path(out_name).with_suffix(".html"))

    # Extract date from CSV filename for labeling (e.g. 06-13-2026)
    date_match = re.search(r"(\d{2}-\d{2}-\d{4})", Path(csv_path).name)
    event_date = date_match.group(1) if date_match else ""

    print(f"\n── Parsing manifest: {csv_path}")
    reservations = parse_csv(csv_path)
    print(f"   {len(reservations)} reservations loaded")

    print("── Building groups …")
    groups = build_groups(reservations)
    print(f"   {len(groups)} seating groups")

    print("── Assigning tables …")
    assignments = assign_tables(groups)
    print(f"   {len(assignments)} tables assigned")
    total_seated = sum(a["sub_pax"] for a in assignments.values())
    print(f"   {total_seated} guests seated")

    print("── Updating PPTX …")
    update_pptx(pptx_path, out_pptx, assignments)

    print("── Generating HTML …")
    generate_html(assignments, out_html, event_date)

    # Print summary
    print("\n── Assignment summary:")
    area_display = {"stone_patio": "Stone Patio", "lawn": "Lawn",
                    "crush_pad": "Crush Pad", "picnic": "Picnic"}
    seen = {}
    for tid, a in assignments.items():
        key = f"{a['host_last']}_{a['total_pax']}"
        if key not in seen:
            seen[key] = {**a, "tables": [tid]}
        else:
            seen[key]["tables"].append(tid)
    for k, g in sorted(seen.items(), key=lambda x: x[1]["area"]):
        fi = f"{g['host_first'][0]}. " if g["host_first"] else ""
        tables_str = ", ".join(sorted(g["tables"]))
        area_str   = area_display.get(g["area"], g["area"])
        print(f"   {fi}{g['host_last']:20s}  {g['total_pax']:3d} guests  [{area_str}]  → {tables_str}")


if __name__ == "__main__":
    main()
