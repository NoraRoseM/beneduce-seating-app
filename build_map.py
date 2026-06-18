"""
Beneduce Vineyards — Group Therapy Seating Chart
Multi-panel HTML: each zone is a 16:9 SVG panel matching the PPTX slide layout exactly.

Brand palette (from Branding Guidelines PDF):
  Dark Forest  #3B4443   R59  G68  B67
  Local Milk   #F0ECE6   R240 G236 B230
  Sage         #ABB39C   R171 G179 B156

Primary font: Optima / Palatino Linotype / Georgia (serif stack)

Each slide: 9144000 × 5143500 EMU  →  SVG panel: 960 × 540 px (16:9 exact)
Table positions map 1:1 from PPTX EMU coords — no normalization, no zone bounds.
"""
import json, sys, math
from pathlib import Path

sys.path.insert(0, '/sessions/optimistic-nifty-franklin/mnt/outputs')
from seating_chart import (parse_csv, build_groups, assign_tables,
                            _display_id, _SHAPE_COORDS, TABLE_CONFIG)

# ── Slide / panel dimensions ──────────────────────────────────────────────────
SLIDE_W = 9144000   # EMU (10 inches)
SLIDE_H = 5143500   # EMU (5.625 inches)
PW, PH  = 960, 540  # SVG pixels per panel

def ex(emu_x): return round(emu_x / SLIDE_W * PW, 1)
def ey(emu_y): return round(emu_y / SLIDE_H * PH, 1)
def ecx(left, w): return ex(left + w // 2)
def ecy(top, h):  return ey(top  + h // 2)

# ── Brand colours ─────────────────────────────────────────────────────────────
DF  = "#3B4443"   # Dark Forest
CM  = "#F0ECE6"   # Local Milk (background)
SG  = "#ABB39C"   # Sage
FH  = "Optima,'Palatino Linotype','Book Antiqua',Georgia,serif"

# ── Zone definitions ──────────────────────────────────────────────────────────
ZONES = {
    "shade_cloth": {
        "label": "Shade Cloth", "slide": 1,
        "color": DF, "bg": "rgba(59,68,67,0.07)",
        "pref":  "Stone Patio Seating",
        "desc":  "SC1–SC16 · shade-cloth canopy · adjacent to Stage",
    },
    "umbrella": {
        "label": "Large Umbrellas", "slide": 2,
        "color": "#3d5c5c", "bg": "rgba(61,92,92,0.07)",
        "pref":  "Lawn / Overflow",
        "desc":  "NU & SU tables · large individual umbrellas",
    },
    "lawn": {
        "label": "Lawn", "slide": 3,
        "color": "#4a7c42", "bg": "rgba(74,124,66,0.07)",
        "pref":  "Lawn Seating",
        "desc":  "L0–L43 · red-umbrella cluster & picnic tables",
    },
    "stone_patio": {
        "label": "Stone Patio", "slide": 4,
        "color": "#7a6855", "bg": "rgba(122,104,85,0.08)",
        "pref":  "Stone Patio Seating",
        "desc":  "P1–P24 · starburst stone patio · fire pit",
    },
    "crush_pad": {
        "label": "Crush Pad", "slide": 5,
        "color": "#2c3535", "bg": "rgba(44,53,53,0.07)",
        "pref":  "Crush Pad Seating",
        "desc":  "CP1–CP22 · adjacent to Tasting Room",
    },
}

# ── Table → zone mapping ──────────────────────────────────────────────────────
TABLE_ZONE = {
    **{f"SC{i}":  "shade_cloth"  for i in range(1, 17)},
    **{f"NU{i}":  "umbrella"     for i in range(10, 20)},
    **{f"SU{i}":  "umbrella"     for i in range(0, 10)},
    **{f"L{i}":   "umbrella"     for i in [50,51,52,53,54,55,56,57,58,59,60,61]},
    **{f"L{i}":   "lawn"         for i in (list(range(0,11)) + list(range(11,18)) +
                                            list(range(20,27)) + list(range(30,37)) +
                                            list(range(40,44)))},
    **{f"P{i}":   "stone_patio"  for i in range(1, 25)},
    **{f"CP{i}":  "crush_pad"    for i in list(range(1,9)) + list(range(11,23))},
}


# ── Table positions: direct EMU → px mapping ──────────────────────────────────
def table_pos(tid):
    coords = _SHAPE_COORDS.get(tid)
    if not coords:
        return PW / 2, PH / 2
    l, t, w, h = coords
    return ecx(l, w), ecy(t, h)


def table_r(tid):
    """Circle radius from PPTX shape area (geometric mean), capped."""
    coords = _SHAPE_COORDS.get(tid)
    if not coords:
        return 12
    _, _, w, h = coords
    w_in = w / 914400
    h_in = h / 914400
    raw = math.sqrt(w_in * h_in) / 10 * PW * 0.38
    return max(8, min(20, round(raw)))


# ── Zone background SVG ───────────────────────────────────────────────────────

def _tree(tx, ty, col, scale=1.0):
    """Minimal tree sketch. Returns list of SVG strings."""
    s = scale
    out = []
    # trunk
    out.append(f'<rect x="{tx-int(3*s)}" y="{ty}" width="{int(6*s)}" height="{int(18*s)}" '
               f'rx="2" fill="{col}" opacity="0.20"/>')
    # canopy: 3 ellipse layers
    for oy, rx, ry, op in [(-int(10*s), int(18*s), int(13*s), 0.12),
                             (-int(20*s), int(14*s), int(10*s), 0.14),
                             (-int(28*s), int(9*s),  int(7*s),  0.16)]:
        out.append(f'<ellipse cx="{tx}" cy="{ty+oy}" rx="{rx}" ry="{ry}" '
                   f'fill="{col}" opacity="{op:.2f}"/>')
    return out


def _umbrella_icon(ucx, ucy, col, ur=32):
    """Large umbrella illustration. Returns SVG strings."""
    out = []
    # Canopy arc
    out.append(f'<path d="M{ucx-ur},{ucy} A{ur},{ur} 0 0,1 {ucx+ur},{ucy}" '
               f'fill="{col}28" stroke="{col}" stroke-width="2"/>')
    # Ribs
    for ang in (-65, -35, 0, 35, 65):
        rad = math.radians(ang)
        tip_x = ucx + ur * math.sin(rad)
        tip_y = ucy - ur * math.cos(rad) + ur
        out.append(f'<line x1="{ucx:.0f}" y1="{ucy+3:.0f}" '
                   f'x2="{tip_x:.0f}" y2="{tip_y:.0f}" '
                   f'stroke="{col}" stroke-width="0.9" opacity="0.45"/>')
    # Pole
    out.append(f'<line x1="{ucx}" y1="{ucy}" x2="{ucx}" y2="{ucy+ur+14}" '
               f'stroke="{col}" stroke-width="2"/>')
    # Base
    out.append(f'<line x1="{ucx-10}" y1="{ucy+ur+14}" x2="{ucx+10}" y2="{ucy+ur+14}" '
               f'stroke="{col}" stroke-width="2"/>')
    return out


def _fire_pit(cx, cy, col, scale=1.0):
    """Stone fire pit: outer ring, stones, flame. Returns SVG strings."""
    s = scale
    out = []
    # Starburst rays
    for adeg in range(0, 360, 18):
        ang = math.radians(adeg)
        r_out = int(180 * s)
        out.append(f'<line x1="{cx}" y1="{cy}" '
                   f'x2="{cx+r_out*math.cos(ang):.0f}" y2="{cy+r_out*math.sin(ang):.0f}" '
                   f'stroke="{col}" stroke-width="0.9" opacity="0.09"/>')
    # Concentric stone rings
    for rr, op in [(int(120*s), 0.07), (int(85*s), 0.09), (int(55*s), 0.11)]:
        out.append(f'<circle cx="{cx}" cy="{cy}" r="{rr}" '
                   f'fill="none" stroke="{col}" stroke-width="1" opacity="{op}"/>')
    # Outer fire-ring (stone circle)
    r26 = int(26 * s)
    r13 = int(13 * s)
    fs  = max(9, int(15 * s))
    out.append(f'<circle cx="{cx}" cy="{cy}" r="{r26}" '
               f'fill="rgba(122,104,85,0.14)" stroke="#7a6855" stroke-width="2.5" opacity="0.65"/>')
    # Inner ember
    out.append(f'<circle cx="{cx}" cy="{cy}" r="{r13}" '
               f'fill="rgba(200,90,30,0.18)" stroke="#c85a1e" stroke-width="1.5" opacity="0.7"/>')
    # Flame emoji
    out.append(f'<text x="{cx}" y="{cy+int(5*s)}" text-anchor="middle" '
               f'font-size="{fs}" pointer-events="none" opacity="0.65">🔥</text>')
    return out


def _stage(sx, sy, col="#2d6e8e"):
    """Stage with curtains and mic. Returns SVG strings."""
    out = []
    # Platform box
    out.append(f'<rect x="{sx-72}" y="{sy-50}" width="144" height="100" rx="5" '
               f'fill="rgba(45,110,142,0.09)" stroke="{col}" stroke-width="2"/>')
    # Left curtain
    out.append(f'<path d="M{sx-72},{sy-50} L{sx-72},{sy+50} L{sx-42},{sy+10} Z" '
               f'fill="rgba(45,110,142,0.18)" stroke="{col}" stroke-width="1.2"/>')
    # Right curtain
    out.append(f'<path d="M{sx+72},{sy-50} L{sx+72},{sy+50} L{sx+42},{sy+10} Z" '
               f'fill="rgba(45,110,142,0.18)" stroke="{col}" stroke-width="1.2"/>')
    # Apron edge
    out.append(f'<line x1="{sx-72}" y1="{sy+38}" x2="{sx+72}" y2="{sy+38}" '
               f'stroke="{col}" stroke-width="1" opacity="0.4"/>')
    # Mic stand
    out.append(f'<line x1="{sx-10}" y1="{sy+37}" x2="{sx-10}" y2="{sy+4}" '
               f'stroke="{col}" stroke-width="2"/>')
    out.append(f'<ellipse cx="{sx-10}" cy="{sy+1}" rx="6" ry="8" '
               f'fill="rgba(45,110,142,0.30)" stroke="{col}" stroke-width="1.5"/>')
    # Monitor wedge
    out.append(f'<path d="M{sx+22},{sy+37} L{sx+46},{sy+26} L{sx+46},{sy+37} Z" '
               f'fill="rgba(45,110,142,0.22)" stroke="{col}" stroke-width="1"/>')
    # STAGE label
    out.append(f'<text x="{sx}" y="{sy+65}" text-anchor="middle" '
               f'font-family="{FH}" font-size="11" font-weight="bold" '
               f'fill="{col}" letter-spacing="2.5" pointer-events="none">STAGE</text>')
    return out


def zone_bg(zk):
    """Build the static background SVG for a zone panel."""
    z = ZONES[zk]
    col = z["color"]
    bg  = z["bg"]
    p   = []

    # Background
    p.append(f'<rect x="0" y="0" width="{PW}" height="{PH}" fill="{CM}"/>')

    # Subtle diagonal vine texture
    p.append('<g opacity="0.055">')
    for i in range(-30, 70):
        y1 = i * 17
        y2 = y1 + int(PW * 0.12)
        p.append(f'  <line x1="0" y1="{y1}" x2="{PW}" y2="{y2}" '
                 f'stroke="{SG}" stroke-width="0.9"/>')
    p.append('</g>')

    # Zone tint
    p.append(f'<rect x="0" y="0" width="{PW}" height="{PH}" fill="{bg}"/>')

    # Inner border
    p.append(f'<rect x="4" y="4" width="{PW-8}" height="{PH-8}" fill="none" '
             f'stroke="{col}" stroke-width="1.2" rx="5" opacity="0.30"/>')

    # ── Zone-specific decorations ─────────────────────────────────────────────

    if zk == "shade_cloth":
        # Stage at bottom-left (tables start at x≈2.17" → ex=208px; stage uses left gutter)
        sx, sy = 94, 420
        p.extend(_stage(sx, sy))
        # Canopy drape along top
        for xi in range(0, PW + 28, 28):
            p.append(f'<path d="M{xi},8 Q{xi+14},22 {xi+28},8" '
                     f'fill="none" stroke="{col}" stroke-width="1.8" opacity="0.22"/>')
        # Label: "STAGE" area header at top-left gutter
        p.append(f'<text x="94" y="22" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9" letter-spacing="2.5" '
                 f'fill="{col}" opacity="0.45">STAGE AREA</text>')

    elif zk == "umbrella":
        col2 = z["color"]
        # NU cluster center: left half; SU cluster center: right half
        nu_cx, nu_cy = ex(3_000_000), ey(2_200_000)  # ~3.3", 2.4" → 309, 239
        su_cx, su_cy = ex(7_500_000), ey(2_400_000)  # ~8.2", 2.6" → 787, 252
        p.extend(_umbrella_icon(nu_cx, nu_cy, col2, ur=38))
        p.extend(_umbrella_icon(su_cx, su_cy, col2, ur=38))
        # Divider between clusters
        mid_x = ex(5_600_000)  # ≈5.6" → 589px
        p.append(f'<line x1="{mid_x}" y1="24" x2="{mid_x}" y2="{PH-24}" '
                 f'stroke="{col2}" stroke-width="1.2" stroke-dasharray="5,5" opacity="0.22"/>')
        # Cluster labels
        p.append(f'<text x="{nu_cx:.0f}" y="20" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9" letter-spacing="2" '
                 f'fill="{col2}" opacity="0.50">N. UMBRELLA</text>')
        p.append(f'<text x="{su_cx:.0f}" y="20" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9" letter-spacing="2" '
                 f'fill="{col2}" opacity="0.50">S. UMBRELLA</text>')
        # Trees: green squiggle circles per PPTX — one on each cluster side
        p.extend(_tree(160, 68, "#4a7c42", scale=1.05))
        p.extend(_tree(820, 68, "#4a7c42", scale=1.05))
        # Fire pit with flame between clusters at bottom
        p.extend(_fire_pit(int(mid_x), 430, col2, scale=0.65))

    elif zk == "lawn":
        col2 = z["color"]
        # ── Stage outline left of L36 (ex≈63,ey≈147) and L26 (ex≈58,ey≈307) ──
        # Stage box x=4..72 (left gutter), vertically spanning L36–L26 midpoint
        p.append(f'<rect x="4" y="165" width="68" height="125" rx="4" '
                 f'fill="rgba(45,110,142,0.07)" stroke="#2d6e8e" stroke-width="1.8" '
                 f'stroke-dasharray="5,3"/>')
        # Mini curtain hints
        p.append(f'<path d="M4,165 L4,290 L24,255 Z" '
                 f'fill="rgba(45,110,142,0.13)" stroke="#2d6e8e" stroke-width="0.9"/>')
        p.append(f'<path d="M72,165 L72,290 L52,255 Z" '
                 f'fill="rgba(45,110,142,0.13)" stroke="#2d6e8e" stroke-width="0.9"/>')
        p.append(f'<text x="38" y="232" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9" font-weight="bold" '
                 f'fill="#2d6e8e" letter-spacing="2" pointer-events="none">STAGE</text>')
        # ── Trees (PPTX positions — perimeter / away from table clusters) ──
        for tx, ty, sc in [(PW//2-50, 44, 1.0), (PW//2+120, 44, 0.95),
                           (220, PH-62, 1.1), (500, PH-62, 1.0), (740, PH-62, 0.9)]:
            p.extend(_tree(tx, ty, col2, scale=sc))
        # ── Fire pits (two, per PPTX) ──
        p.extend(_fire_pit(270, 265, col2, scale=0.55))
        p.extend(_fire_pit(680, 265, col2, scale=0.55))
        # ── Stone patio reference outline at far right (between L30 ey≈145 and L20 ey≈300) ──
        p.append(f'<rect x="882" y="128" width="72" height="190" rx="6" '
                 f'fill="rgba(122,104,85,0.06)" stroke="#7a6855" stroke-width="1.4" '
                 f'stroke-dasharray="6,4"/>')
        p.append(f'<text x="918" y="120" text-anchor="middle" '
                 f'font-family="{FH}" font-size="7.5" fill="#7a6855" '
                 f'letter-spacing="1" opacity="0.70">STONE</text>')
        p.append(f'<text x="918" y="131" text-anchor="middle" '
                 f'font-family="{FH}" font-size="7.5" fill="#7a6855" '
                 f'letter-spacing="1" opacity="0.70">PATIO →</text>')

    elif zk == "stone_patio":
        col2 = z["color"]
        # Fire pit / central stone circle centred on table cluster
        fp_cx = ex(3_870_000)   # 407
        fp_cy = ey(2_220_000)   # 233
        p.extend(_fire_pit(fp_cx, fp_cy, col2))
        # HOST marker
        hx = ecx(int(3.26 * 914400), int(0.76 * 914400))
        hy = ecy(int(5.02 * 914400), int(0.56 * 914400))
        p.append(f'<circle cx="{hx}" cy="{hy}" r="20" '
                 f'fill="rgba(106,168,79,0.22)" stroke="#6AA84F" stroke-width="2.2"/>')
        p.append(f'<text x="{hx}" y="{hy+4}" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9" font-weight="bold" '
                 f'fill="#6AA84F" letter-spacing="1.5" pointer-events="none">HOST</text>')
        # Small trees at corners
        for tx, ty in [(28, 35), (PW-28, 35), (28, PH-55), (PW-28, PH-55)]:
            p.extend(_tree(tx, ty, col2, scale=0.75))
        # ── Orientation outlines: Lawn (left), Tropical Oasis (bottom-left), Driveway (bottom-center) ──
        # Lawn — tall strip on left edge
        p.append(f'<rect x="4" y="70" width="88" height="380" rx="5" '
                 f'fill="rgba(74,124,66,0.05)" stroke="#4a7c42" stroke-width="1.3" '
                 f'stroke-dasharray="7,4" opacity="0.60"/>')
        p.append(f'<text x="48" y="63" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9" letter-spacing="2" '
                 f'fill="#4a7c42" opacity="0.70">LAWN</text>')
        # Tropical Oasis — bottom-left
        p.append(f'<rect x="4" y="456" width="192" height="74" rx="5" '
                 f'fill="rgba(74,124,66,0.07)" stroke="#4a7c42" stroke-width="1.2" '
                 f'stroke-dasharray="5,4" opacity="0.55"/>')
        p.append(f'<text x="100" y="499" text-anchor="middle" '
                 f'font-family="{FH}" font-size="8.5" letter-spacing="1.5" '
                 f'fill="#4a7c42" opacity="0.65">TROPICAL OASIS</text>')
        # Driveway — bottom-center (between Oasis and Stone Patio)
        p.append(f'<rect x="200" y="456" width="160" height="74" rx="4" '
                 f'fill="rgba(122,104,85,0.05)" stroke="#7a6855" stroke-width="1.1" '
                 f'stroke-dasharray="5,4" opacity="0.50"/>')
        p.append(f'<text x="280" y="499" text-anchor="middle" '
                 f'font-family="{FH}" font-size="8.5" letter-spacing="1.5" '
                 f'fill="#7a6855" opacity="0.60">DRIVEWAY</text>')

    elif zk == "crush_pad":
        col2 = z["color"]
        # Concrete grid texture
        for xi in range(60, PW, 80):
            p.append(f'<line x1="{xi}" y1="16" x2="{xi}" y2="{PH-16}" '
                     f'stroke="{col2}" stroke-width="0.7" opacity="0.08"/>')
        for yi in range(60, PH, 55):
            p.append(f'<line x1="16" y1="{yi}" x2="{PW-16}" y2="{yi}" '
                     f'stroke="{col2}" stroke-width="0.7" opacity="0.08"/>')
        # Tasting Room hint – left edge bar
        p.append(f'<rect x="3" y="{PH//2-65}" width="20" height="130" rx="3" '
                 f'fill="{col2}18" stroke="{col2}" stroke-width="1.5" opacity="0.55"/>')
        p.append(f'<text x="13" y="{PH//2+4}" text-anchor="middle" '
                 f'transform="rotate(-90,13,{PH//2})" '
                 f'font-family="{FH}" font-size="8.5" letter-spacing="1.5" '
                 f'fill="{col2}" opacity="0.55">TASTING ROOM</text>')
        # ── Lawn orientation — top edge strip ──
        p.append(f'<rect x="4" y="4" width="{PW-8}" height="46" rx="4" '
                 f'fill="rgba(74,124,66,0.06)" stroke="#4a7c42" stroke-width="1.3" '
                 f'stroke-dasharray="6,4" opacity="0.60"/>')
        p.append(f'<text x="{PW//2}" y="32" text-anchor="middle" '
                 f'font-family="{FH}" font-size="9.5" letter-spacing="2.5" '
                 f'fill="#4a7c42" opacity="0.70">↑ LAWN</text>')

    # Watermark
    p.append(f'<text x="{PW//2}" y="{PH//2+18}" text-anchor="middle" '
             f'font-family="{FH}" font-size="80" fill="{col}" opacity="0.025" '
             f'letter-spacing="8" transform="rotate(-8,{PW//2},{PH//2})" '
             f'pointer-events="none">BENEDUCE</text>')

    return "\n".join(p)


# ── Table data for JS ─────────────────────────────────────────────────────────

def build_table_data(assignments):
    # Pre-pass: map each party (host_last) → list of (tid, sub_pax) so we can
    # detect multi-table parties and compute per-table extra-chair needs.
    party_tables: dict[str, list[tuple[str, int]]] = {}
    for tid, asgn in assignments.items():
        key = asgn["host_last"]
        party_tables.setdefault(key, []).append((tid, asgn["sub_pax"]))

    rows = []
    for tid in sorted(_SHAPE_COORDS.keys()):
        zk   = TABLE_ZONE.get(tid, "")
        zone = ZONES.get(zk, {})
        x, y = table_pos(tid)
        r    = table_r(tid)
        asgn = assignments.get(tid)
        cfg  = TABLE_CONFIG.get(tid, {})
        cap  = cfg.get("capacity", 4)

        extra_chairs = 0
        is_multi     = False
        is_overflow  = False   # smallest-allocation table in a multi-table party

        if asgn:
            fi = f"{asgn['host_first'][0]}." if asgn["host_first"] else ""
            host_disp  = f"{fi} {asgn['host_last']}".strip()
            host_short = asgn["host_last"]

            # Extra chairs = how many seats beyond the table's standard capacity
            extra_chairs = max(0, asgn["sub_pax"] - cap)

            # Multi-table detection
            siblings = party_tables.get(host_short, [])
            if len(siblings) > 1:
                is_multi = True
                # The overflow table is the one with the smallest sub_pax
                min_pax = min(p for _, p in siblings)
                is_overflow = (asgn["sub_pax"] == min_pax and
                               asgn["sub_pax"] < cap)
        else:
            host_disp = host_short = None

        rows.append({
            "id": tid, "disp": _display_id(tid), "zone": zk,
            "x": x, "y": y, "r": r, "cap": cap,
            "reserved":     cfg.get("reserved", False),
            "assigned":     asgn is not None,
            "host":         host_disp,
            "host_short":   host_short,
            "pax":          asgn["sub_pax"]   if asgn else None,
            "total":        asgn["total_pax"] if asgn else None,
            "notes":        (asgn["notes"] or "") if asgn else "",
            "color":        zone.get("color", "#888"),
            "extra_chairs": extra_chairs,
            "is_multi":     is_multi,
            "is_overflow":  is_overflow,
        })
    return rows


# ── HTML builder ──────────────────────────────────────────────────────────────

def build_html(assignments, event_date=""):
    td   = build_table_data(assignments)
    tj   = json.dumps(td, separators=(",", ":"))
    zj   = json.dumps(
        {k: {"label": v["label"], "color": v["color"],
             "desc": v["desc"], "pref": v["pref"]}
         for k, v in ZONES.items()},
        separators=(",", ":"))

    total_guests = sum(a["sub_pax"] for a in assignments.values())

    # Collapse multi-table parties
    seen: dict = {}
    for tid, a in assignments.items():
        k = f"{a['host_last']}_{a['total_pax']}"
        if k not in seen:
            seen[k] = {**a, "tables": [tid]}
        else:
            seen[k]["tables"].append(tid)

    lookup_data = sorted([
        {"name":   (f"{g['host_first'][0]}. " if g["host_first"] else "") + g["host_last"],
         "pax":    g["total_pax"],
         "tables": ", ".join(sorted(g["tables"])),
         "zone":   ZONES.get(TABLE_ZONE.get(g["tables"][0], ""), {}).get("label", "")}
        for _, g in seen.items()
    ], key=lambda x: x["name"].lower())
    lookup_json = json.dumps(lookup_data, separators=(",", ":"))

    # Build static zone SVGs
    zone_svgs = {zk: zone_bg(zk) for zk in ZONES}

    # Zone panel HTML
    def zone_panel(zk):
        z   = ZONES[zk]
        col = z["color"]
        lbl = z["label"].upper()
        return f"""
  <div class="zone-panel" id="wrap-{zk}">
    <div class="zone-hdr" style="background:{col}">
      <span class="zone-name">{lbl}</span>
      <span class="zone-desc-hdr">{z['desc']}</span>
    </div>
    <div class="svg-box">
      <svg class="zone-svg" id="zone-{zk}" viewBox="0 0 {PW} {PH}"
           xmlns="http://www.w3.org/2000/svg">
{zone_svgs[zk]}
        <g id="markers-{zk}"></g>
      </svg>
    </div>
  </div>"""

    panels_html = "".join(zone_panel(zk) for zk in ZONES)

    # Assignments table rows — include per-table chair-setup column
    area_lbl = {k: v["label"] for k, v in ZONES.items()}
    tbl_rows = ""
    for _, g in sorted(seen.items(), key=lambda x: (x[1]["area"], x[1]["host_last"])):
        fi = f"{g['host_first'][0]}. " if g["host_first"] else ""

        # Build per-table chair-setup badges
        setup_parts = []
        for tid in sorted(g["tables"]):
            cfg = TABLE_CONFIG.get(tid, {})
            cap = cfg.get("capacity", 4)
            # sub_pax for this specific table
            sub = assignments[tid]["sub_pax"]
            extra = max(0, sub - cap)
            badge = f"<code title='{tid}'>{tid}&nbsp;{sub}/{cap}"
            if extra > 0:
                badge += f"&nbsp;<span class='xtra'>+{extra}&nbsp;chair{'s' if extra>1 else ''}</span>"
            badge += "</code>"
            setup_parts.append(badge)
        setup_html = " ".join(setup_parts)

        # Multi-table callout
        multi_note = ""
        if len(g["tables"]) > 1:
            multi_note = f"<span class='multi-flag'>⤢ {len(g['tables'])} tables</span> "

        tbl_rows += (
            f"<tr><td>{fi}{g['host_last']}</td>"
            f"<td class='c'>{g['total_pax']}</td>"
            f"<td>{area_lbl.get(g['area'], g['area'])}</td>"
            f"<td>{multi_note}{setup_html}</td>"
            f"<td class='n'>{(g.get('notes') or '')[:80]}</td></tr>\n"
        )

    subtitle = (f"Group Therapy · {event_date + ' · ' if event_date else ''}"
                f"5:00–9:00 PM · {total_guests} Guests")
    legend_items = "".join(
        f'<div class="li"><span class="sw" style="background:{v["color"]}"></span>{v["label"]}</div>'
        for v in ZONES.values()
    )

    guide_cards = "".join(
        f'<div class="gcard" style="color:{v["color"]}">'
        f'<div class="pref">Preference: {v["pref"]}</div>'
        f'<div class="dest">→ Send to <strong>{v["label"]}</strong> — {v["desc"]}</div>'
        f'</div>'
        for v in ZONES.values()
    )

    part_a = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Beneduce Vineyards — Seating Chart · {event_date}</title>
<style>
:root{{
  --df:{DF};--cm:{CM};--sage:{SG};--ink:#1e2826;
  --bdr:rgba(59,68,67,.13);--r:5px;
  --fh:'{FH}';
  --fb:system-ui,-apple-system,sans-serif;
}}
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:var(--fb);background:var(--cm);color:var(--ink)}}
header{{background:var(--df);color:var(--cm);padding:16px 24px 12px;
  display:flex;align-items:flex-end;justify-content:space-between;
  flex-wrap:wrap;gap:10px}}
.brand{{font-family:var(--fh);font-size:1.45rem;letter-spacing:.09em;text-transform:uppercase}}
.sub{{font-size:.78rem;opacity:.60;letter-spacing:.07em;margin-top:3px}}
.guide{{background:#fff;border-bottom:2px solid var(--sage);padding:14px 24px}}
.guide-title{{font-family:var(--fh);font-size:.80rem;letter-spacing:.12em;
  text-transform:uppercase;color:var(--df);margin-bottom:10px;opacity:.70}}
.guide-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:8px;margin-bottom:10px}}
.gcard{{background:var(--cm);border:1px solid var(--bdr);border-left:3px solid currentColor;
  border-radius:var(--r);padding:9px 12px}}
.gcard .pref{{font-size:.78rem;font-weight:600;color:var(--ink)}}
.gcard .dest{{font-size:.78rem;color:#555;margin-top:2px}}
.search-bar{{background:var(--cm);border-bottom:1px solid var(--bdr);
  padding:9px 24px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}}
.search-bar label{{font-family:var(--fh);font-size:.76rem;letter-spacing:.09em;
  text-transform:uppercase;color:var(--df);opacity:.7;white-space:nowrap}}
#search{{border:1.5px solid var(--sage);border-radius:20px;padding:6px 14px;
  font-size:.87rem;width:240px;background:#fff;outline:none;color:var(--ink)}}
#search:focus{{border-color:var(--df)}}
#s-result{{font-size:.81rem;color:var(--df);line-height:1.6;flex:1}}
.zones-wrap{{max-width:1000px;margin:0 auto;padding:14px 20px 6px}}
.zone-panel{{border-radius:10px;overflow:hidden;
  box-shadow:0 3px 22px rgba(59,68,67,.18);margin-bottom:20px}}
.zone-hdr{{padding:9px 18px;display:flex;align-items:baseline;gap:14px}}
.zone-name{{font-family:var(--fh);font-size:1.05rem;font-weight:400;
  letter-spacing:.12em;text-transform:uppercase;color:{CM};flex-shrink:0}}
.zone-desc-hdr{{font-size:.72rem;opacity:.58;color:{CM};line-height:1.4}}
.svg-box{{position:relative;line-height:0;background:{CM}}}
.zone-svg{{width:100%;display:block}}
.tm{{cursor:pointer}}
.tm:hover .tcirc{{opacity:.74}}
#tip{{position:fixed;background:var(--df);color:var(--cm);padding:8px 13px;
  border-radius:var(--r);font-size:.79rem;z-index:99;display:none;
  pointer-events:none;box-shadow:0 3px 14px rgba(0,0,0,.28);
  max-width:320px;line-height:1.45}}
#det{{max-width:1000px;margin:0 auto;padding:4px 20px 8px}}
.dcard{{background:#fff;border:1px solid var(--bdr);border-left:4px solid var(--df);
  border-radius:var(--r);padding:13px 18px;display:flex;
  justify-content:space-between;align-items:flex-start;gap:14px;flex-wrap:wrap}}
.dname{{font-family:var(--fh);font-size:1.1rem;color:var(--df)}}
.dmeta{{font-size:.81rem;color:#666;margin-top:3px}}
.dtbls{{margin-top:7px}}
.dtbls code{{background:var(--cm);border:1px solid var(--bdr);
  padding:2px 7px;border-radius:3px;font-size:.83em;margin-right:4px}}
.dnotes{{font-size:.76rem;color:#777;font-style:italic;margin-top:5px}}
.dclose{{background:none;border:none;font-size:1rem;cursor:pointer;
  color:var(--df);opacity:.4;padding:0 4px}}
.dclose:hover{{opacity:1}}
.legend{{max-width:1000px;margin:0 auto;padding:6px 20px 14px;
  display:flex;gap:14px;flex-wrap:wrap;align-items:center}}
.li{{display:flex;align-items:center;gap:5px;font-size:.78rem;white-space:nowrap}}
.sw{{width:11px;height:11px;border-radius:50%;flex-shrink:0}}
.hint{{margin-left:auto;font-size:.74rem;color:var(--sage);font-style:italic}}
.asgn{{max-width:1000px;margin:0 auto;padding:0 20px 40px}}
.sh{{font-family:var(--fh);font-size:.87rem;font-weight:400;letter-spacing:.09em;
  text-transform:uppercase;color:var(--df);margin-bottom:10px;padding-bottom:6px;
  border-bottom:1px solid var(--bdr)}}
table{{width:100%;border-collapse:collapse;font-size:.86rem}}
th{{background:var(--df);color:var(--cm);padding:9px 12px;text-align:left;
  font-family:var(--fh);font-weight:400;letter-spacing:.05em;font-size:.76rem}}
td{{padding:8px 12px;border-bottom:1px solid var(--bdr);vertical-align:top}}
tr:nth-child(even) td{{background:rgba(171,179,156,.09)}}
td.c{{text-align:center}} td.n{{color:#777;font-size:.76rem;font-style:italic}}
code{{background:rgba(59,68,67,.08);padding:1px 5px;border-radius:3px;font-size:.83em}}
.xtra{{color:#b85c00;font-weight:600}}
.multi-flag{{display:inline-block;background:rgba(122,104,85,.14);color:#7a5830;
  border:1px solid rgba(122,104,85,.30);border-radius:3px;padding:0 5px;
  font-size:.73rem;font-weight:600;letter-spacing:.03em;margin-right:4px;vertical-align:middle}}
.overflow-badge{{display:inline-block;background:rgba(184,92,0,.12);color:#b85c00;
  border:1px solid rgba(184,92,0,.28);border-radius:3px;padding:0 5px;
  font-size:.72rem;font-weight:600;letter-spacing:.03em}}
hr.d{{max-width:1000px;margin:0 auto 14px;padding:0 20px;border:none;border-top:1px solid var(--bdr)}}
footer{{text-align:center;padding:14px;font-size:.71rem;color:var(--sage);letter-spacing:.06em}}
</style>
</head>
<body>
<header>
  <div><div class="brand">Beneduce Vineyards</div><div class="sub">{subtitle}</div></div>
  <div class="sub" style="opacity:.30">Staff Seating Chart — Do Not Distribute</div>
</header>

<div class="guide">
  <div class="guide-title">&#9654;&nbsp; Staff Guide — How to Direct Guests</div>
  <div class="guide-grid">{guide_cards}</div>
  <div style="font-size:.73rem;color:#666;font-style:italic;border-top:1px solid var(--bdr);padding-top:8px;line-height:1.5">
    &#9432;&nbsp;<strong>All tables pre-assigned.</strong>
    Hover a table to see party name · Click for full details · Search by last name above.
    Large groups span adjacent tables (same last name on multiple circles).
  </div>
</div>

<div class="search-bar">
  <label for="search">&#128269; Find a guest:</label>
  <input id="search" type="text" placeholder="Type last name…" autocomplete="off" spellcheck="false">
  <div id="s-result"></div>
</div>

<div class="zones-wrap">
{panels_html}
</div>

<div id="tip"></div>
<div id="det"></div>

<div class="legend">
  {legend_items}
  <span class="hint">Hover = party · Click = detail · Search by name</span>
</div>
<hr class="d">
<section class="asgn">
  <h2 class="sh">Full Assignments — Sorted by Zone</h2>
  <table>
    <thead><tr><th>Party</th><th>Guests</th><th>Zone</th><th>Table(s) &amp; Chair Setup</th><th>Notes / Requests</th></tr></thead>
    <tbody>{tbl_rows}</tbody>
  </table>
</section>
<footer>Beneduce Vineyards &nbsp;·&nbsp; Group Therapy {event_date} &nbsp;·&nbsp; Staff Copy</footer>
<script>
"""

    part_b = "const TABLES=" + tj + ";\nconst ZONES=" + zj + ";\nconst LOOKUP=" + lookup_json + ";\n"

    part_c = r"""
const tip = document.getElementById('tip');
const det = document.getElementById('det');

// Render tables into their respective zone SVG markers layers
function render() {
  // Clear all marker groups
  document.querySelectorAll('[id^="markers-"]').forEach(g => g.innerHTML = '');

  TABLES.forEach(t => {
    const gEl = document.getElementById('markers-' + t.zone);
    if (!gEl) return;

    const g = document.createElementNS('http://www.w3.org/2000/svg', 'g');
    g.classList.add('tm'); g.dataset.id = t.id;

    const ok  = t.assigned && !t.reserved;
    const res = t.reserved;
    const fill   = res ? '#c8c4bc' : ok ? t.color : 'rgba(240,236,230,0.85)';
    const stroke = res ? '#9a9590' : t.color;
    const sw     = ok ? '2.5' : '1.5';
    const tc     = ok ? '#F0ECE6' : 'rgba(59,68,67,0.4)';

    const c = document.createElementNS('http://www.w3.org/2000/svg', 'circle');
    c.setAttribute('cx', t.x); c.setAttribute('cy', t.y);
    c.setAttribute('r',  t.r); c.setAttribute('fill', fill);
    c.setAttribute('stroke', stroke); c.setAttribute('stroke-width', sw);
    c.setAttribute('class', 'tcirc');
    c.setAttribute('filter', 'drop-shadow(1px 2px 3px rgba(0,0,0,0.14))');

    const l = document.createElementNS('http://www.w3.org/2000/svg', 'text');
    l.setAttribute('x', t.x); l.setAttribute('y', t.y);
    l.setAttribute('text-anchor', 'middle');
    l.setAttribute('dominant-baseline', 'middle');
    l.setAttribute('font-size', Math.round(t.r * 0.60));
    l.setAttribute('font-family', 'system-ui,sans-serif');
    l.setAttribute('font-weight', ok ? 'bold' : 'normal');
    l.setAttribute('fill', tc);
    l.setAttribute('pointer-events', 'none');
    l.setAttribute('letter-spacing', '-0.2');
    l.textContent = t.disp;
    g.appendChild(c); g.appendChild(l);

    // Last-name label below larger assigned circles
    if (ok && t.r >= 11 && t.host_short) {
      const nl = document.createElementNS('http://www.w3.org/2000/svg', 'text');
      nl.setAttribute('x', t.x); nl.setAttribute('y', t.y + t.r + 10);
      nl.setAttribute('text-anchor', 'middle');
      nl.setAttribute('font-size', Math.min(Math.round(t.r * 0.52), 10));
      nl.setAttribute('font-family', 'system-ui,sans-serif');
      nl.setAttribute('font-weight', '600');
      nl.setAttribute('stroke', 'rgba(240,236,230,0.92)');
      nl.setAttribute('stroke-width', '2.8');
      nl.setAttribute('paint-order', 'stroke');
      nl.setAttribute('fill', t.color);
      nl.setAttribute('pointer-events', 'none');
      nl.textContent = t.host_short.slice(0, 12);
      g.appendChild(nl);
    }

    g.addEventListener('mouseenter', e => showTip(t, e));
    g.addEventListener('mousemove',  e => movTip(e));
    g.addEventListener('mouseleave', hidTip);
    g.addEventListener('click',      () => showDet(t));
    gEl.appendChild(g);
  });
}

function showTip(t, e) {
  const z = ZONES[t.zone] || {};
  if (t.assigned && !t.reserved) {
    const seatsLine = `${t.pax}/${t.cap} seats`;
    const extraLine = t.extra_chairs > 0
      ? ` &nbsp;<span style="color:#f0a050;font-weight:600">+${t.extra_chairs} extra chair${t.extra_chairs>1?'s':''}</span>`
      : '';
    const multiLine = t.is_multi
      ? `&nbsp;·&nbsp;<span style="opacity:.65">${t.is_overflow ? '↩ overflow' : '⤢ multi-table'}</span>`
      : '';
    tip.innerHTML = `<strong>${t.disp}</strong> &nbsp;·&nbsp; ${t.host}
      <span style="opacity:.72">&nbsp;(party of ${t.total})</span><br>
      <span style="opacity:.80;font-size:.76em">${seatsLine}${extraLine}${multiLine}</span><br>
      <span style="opacity:.55;font-size:.72em">${z.label || t.zone}
        ${t.notes ? '&nbsp;·&nbsp;' + t.notes.slice(0, 45) : ''}</span>`;
  } else {
    tip.innerHTML = `<strong>${t.disp}</strong> &nbsp;·&nbsp;
      ${t.reserved ? '⛔&nbsp;Reserved' : 'Available'} &nbsp;·&nbsp; ${z.label || t.zone}`;
  }
  tip.style.display = 'block'; movTip(e);
}
function movTip(e) {
  let lx = e.clientX + 16, ly = e.clientY - 14;
  if (lx + 310 > window.innerWidth) lx = e.clientX - 320;
  tip.style.left = lx + 'px'; tip.style.top = ly + 'px';
}
function hidTip() { tip.style.display = 'none'; }

function showDet(t) {
  if (!t.assigned) { det.innerHTML = ''; return; }
  const z = ZONES[t.zone] || {};
  const party = TABLES.filter(o => o.host_short === t.host_short && o.assigned);

  // Per-table chair setup tags
  const setupTags = party.map(o => {
    const extra = o.extra_chairs > 0
      ? ` <span class="overflow-badge">+${o.extra_chairs} chair${o.extra_chairs>1?'s':''}</span>`
      : '';
    const overflow = o.is_overflow
      ? ` <span class="overflow-badge">overflow</span>`
      : '';
    return `<code>${o.disp}&nbsp;<span style="opacity:.6">${o.pax}/${o.cap}</span>${extra}${overflow}</code>`;
  }).join(' ');

  // Extra-chairs summary for the whole party
  const totalExtra = party.reduce((s, o) => s + (o.extra_chairs || 0), 0);
  const extraAlert = totalExtra > 0
    ? `<div style="margin-top:6px;font-size:.78rem;color:#b85c00;font-weight:600">
        ⚠ ${totalExtra} extra chair${totalExtra>1?'s':''} needed beyond standard setup</div>`
    : '';
  const multiAlert = party.length > 1
    ? `<div style="margin-top:4px;font-size:.78rem;color:#7a5830">
        ⤢ Party spans ${party.length} tables — arrange adjacently</div>`
    : '';

  const notes = t.notes ? `<div class="dnotes">📋 ${t.notes.slice(0, 160)}</div>` : '';
  det.innerHTML = `<div class="dcard" style="border-left-color:${t.color}">
    <div>
      <div class="dname">${t.host}</div>
      <div class="dmeta">${t.total}&nbsp;guests &nbsp;·&nbsp; ${z.label || t.zone}
        &nbsp;·&nbsp; <span style="opacity:.6">${z.desc || ''}</span></div>
      <div class="dtbls" style="margin-top:7px">${setupTags}</div>
      ${extraAlert}${multiAlert}${notes}
    </div>
    <button class="dclose" onclick="document.getElementById('det').innerHTML=''">&#x2715;</button>
  </div>`;
  det.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

// Guest search — highlights tables across all zone SVGs
const srch = document.getElementById('search');
const sres = document.getElementById('s-result');
srch.addEventListener('input', () => {
  const q = srch.value.trim().toLowerCase();
  if (q.length < 2) { sres.innerHTML = ''; resetOp(); return; }
  const hits = LOOKUP.filter(r => r.name.toLowerCase().includes(q));
  if (!hits.length) { sres.innerHTML = '<em style="color:#999">Not found</em>'; resetOp(); return; }
  sres.innerHTML = hits.slice(0, 5).map(r =>
    `<strong>${r.name}</strong>&nbsp;(${r.pax})&nbsp;→&nbsp;<code>${r.tables}</code>&nbsp;·&nbsp;${r.zone}`
  ).join('&emsp;');
  const hitTables = new Set(hits.flatMap(r => r.tables.split(',').map(s => s.trim())));
  document.querySelectorAll('.tm').forEach(g => {
    const t = TABLES.find(x => x.id === g.dataset.id);
    g.style.opacity = (t && hitTables.has(t.disp)) ? '1' : '0.14';
  });
  // Scroll to first matching zone panel
  if (hits.length > 0) {
    const firstZone = TABLES.find(t => hitTables.has(t.disp));
    if (firstZone) {
      const panel = document.getElementById('wrap-' + firstZone.zone);
      if (panel) panel.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }
});
srch.addEventListener('keydown', e => {
  if (e.key === 'Escape') { srch.value = ''; sres.innerHTML = ''; resetOp(); }
});
function resetOp() { document.querySelectorAll('.tm').forEach(g => g.style.opacity = '1'); }

render();
</script>
</body>
</html>"""

    return part_a + part_b + part_c


# ── Run (direct execution only) ────────────────────────────────────────────────
if __name__ == "__main__":
    import re as _re
    CSV = "/sessions/optimistic-nifty-franklin/mnt/uploads/beneducevineyards-availabilities-manifest-06-20-2026.csv"
    OUT = "/sessions/optimistic-nifty-franklin/mnt/outputs/beneduce_6-20-26_seating.html"
    _dm = _re.search(r"(\d{2}-\d{2}-\d{4})", CSV)
    _date = _dm.group(1) if _dm else ""
    reservations = parse_csv(CSV)
    groups       = build_groups(reservations)
    assignments  = assign_tables(groups)
    html         = build_html(assignments, event_date=_date)
    Path(OUT).write_text(html, encoding="utf-8")
    print(f"Wrote {len(html):,} chars → {OUT}")
