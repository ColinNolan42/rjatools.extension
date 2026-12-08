# -*- coding: ascii -*-
"""
gas_labels.py

The one home for gas One-Line label text (rebuild plan step 1, 2026-11-18).

    pipe_label("3", 25.2)              -> '3"G, 25\''
    pipe_label("1-1/4 K&L", 6.4)       -> '1-1/4"G, 6\''   (material stripped)
    pipe_label("1 CTS", 44)            -> '1"G CTS, 44\''  (CTS kept)
    pipe_label("2", 60, existing=True) -> '(E) 2"G, 60\''
    mbh_text(1615)                     -> '1615 MBH'
    fixture_label("RTU-1", 64.8)       -> ['RTU-1', '64.8 MBH']
    cap_label("FUTURE", 120)           -> ['FUTURE', '120 MBH']
    notes_lines("402.4(2)", 1814, 117) -> notes block lines

Rules (Colin):
- Pipe label: size, inch mark, G, comma, length in whole feet with an
  apostrophe. No space before G, no material (2026-11-18, item 5 and F4).
- Copper "K&L" and any other material word after the size is stripped; the
  material is stated once in the notes block instead. CTS is the exception
  (Colin, 2026-12-07): polyethylene tubing sizes are CTS, not pipe sizes, so
  the label keeps it after the G: 1"G CTS, 44'.
- Line 2 is the cumulative MBH.
- Existing pipe (the entered tie in run, or any modeled pipe not created in
  the project's last phase) is marked (E) ahead of the size: (E) 2"G, 60'
  (Colin, 2026-12-02, G6C).
- A FUTURE cap carries its planned MBH; at 0 MBH it is a data error the
  One-Line gate refuses (Colin, 2026-11-20).
- The notes wording lives only in NOTES_TEMPLATE (firm wording pending).

Pure Python, no Revit import. IronPython 2.7 and CPython 3. ASCII source.
"""

import math

import gas_tables
import sizing_engine


# ---------------------------------------------------------------------------
# Notes block wording. Firm wording pending from Colin: edit here only.
# Fields: inlet_text, drop_text, table_id, material_text, total_mbh,
# developed_ft. The PRV line is added only when a mid stream PRV exists.
# ---------------------------------------------------------------------------

NOTES_TEMPLATE = [
    "CONTRACTOR SHALL SUBMIT APPLICATIONS TO UTILITY AND COORDINATE NEW METER SERVICE",
    "GAS PIPING SIZED FOR {inlet_text}",
    "MAX PRESSURE LOSS OF {drop_text} PER IFGC TABLE {table_id}",
    "PIPING MATERIAL: {material_text}",
    "TOTAL CONNECTED LOAD: {total_mbh} MBH",
    "TOTAL DEVELOPED LENGTH: {developed_ft}'",
]

# Tie in to an existing system (Colin, 2026-10-13): the meter is existing,
# so the new meter note is replaced and the loads are split.
NOTES_TEMPLATE_TIE_IN = [
    "CONTRACTOR SHALL FIELD VERIFY EXISTING GAS PIPE SIZE, LENGTH AND "
    "CONNECTED LOAD PRIOR TO CONNECTION OF NEW GAS PIPING",
    "GAS PIPING SIZED FOR {inlet_text}",
    "MAX PRESSURE LOSS OF {drop_text} PER IFGC TABLE {table_id}",
    "PIPING MATERIAL: {material_text}",
    "EXISTING CONNECTED LOAD: {existing_mbh} MBH",
    "NEW CONNECTED LOAD: {new_mbh} MBH",
    "TOTAL CONNECTED LOAD: {total_mbh} MBH",
    "TOTAL DEVELOPED LENGTH: {developed_ft}'",
]

# Under TOTAL CONNECTED LOAD on a CFH table (Colin, 2026-12-02). Left out
# on an MBH table (402.4(25) to (36)): there is no CFH conversion.
NOTES_FLOW_LINE = ("TOTAL FLOW: {cfh} CFH ({total_mbh} MBH x 1000 / "
                   "{heat} BTU/CF HEAT CONTENT)")

EXISTING_APPLIANCES = ["TO EXISTING", "APPLIANCES"]
# the hood gas shutoff, interlocked with the fire suppression (2026-11-19)
ANSUL_LABEL = ["ANSUL VALVE"]

NOTES_PRV_LINE = ("DOWNSTREAM OF PRV: {inlet_text}, MAX PRESSURE LOSS OF "
                  "{drop_text} PER IFGC TABLE {table_id}")
# the developed length Size Gas used on each side of the mid stream PRV
# (Colin, 2026-11-20), added to the PRV line; TOTAL DEVELOPED LENGTH stays
# the whole system, which the trunk labels add up to
NOTES_PRV_RUNS = ", DEVELOPED LENGTH METER SIDE {meter_ft}', PRV SIDE {prv_ft}"

UNNAMED = "UNNAMED"

# Words that may follow a nominal size in the table names or the model.
_MATERIAL_WORDS = ("K&L", "ACR", "CTS", "IPS", "SDR")

# Of those, the ones a pipe label keeps after the G (Colin, 2026-12-07):
# 1"G CTS, 44'. The rest are stripped.
_LABEL_KEEP_WORDS = ("CTS",)


def _half_up(x):
    """Round half up to an int. Python 3 round() is banker's rounding."""
    return int(math.floor(float(x) + 0.5))


def feet(length_ft):
    """Whole feet for a label. Any real length under 0.5 ft shows as 1."""
    if length_ft is None:
        return None
    n = _half_up(length_ft)
    if n < 1 and float(length_ft) > 0.0:
        n = 1
    return n


def size_text(nominal):
    """Nominal size as printed, material removed. None when blank.

    '1-1/4 K&L' -> '1-1/4'; '2-1/2"' -> '2-1/2'; 'EHD-13' -> 'EHD-13'.
    """
    if nominal is None:
        return None
    s = str(nominal).strip()
    if not s:
        return None
    s = s.replace('"', "").strip()
    parts = s.split()
    keep = []
    for p in parts:
        if p.upper() in _MATERIAL_WORDS:
            continue
        keep.append(p)
    s = " ".join(keep).strip()
    return s or None


def label_suffix(nominal):
    """The size word a pipe label keeps after the G ('CTS'), else None.
    '1 CTS' -> 'CTS'; '1-1/4 K&L' -> None."""
    if nominal is None:
        return None
    for p in str(nominal).replace('"', " ").split():
        if p.upper() in _LABEL_KEEP_WORDS:
            return p.upper()
    return None


def _is_inch_size(s):
    """True for '3', '1/2', '1-1/4'; False for CSST 'EHD-13'."""
    return bool(s) and s[0].isdigit()


EXISTING_MARK = "(E)"


def pipe_label(nominal, length_ft, existing=False):
    """Line 1 of a pipe label: 3"G, 25'. Existing pipe: (E) 3"G, 25'.

    CSST sizes keep their EHD name with G: EHD-13G, 25'. Polyethylene
    tubing keeps CTS after the G: 1"G CTS, 44' (Colin, 2026-12-07). No size
    gives the length only (the One-Line gate rejects unsized pipe before
    drawing). length_ft None gives the size only: 1"G CTS.
    """
    s = size_text(nominal)
    ft = feet(length_ft)
    length = "{0}'".format(ft) if ft is not None else ""
    if s is None:
        text = length
    else:
        if _is_inch_size(s):
            size = '{0}"G'.format(s)
        else:
            size = "{0}G".format(s)
        suffix = label_suffix(nominal)
        if suffix:
            size = "{0} {1}".format(size, suffix)
        text = "{0}, {1}".format(size, length) if length else size
    if existing and text:
        return "{0} {1}".format(EXISTING_MARK, text)
    return text


def mbh_number(mbh):
    """MBH as printed: whole when within 0.05 of a whole number, else 1 place."""
    v = float(mbh or 0.0)
    r = _half_up(v)
    if abs(v - r) < 0.05:
        return "{0}".format(r)
    return "{0:.1f}".format(v)


def mbh_text(mbh):
    """Line 2 of a pipe or fixture label: 1615 MBH."""
    return "{0} MBH".format(mbh_number(mbh))


def segment_label(nominal, length_ft, mbh, existing=False):
    """Both lines of a pipe label."""
    return [pipe_label(nominal, length_ft, existing), mbh_text(mbh)]


def fixture_label(name, mbh, existing=False):
    """Fixture label lines: name (UNNAMED when blank), then MBH. An existing
    phase equipment cap is marked (E) ahead of the name, like existing pipe:
    (E) RTU-E1 (Colin, 2026-12-07, G17)."""
    n = (name or "").strip() or UNNAMED
    if existing:
        n = "{0} {1}".format(EXISTING_MARK, n)
    return [n, mbh_text(mbh)]


def is_future_name(name):
    """Blank, UNNAMED or starting with FUTURE (One-Line cap symbol)."""
    n = (name or "").strip().upper()
    return (not n) or n == UNNAMED or n.startswith("FUTURE")


def cap_label(name, mbh, existing=False):
    """Label for a cap drawn with the cap symbol: FUTURE (or its name) and
    its planned MBH. A FUTURE cap at 0 MBH is a data error (Colin,
    2026-11-20); the gate refuses it, so it is never drawn. A named, non
    FUTURE cap is labelled by name.
    """
    load = float(mbh or 0.0)
    n = (name or "").strip()
    if is_future_name(n):
        if not n or n.upper() == UNNAMED:
            n = "FUTURE"
        if existing:
            n = "{0} {1}".format(EXISTING_MARK, n)
        return [n, mbh_text(load)]
    return fixture_label(n, load, existing)


# ---------------------------------------------------------------------------
# Notes block
# ---------------------------------------------------------------------------

def _table_texts(table_id):
    t = gas_tables.get_table(table_id)
    inlet = str(t.get("inlet_pressure") or "").upper()
    drop = str(t.get("pressure_drop") or "").upper()
    material = str(t.get("description") or "").upper()
    return inlet, drop, material


def zone_runs_text(zones):
    """', DEVELOPED LENGTH METER SIDE 85', PRV SIDE 140'' from Size Gas's
    zones (sizing_engine result["zones"]: meter first, then each system
    after a mid stream PRV), each rounded with feet(). Several PRVs list
    each side in order: PRV SIDE 140', 90'. Empty when not zoned."""
    zones = list(zones or [])
    if len(zones) < 2:
        return ""
    def _ft(z):
        return "{0}".format(feet(float(z.get("run_ft") or 0.0)))
    prv = "', ".join(_ft(z) for z in zones[1:])
    return NOTES_PRV_RUNS.format(meter_ft=_ft(zones[0]), prv_ft=prv) + "'"


def flow_line(table_id, total_mbh, heat_content_btu_per_cf,
              propane_heat_content_btu_per_cf=None):
    """The TOTAL FLOW notes line, or None (no heat content given, or an
    MBH table). Whole CFH and BTU/CF, CFH = MBH x 1000 / heat content."""
    if heat_content_btu_per_cf is None:
        return None
    heat = sizing_engine.heat_content_for_table(
        table_id, heat_content_btu_per_cf, propane_heat_content_btu_per_cf)
    if not heat:
        return None
    total = float(total_mbh or 0.0)
    return NOTES_FLOW_LINE.format(
        cfh="{0:.0f}".format(sizing_engine.mbh_to_cfh(total, float(heat))),
        total_mbh=mbh_number(total), heat="{0:.0f}".format(float(heat)))


def notes_lines(table_id, total_mbh, developed_ft, downstream_table_id=None,
                template=None, existing_mbh=None, zones=None,
                heat_content_btu_per_cf=None,
                propane_heat_content_btu_per_cf=None):
    """Notes block lines from NOTES_TEMPLATE and the table's own text.

    Inlet pressure and drop come from the table JSON (402.4(2): LESS THAN
    2 PSI, 0.5 IN. W.C.), never from the TABLE_OPTIONS 0.7 placeholder.
    With existing_mbh (a tie in), total_mbh is the NEW load and the tie in
    template states existing, new and total.
    zones (Size Gas's result["zones"]) adds the developed length used on
    each side of a mid stream PRV to the PRV line.
    heat_content_btu_per_cf (the dialog's natural gas heat content): adds
    TOTAL FLOW in CFH under TOTAL CONNECTED LOAD, through
    sizing_engine.heat_content_for_table (a propane CFH table uses the
    propane heat content; an MBH table gets no line).
    """
    inlet, drop, material = _table_texts(table_id)
    new_mbh = float(total_mbh or 0.0)
    total = new_mbh + float(existing_mbh or 0.0)
    fields = {
        "inlet_text": inlet,
        "drop_text": drop,
        "table_id": table_id,
        "material_text": material,
        "total_mbh": mbh_number(total),
        "new_mbh": mbh_number(new_mbh),
        "existing_mbh": mbh_number(existing_mbh or 0.0),
        "developed_ft": feet(developed_ft) if developed_ft else 0,
    }
    if template is None:
        template = (NOTES_TEMPLATE_TIE_IN if existing_mbh is not None
                    else NOTES_TEMPLATE)
    lines = [ln.format(**fields) for ln in template]
    flow = flow_line(table_id, total, heat_content_btu_per_cf,
                     propane_heat_content_btu_per_cf)
    if flow:
        at = [i for i, ln in enumerate(lines)
              if ln.startswith("TOTAL CONNECTED LOAD")]
        lines.insert(at[0] + 1 if at else len(lines), flow)
    if downstream_table_id:
        d_inlet, d_drop, _m = _table_texts(downstream_table_id)
        lines.append(NOTES_PRV_LINE.format(
            inlet_text=d_inlet, drop_text=d_drop,
            table_id=downstream_table_id) + zone_runs_text(zones))
    return lines
