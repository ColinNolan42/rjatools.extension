# -*- coding: utf-8 -*-
"""
hvac_graph.py  --  HVAC duct traversal engine (shared by HVAC Diagnose + Duct Velocity)

Traversal mirrors gas pipe_graph.py:
  - Root = AHU (MechanicalEquipment / BaseEquipment)
  - BFS outward through all HVAC connectors
  - VAV boxes / FCUs treated as pass-through nodes
  - CFM is read only from OST_DuctTerminal leaf nodes via LookupParameter("Flow")
  - Each duct segment CFM = sum of all reachable downstream terminal CFMs

IronPython 2.7 / pyRevit  --  no f-strings, no walrus, no nonlocal.
"""

import math
import logging

from Autodesk.Revit.DB import (
    BuiltInCategory, BuiltInParameter,
    FillPatternElement, ElementId, Domain, ConnectorProfileType,
    FlowDirectionType, ConnectorType, MEPSystem
)

from revit_helpers import eid_int

import diffuser_tables
import fitting_tables
import vav_checks

log = logging.getLogger(__name__)

# ── Firm design defaults ─────────────────────────────────────────────────────
# {sys_class: (max_fpm, max_friction_inwc_per_100ft)}
#
# These are the MAIN-duct limits only. Branch ducts (a run feeding exactly one
# terminal) are no longer checked against them at all — see
# branch_diffuser_check() below. A correctly-selected auto-sizing diffuser is
# picked on static pressure and NC rather than on duct velocity, so velocity-
# checking a run that only ever feeds that one diffuser is redundant and
# produces false flags; branches are instead checked for size match against
# the published diffuser tables in diffuser_tables.py. The one exception is a
# slot-diffuser branch: the design standard publishes no duct/neck size
# breakpoints for slot diffusers, so those fall back to these same values.
FIRM_DEFAULTS = {
    'Supply Air':    (800,  0.08),
    'Return Air':    (600,  0.05),
    'Exhaust Air':   (600,  0.05),
    'Outside Air':   (600,  0.05),
    'Transfer Air':  (400,  0.05),
}

# SMACNA labels for Diagnose report — derived from FIRM_DEFAULTS with 85% green band
# (green_fpm = max*0.85, yellow_fpm = max)
SMACNA = {
    'Supply Air':    (680, 800),    # 800 * 0.85 = 680
    'Return Air':    (510, 600),    # 600 * 0.85 = 510
    'Exhaust Air':   (510, 600),
    'Outside Air':   (510, 600),
    'Transfer Air':  (340, 400),    # 400 * 0.85 = 340
}

# ── Flex duct sizing (SA and RA only — for future duct sizer tool) ────────────
# ⚠ NOT wired to the velocity calculator. Reference constant only.
# Source: firm standard. CFM > 750 → flag for rigid duct.
_FLEX_DUCT_TABLE = [
    (100,  6),
    (225,  8),
    (400, 10),
    (600, 12),
    (750, 14),
]
FLEX_DUCT_MAX_CFM = 750


def flex_duct_size(cfm):
    """Return minimum recommended flex duct diameter (inches) for given CFM.
    Applies to Supply Air and Return Air only.
    Returns (diameter_in, warning_or_None).
    If CFM > 750, diameter is None and warning recommends rigid duct.
    """
    # Cast up front: '{:.0f}'.format(an int) raises ValueError under
    # IronPython 2.7, and every caller of this reads CFM off a Revit
    # parameter that can come back as an int.
    cfm = float(cfm)
    if cfm > FLEX_DUCT_MAX_CFM:
        return None, 'CFM {:.0f} exceeds flex duct max ({} CFM) — use rigid duct'.format(
            cfm, FLEX_DUCT_MAX_CFM)
    for max_cfm, diam in _FLEX_DUCT_TABLE:
        if cfm <= max_cfm:
            return diam, None
    return None, 'CFM {:.0f} not matched in flex duct table'.format(cfm)

# ── Revit category IDs ───────────────────────────────────────────────────────
_CAT_TERMINAL  = int(BuiltInCategory.OST_DuctTerminal)
_CAT_DUCT      = int(BuiltInCategory.OST_DuctCurves)
_CAT_EQUIP     = int(BuiltInCategory.OST_MechanicalEquipment)
_CAT_FLEX_DUCT = int(BuiltInCategory.OST_FlexDuctCurves)
_CAT_FITTING   = int(BuiltInCategory.OST_DuctFitting)
_CAT_ACCESSORY = int(BuiltInCategory.OST_DuctAccessory)


# ── unit conversion ──────────────────────────────────────────────────────────
def to_cfm(raw, cfm_is_direct=False):
    """Convert Revit internal flow value to CFM.

    Revit stores air-flow params in ft3/s internally; display is ft3/min (CFM).
    Set cfm_is_direct=True if the Flow param is a plain Number (already in CFM).

    UnitTypeId.CubicFeetPerMinute has existed since Revit 2021, so it alone
    covers this firm's whole 2022-2026 range - no version branch needed.
    A DisplayUnitType fallback used to sit here for pre-UnitTypeId Revit;
    removed 2026-07-23 after confirming DisplayUnitType is now
    inaccessible (protection level restricted) in the live Revit 2026 API,
    so it was a dead branch that would have failed anyway if ever reached.
    """
    if cfm_is_direct:
        return raw
    from Autodesk.Revit.DB import UnitTypeId, UnitUtils
    try:
        return UnitUtils.ConvertFromInternalUnits(raw, UnitTypeId.CubicFeetPerMinute)
    except Exception:
        pass
    return raw * 60.0


# ── helpers ──────────────────────────────────────────────────────────────────
def _connector_manager(elem):
    try:
        return elem.ConnectorManager
    except Exception:
        pass
    try:
        return elem.MEPModel.ConnectorManager
    except Exception:
        pass
    return None


def _cat_id(elem):
    try:
        return eid_int(elem.Category.Id)
    except Exception:
        return -1


def is_terminal(elem):
    return _cat_id(elem) == _CAT_TERMINAL

def is_duct(elem):
    cid = _cat_id(elem)
    return cid in (_CAT_DUCT, _CAT_FLEX_DUCT)

def is_flex_duct(elem):
    """Flex duct, which Revit keeps in its own category (OST_FlexDuctCurves).

    Worth its own test because flex is 10x rougher than galvanized steel
    (eps 0.003 ft against 0.0003) and every flex run on an index path is
    charged one bend (fitting_tables 'flex_bend'). Flex runs were already being
    TRAVERSED - is_duct() has always included this category - they were just
    being priced as if they were sheet metal.

    Colin, 2026-09-24: "flex branches are generally only ceiling diffusers so
    you can probably include the difference of the two as i have a flex duct
    family."""
    return _cat_id(elem) == _CAT_FLEX_DUCT

def is_equipment(elem):
    return _cat_id(elem) == _CAT_EQUIP

def is_fitting(elem):
    return _cat_id(elem) == _CAT_FITTING

def is_accessory(elem):
    return _cat_id(elem) == _CAT_ACCESSORY

def is_fitting_or_accessory(elem):
    cid = _cat_id(elem)
    return cid in (_CAT_FITTING, _CAT_ACCESSORY)


def _nominal_even_in(inches):
    """Snap a raw dimension (already converted to inches) to the nearest 2"
    nominal duct/neck increment (6, 8, 10, 12, 14, ...) — RJA standard duct
    sizing grid, matching _ROUND_SIZES / _snap_even() in Duct Velocity's
    script.py. Rounds to NEAREST, not up — this is meant to recover the
    intended nominal value (any non-nominal reading is either Revit's own
    floating-point unit-conversion noise or a modeling slip, not a real
    odd size; lined duct's actual clear opening is detailed/keynoted
    separately rather than modeled as a different dimension) — not to
    conservatively pad a candidate suggestion the way _snap_even()'s
    ceiling behavior does for "find the smallest size that still works"
    searches.

    Confirmed live 2026-08-26: a true 10" duct can be stored internally as
    10.000000000000002" — enough to flip a strict `<` comparison at an
    exact 2" boundary (e.g. 12" vs 10"+2"=12.000000000000002") and produce
    a false diffuser/duct clearance flag on a step-down that's actually
    exactly at the safe margin. Snapping to the nominal grid kills that
    class of noise categorically, not just the one boundary it was found on.

    Half way values round UP (9 to 10, 13 to 14) on both interpreters:
    round() gives 10 in IronPython 2.7 but 8 in CPython 3 (banker's
    rounding), so it is not used here (Colin, 2026-11-02).
    """
    return int(math.floor(inches / 2.0 + 0.5)) * 2.0


# Diffuser/duct height clearance (RJA rule, Colin 2026-10-23): a duct that
# steps down to a smaller duct or diffuser neck needs at least this much
# height difference to build the transition. A 12 in. duct feeding a 10 in.
# neck PASSES; 11 in. to 10 in. fails.
CLEARANCE_MARGIN_IN = 2.0


def _clearance_height_in(inches):
    """A raw dimension in inches, rounded to the nearest 1/16 in.

    Removes Revit's floating point noise (a true 10 in. duct can read
    10.000000000000002 in., confirmed 2026-08-26) WITHOUT snapping to the 2 in.
    grid: snapping both heights to even inches made every step 0, 2, 4 in.,
    so the under-2-in. test could never fire (found 2026-10-23)."""
    return round(inches * 16.0) / 16.0


def fails_height_clearance(duct_height_in, downstream_height_in,
                           margin_in=CLEARANCE_MARGIN_IN):
    """True when a duct steps down to a smaller downstream height by less
    than the margin. An equal or larger downstream height is a continuous run
    and needs no margin. Heights already rounded by _clearance_height_in."""
    if duct_height_in is None or downstream_height_in is None:
        return False
    step = duct_height_in - downstream_height_in
    return 0.0 < step < margin_in - 1e-9


def _fmt_in(inches):
    """12.0 -> '12', 10.5 -> '10.5' (heights are already on a 1/16 in. grid)."""
    return '{:g}'.format(float(inches))


def clearance_texts(kind, role, duct_h, down_h, up_label, down_label,
                    margin_in=CLEARANCE_MARGIN_IN):
    """(reason, note) for a duct that fails the height clearance rule.

    kind is what set the downstream height (Colin, 2026-11-02, the two causes
    shall read differently):
      'step'   - the next duct of the same run steps down too little
      'branch' - a branch duct off a tap is too tall for the main it leaves
      'neck'   - a diffuser neck is too tall for the duct feeding it
    role is 'Main' or 'Branch', the duct being judged. up_label and
    down_label name the two elements (id and size) for the NOTE.
    """
    h, d = _fmt_in(duct_h), _fmt_in(down_h)
    need = _fmt_in(math.ceil((down_h + margin_in) / 2.0) * 2.0)
    max_ok = _fmt_in(duct_h - margin_in)
    step = _fmt_in(duct_h - down_h)
    m = _fmt_in(margin_in)
    if kind == 'branch':
        reason = 'Branch {}" too tall for {}" main'.format(d, h)
        note = ('CLEARANCE: branch duct {} leaves main {} with only {}" of height, '
                '{}" min. Raise the main to {}" tall, or make the branch {}" '
                'tall or less.').format(down_label, up_label, step, m, need, max_ok)
    elif kind == 'neck':
        reason = 'Neck {}" too tall for {}" {}'.format(d, h, role.lower())
        note = ('CLEARANCE: diffuser {} neck is within {}" of the height of duct {}, '
                '{}" min. Raise the duct to {}" tall, or reduce the neck to {}" '
                'or less.').format(down_label, step, up_label, m, need, max_ok)
    else:
        reason = '{} step {}" to {}", {}" min'.format(role, h, d, m)
        note = ('CLEARANCE: {} duct {} steps down to duct {} by only {}" of height, '
                '{}" min. Make duct {} {}" tall or less, or keep it {}" tall.'
                ).format(role.lower(), up_label, down_label, step, m,
                         down_label.split(' ')[0], max_ok, h)
    return reason, note


def effective_height_in(elem):
    """Height (rectangular) or diameter (round) in inches, used for the
    diffuser/duct height clearance check. Ducts read RBS_CURVE_* built-in
    params directly; terminals (which don't have those params) read their
    neck connector geometry instead. Returns None if not determinable.

    Rounded to the nearest 1/16 in. by _clearance_height_in(), NOT snapped to
    the 2 in. grid (see that function's docstring for why).
    """
    if is_duct(elem):
        d = elem.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
        if d is not None and d.AsDouble() > 0:
            return _clearance_height_in(d.AsDouble() * 12.0)
        h = elem.get_Parameter(BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
        if h is not None and h.AsDouble() > 0:
            return _clearance_height_in(h.AsDouble() * 12.0)
        return None
    if is_terminal(elem):
        cm = _connector_manager(elem)
        if cm is None:
            return None
        try:
            for c in cm.Connectors:
                if c.Shape == ConnectorProfileType.Round:
                    return _clearance_height_in(c.Radius * 2.0 * 12.0)
                elif c.Shape == ConnectorProfileType.Rectangular:
                    return _clearance_height_in(c.Height * 12.0)
        except Exception:
            pass
    return None


# One nominal duct/neck step, inches. Same 2" grid _nominal_even_in() snaps to.
# Used as the "clearly a size up" threshold for the informational branch
# oversize flag, so that flag can never fire on float noise alone.
NOMINAL_STEP_IN = 2.0


def terminal_connector_geometry(elem):
    """Shape and size of an air terminal's own connection, read straight off
    its connector rather than off any family/type name.

    Returns one of:
        ('round', diameter_in)
        ('oval',  None)              -- see below on why size is not read
        ('rect',  width_in, height_in)
        (None,    None)              -- no connector, or no readable shape

    Note the varying tuple length: callers should branch on element [0] and
    only unpack the rest once they know the shape. Sizes are snapped to the
    nominal 2" grid by _nominal_even_in() for the same float-noise reason
    documented on that function.

    Shape comes from Connector.Shape (ConnectorProfileType). This is the only
    classification signal used for diffusers anywhere in this tool — family
    and type names are deliberately never matched, because they have been
    renamed repeatedly across this project's history and string-matching them
    would be fragile by design.

    ConnectorProfileType members confirmed by reflection against RevitAPI.dll
    for both Revit 2022 and 2026 (2026-09-23): Round, Rectangular, Oval,
    Invalid. Oval is real and distinct from Round — RJA's slot diffuser neck
    connector is physically Oval even though the duct feeding it is round,
    which is what makes slot diffusers identifiable without a name match.

    No size is read for Oval: the design standard publishes no neck-size
    breakpoints for slot diffusers at all (capacity is given per slot length
    and open-slot count instead), so there is nothing to compare a size
    against and reading one would only invite a check that cannot be made.

    Reading Radius on a rectangular connector (or Width/Height on a round one)
    throws, so each shape is handled inside its own branch — never read one
    set of properties and hope.
    """
    eid = eid_int(elem.Id)
    cm = _connector_manager(elem)
    if cm is None:
        log.info('terminal_connector_geometry: id=%s NOT FOUND (no ConnectorManager)', eid)
        return None, None
    try:
        for c in _terminal_connectors_neck_first(cm):
            try:
                shape = c.Shape
            except Exception as ex:
                log.debug('terminal_connector_geometry: id=%s connector Shape unreadable: %s',
                          eid, ex)
                continue
            if shape == ConnectorProfileType.Round:
                dia = _nominal_even_in(c.Radius * 2.0 * 12.0)
                log.info('terminal_connector_geometry: id=%s Round dia=%s in', eid, dia)
                return 'round', dia
            if shape == ConnectorProfileType.Oval:
                log.info('terminal_connector_geometry: id=%s Oval (slot diffuser, no size read)', eid)
                return 'oval', None
            if shape == ConnectorProfileType.Rectangular:
                w = _nominal_even_in(c.Width * 12.0)
                h = _nominal_even_in(c.Height * 12.0)
                log.info('terminal_connector_geometry: id=%s Rectangular %sx%s in', eid, w, h)
                return 'rect', w, h
    except Exception as ex:
        log.warning('terminal_connector_geometry: id=%s connector iteration failed: %s', eid, ex)
    log.info('terminal_connector_geometry: id=%s NOT FOUND (no connector with a readable shape)', eid)
    return None, None


def _terminal_connectors_neck_first(cm):
    """A terminal's HVAC connectors, the connected ones first.

    The RJA slot family carries a leftover rectangular connector that is never
    connected and reports UndefinedSystemType. Reading connectors in
    collection order picked it about half the time, so the same slot was
    judged as a ceiling diffuser on one run and a sidewall grille on the next
    (OLMC, 2026-10-16). The connector a duct is actually attached to is the
    neck; anything unconnected is only a fallback.
    """
    connected, loose = [], []
    for c in cm.Connectors:
        try:
            if c.Domain != Domain.DomainHvac:
                continue
            (connected if c.IsConnected else loose).append(c)
        except Exception:
            continue
    return connected + loose


def _terminal_neck_is_horizontal(elem):
    """True when the terminal's neck connector points sideways (a sidewall
    unit), False when it points up or down (a ceiling unit), None if unknown.
    Read from Connector.CoordinateSystem.BasisZ, the connector's flow axis.
    Confirmed on OLMC 2026-10-16: sidewall families read Z = 0."""
    cm = _connector_manager(elem)
    if cm is None:
        return None
    for c in _terminal_connectors_neck_first(cm):
        try:
            return abs(c.CoordinateSystem.BasisZ.Z) < 0.5
        except Exception:
            continue
    return None


# Parameters only the slot diffuser family carries (Titus ML/MLR content).
# Parameter names, not family or Type names, which have been renamed many
# times. The slot's neck used to be Oval and was converted to Round on
# 2026-09-14, so connector shape alone no longer identifies a slot (Colin
# chose the parameter route, 2026-10-16).
_SLOT_MARKER_PARAMS = ('Selected Number of Slots', "Select Diffuser's Number of Slots")
# The RJA slot families' own length and slot count, read live on TB-M11
# D-SLOT1 / RS-SLOT1 (2026-11-09): the count an instance Integer (1 to 8,
# picked by the family from the Flow), the length an instance Length in
# feet, with the Type's input length as the fallback.
_SLOT_COUNT_PARAM = "Select Diffuser's Number of Slots"
_SLOT_LENGTH_PARAMS = ("Selected Nominal Diffuser's Length", "Input the ML(R)'s Nominal Length")


def _slot_param(elem, name):
    for holder in (elem, getattr(elem, 'Symbol', None)):
        if holder is None:
            continue
        try:
            p = holder.LookupParameter(name)
        except Exception:
            p = None
        if p is not None:
            return p
    return None


def slot_length_count(elem):
    """(length in., slot count) of an RJA slot diffuser, either None when
    unreadable (logged)."""
    eid = eid_int(elem.Id)
    length_in = None
    for name in _SLOT_LENGTH_PARAMS:
        p = _slot_param(elem, name)
        try:
            v = p.AsDouble() if p is not None else 0.0
        except Exception:
            v = 0.0
        if v > 0:
            length_in = v * 12.0
            break
    count = None
    p = _slot_param(elem, _SLOT_COUNT_PARAM)
    try:
        count = p.AsInteger() if p is not None else None
    except Exception:
        count = None
    if not count:
        count = None
    log.info('slot_length_count: id=%s length %s in., %s slots', eid,
             '%.0f' % length_in if length_in else 'NOT FOUND',
             count if count else 'NOT FOUND')
    return length_in, count


def _is_slot_diffuser(elem):
    for name in _SLOT_MARKER_PARAMS:
        for holder in (elem, getattr(elem, 'Symbol', None)):
            if holder is None:
                continue
            try:
                if holder.LookupParameter(name) is not None:
                    return True
            except Exception:
                continue
    return False


_SHAPE_TO_CATEGORY = {
    'round': 'ceiling',
    'oval':  'slot',
    'rect':  'sidewall',
}


def classify_diffuser_branch(elem):
    """Which diffuser sizing table applies to this terminal: 'ceiling',
    'sidewall', 'slot', 'round_sidewall', 'rect_ceiling', or None.

    - A slot is recognised by a slot-only parameter first (its neck is now
      round), then by an oval neck.
    - Otherwise the connected neck's shape decides: rectangular face is a
      sidewall grille, round neck is a ceiling diffuser, unless that round
      neck points sideways, which is a round sidewall diffuser
      ('round_sidewall'). The standard has no round sidewall table yet, so
      callers send it to the main velocity/friction check (Colin, 2026-10-16;
      round diffuser data is to be added later).
    - A rectangular neck pointing up or down (BasisZ, the same test as the
      round neck) is a rectangular ceiling diffuser ('rect_ceiling'), not a
      sidewall grille. Colin has not ruled on a rectangular ceiling table,
      so callers send it to the main velocity/friction check, never the
      sidewall tables (Colin, 2026-11-02). An unreadable direction keeps
      'sidewall'.

    None means the terminal has no readable connection geometry, so no table
    can be chosen. Callers must treat that as "cannot check", not as a pass.
    """
    eid = eid_int(elem.Id)
    if _is_slot_diffuser(elem):
        log.info('classify_diffuser_branch: id=%s slot (slot-only parameter)', eid)
        return 'slot'
    kind = terminal_connector_geometry(elem)[0]
    cat  = _SHAPE_TO_CATEGORY.get(kind)
    if cat == 'ceiling' and _terminal_neck_is_horizontal(elem):
        log.info('classify_diffuser_branch: id=%s round neck, horizontal -> round_sidewall', eid)
        return 'round_sidewall'
    if cat == 'sidewall' and _terminal_neck_is_horizontal(elem) is False:
        log.info('classify_diffuser_branch: id=%s rect neck, vertical -> rect_ceiling', eid)
        return 'rect_ceiling'
    if cat is None:
        log.info('classify_diffuser_branch: id=%s NOT CLASSIFIED (no connector geometry)', eid)
    return cat


def next_real_downstream(node_id, nodes, children):
    """Return the list of real duct/terminal elements immediately downstream
    of node_id, walking through (skipping over) any fittings/accessories in
    between. A duct/terminal that branches into multiple fittings each
    leading somewhere real all get returned — the caller decides how to
    combine them (e.g. take the max height requirement).
    """
    result = []
    for cid in children.get(node_id, []):
        celem = nodes.get(cid)
        if celem is None:
            continue
        if is_fitting_or_accessory(celem):
            result.extend(next_real_downstream(cid, nodes, children))
        elif is_duct(celem) or is_terminal(celem):
            result.append(celem)
        # equipment or anything else: not a duct/terminal, ignore
    return result


def max_downstream_height_in(node_id, nodes, children):
    """Return the largest effective_height_in() among the real duct/terminal
    elements immediately downstream of node_id (skipping fittings), or None
    if no real downstream element with a determinable height is found. Used
    as the basis for the diffuser/duct height clearance check — the caller
    only needs to enforce a margin where this value is actually SMALLER than
    the duct being checked (a genuine size reduction), not wherever it's
    equal or larger (a continuous run needs no transition clearance).
    """
    return downstream_height_elem(node_id, nodes, children)[0]


def _terminal_names(net, ids, limit=12):
    """'D-5 (id 3650180), id 3650181' for a warning line: each terminal's
    Mark and id (Colin, 2026-11-02: every note names its element), at most
    limit of them."""
    names = []
    for nid in ids[:limit]:
        mark = None
        elem = net.nodes.get(nid)
        try:
            p = elem.LookupParameter('Mark') if elem is not None else None
            mark = p.AsString() if p is not None else None
        except Exception:
            mark = None
        names.append('{} (id {})'.format(mark, nid) if mark else 'id {}'.format(nid))
    if len(ids) > limit:
        names.append('and {} more'.format(len(ids) - limit))
    return ', '.join(names)


def downstream_height_elem(node_id, nodes, children):
    """(height_in, element) of the tallest real duct/terminal immediately
    downstream of node_id, or (None, None). The element says what set the
    clearance height: the next duct, a branch duct off a tap, or a diffuser."""
    best, best_elem = None, None
    for elem in next_real_downstream(node_id, nodes, children):
        h = effective_height_in(elem)
        if h is None:
            continue
        if best is None or h > best:
            best, best_elem = h, elem
    return best, best_elem


def duct_area_ft2(duct):
    """Cross-section area in ft2. Returns 0.0 if dimensions unavailable."""
    d = duct.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
    if d is not None and d.AsDouble() > 0:
        r = d.AsDouble() * 0.5
        return math.pi * r * r
    w = duct.get_Parameter(BuiltInParameter.RBS_CURVE_WIDTH_PARAM)
    h = duct.get_Parameter(BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
    if w is not None and h is not None and w.AsDouble() > 0 and h.AsDouble() > 0:
        return w.AsDouble() * h.AsDouble()
    return 0.0

def duct_size_label(duct):
    """Human-readable size string: '24x12' or '10dia'."""
    d = duct.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
    if d is not None and d.AsDouble() > 0:
        return '{:.0f}"dia'.format(d.AsDouble() * 12.0)
    w = duct.get_Parameter(BuiltInParameter.RBS_CURVE_WIDTH_PARAM)
    h = duct.get_Parameter(BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
    if w is not None and h is not None:
        return '{:.0f}x{:.0f}"'.format(w.AsDouble() * 12.0, h.AsDouble() * 12.0)
    return '?'

def duct_installed_size_in(duct):
    """Numeric installed size of a duct, for dimensional comparison against a
    diffuser's own connection size.

    Returns diameter_in (a number) for round/spiral, (width_in, height_in) for
    rectangular, or None if neither is readable. Snapped to the nominal 2"
    grid by _nominal_even_in() so it compares like-for-like against
    terminal_connector_geometry(), which snaps the same way.

    duct_size_label() already covers the display side but returns a formatted
    string; this is the numeric counterpart the branch check needs. Kept here
    rather than in the pushbutton so the nominal-grid read happens in exactly
    one place.
    """
    d = duct.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
    if d is not None and d.AsDouble() > 0:
        return _nominal_even_in(d.AsDouble() * 12.0)
    w = duct.get_Parameter(BuiltInParameter.RBS_CURVE_WIDTH_PARAM)
    h = duct.get_Parameter(BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
    if w is not None and h is not None and w.AsDouble() > 0 and h.AsDouble() > 0:
        return (_nominal_even_in(w.AsDouble() * 12.0),
                _nominal_even_in(h.AsDouble() * 12.0))
    log.info('duct_installed_size_in: id=%s NOT FOUND (no diameter and no width/height)',
             eid_int(duct.Id))
    return None


def _read_sys_classification(elem):
    """The element's System Classification parameter, without 'Undefined',
    or None when the parameter is missing or empty.

    Revit lists one entry per connector, so a terminal with a spare,
    unconnected connector reads e.g. 'Supply Air,Undefined', which matches no
    diffuser table and turned whole slot branches gray (OLMC, 2026-10-16).
    """
    p = elem.LookupParameter('System Classification')
    if p is None:
        return None
    v = p.AsString()
    if not v:
        return None
    parts = []
    for s in v.split(','):
        s = s.strip()
        if s and s.lower() != 'undefined' and s not in parts:
            parts.append(s)
    return ','.join(parts) if parts else None


def duct_system_type_name(duct):
    """The duct's System TYPE name (e.g. 'Supply Air 2'), or None. Display
    and fallback only: limits and tables key on duct_sys_class()."""
    p = duct.get_Parameter(BuiltInParameter.RBS_DUCT_SYSTEM_TYPE_PARAM)
    if p is not None:
        v = p.AsValueString()
        if v:
            return v
    return None


def duct_sys_class(duct):
    """The duct's system class for limits, tables and the supply test, e.g.
    'Supply Air'.

    Until 2026-11-02 this was the System TYPE name, so a type named
    'Supply Air 2' matched no firm row and fell back to the return limits
    and tables. Now (Colin, 2026-11-02):
      1. a System Type name that IS a firm row (FIRM_DEFAULTS) is used as
         is. Revit's classification has no Outside Air or Transfer Air, so
         those firm rows exist only as type names;
      2. otherwise the System Classification parameter (the one
         terminal_sys_class reads), e.g. 'Supply Air' for 'Supply Air 2';
      3. otherwise the type name as before, logged as a fallback.
    """
    eid = eid_int(duct.Id)
    type_name = duct_system_type_name(duct)
    if type_name in FIRM_DEFAULTS:
        return type_name
    try:
        cls = _read_sys_classification(duct)
    except Exception as ex:
        log.warning('duct_sys_class: id=%s System Classification unreadable: %s', eid, ex)
        cls = None
    if cls:
        log.info('duct_sys_class: id=%s System Type %r is not a firm row, '
                 'classification %r used', eid, type_name, cls)
        return cls
    if type_name:
        log.warning('duct_sys_class: id=%s System Classification NOT FOUND, '
                    'System Type name %r used', eid, type_name)
        return type_name
    log.info('duct_sys_class: id=%s NOT FOUND (no classification, no type)', eid)
    return 'Unknown'

def terminal_family_name(elem):
    try:
        return elem.Symbol.Family.Name
    except Exception:
        return 'Unknown'

def terminal_sys_class(elem):
    """The terminal's System Classification, without 'Undefined'
    (_read_sys_classification), or 'Unknown'."""
    return _read_sys_classification(elem) or 'Unknown'

def elem_sys_class(elem):
    """System classification for a duct or terminal, or None if undetermined.
    Unlike duct_sys_class()/terminal_sys_class(), returns None (not 'Unknown')
    when unresolved, so callers can tell 'no data' apart from a real class."""
    if is_duct(elem):
        v = duct_sys_class(elem)
        return v if v and v != 'Unknown' else None
    if is_terminal(elem):
        v = terminal_sys_class(elem)
        return v if v and v != 'Unknown' else None
    return None


def _branch_sys_class(node_id, nodes, children):
    """Resolve the system classification of a branch hanging off an equipment
    node, walking through fittings/accessories (which have no class of their
    own) to the nearest classified duct or terminal. Returns None if nothing
    classified is found along that branch."""
    elem = nodes.get(node_id)
    if elem is None:
        return None
    cls = elem_sys_class(elem)
    if cls is not None:
        return cls
    if is_fitting_or_accessory(elem):
        for cid in children.get(node_id, []):
            cls = _branch_sys_class(cid, nodes, children)
            if cls is not None:
                return cls
    return None

def smacna_label(fpm, sys_class):
    limits = SMACNA.get(sys_class, None)
    if fpm <= 0 or limits is None:
        return 'GRAY'
    lo, hi = limits
    if fpm <= lo:
        return 'GREEN'
    elif fpm <= hi:
        return 'YELLOW'
    else:
        return 'RED'


# ── Air properties and duct roughness ───────────────────────────────
#
# Standard air, sea level. Matches ductulator.com, Colin's standalone
# ductulator.py, and RJA's SP_LOSS_WORKSHEET. NOT altitude-corrected: that is
# Colin's explicit call (2026-09-24), and at Front Range elevation real friction
# runs about 15% below these numbers.
STANDARD_AIR_DENSITY_LB_FT3 = 0.0750
AIR_DENSITY_LB_FT3 = STANDARD_AIR_DENSITY_LB_FT3
_MU_DYN_LBM_FT_S   = 0.018e-2 * 6.7197e-4 / 1e-2      # ~1.21e-5, air at 68°F
_NU_STD_FT2_S      = _MU_DYN_LBM_FT_S / AIR_DENSITY_LB_FT3
_GRAVITY_FT_S2     = 32.174
_WATER_LB_FT3      = 62.4
_IN_WG_PER_LBF_FT2 = _WATER_LB_FT3 / 12.0

# Absolute roughness, ft. Galvanized, aluminum and stainless match ASHRAE
# Fundamentals Ch. 21 Table 1 (reproduced as Table 1-2 in the ASHRAE Duct
# Systems Design Guide). Flex gets its own entry: 0.003 ft is the guide's
# "medium rough" figure for nonmetallic flex fully extended (Colin,
# 2026-10-21, replacing 0.012, which is not in the table). The bends a real
# flex run has are charged separately, one per flex run, as
# fitting_tables 'flex_bend' (C 3.3). Fiberglass duct board and PVC / rigid
# liner were checked against Table 1-2 and kept as they are by Colin's call.
ROUGHNESS_FT = {
    'Galvanized Steel':       0.0003,
    'Aluminum':               0.00015,
    'Stainless Steel':        0.00015,
    'PVC / Rigid Liner':      0.00017,
    'Flex Duct (corrugated)': 0.003,
    'Fiberglass Duct Board':  0.0003,
    'Concrete':               0.005,
}
STANDARD_RIGID_ROUGHNESS_FT = ROUGHNESS_FT['Galvanized Steel']
STANDARD_FLEX_ROUGHNESS_FT  = ROUGHNESS_FT['Flex Duct (corrugated)']
DEFAULT_ROUGHNESS_FT = STANDARD_RIGID_ROUGHNESS_FT

# Velocity pressure constant K in Pv = (V_fpm / K)^2, derived rather than
# hardcoded at the textbook 4005 so it stays consistent with the density above.
VELOCITY_PRESSURE_K = math.sqrt(
    2.0 * _GRAVITY_FT_S2 * _IN_WG_PER_LBF_FT2 * 3600.0 / AIR_DENSITY_LB_FT3)


def set_calc_basis(air_density=None, rigid_roughness=None, flex_roughness=None):
    """Override the calculation basis for this run. None means the standard value.

    The three numbers every friction and velocity-pressure result rests on:
    air density (also drives velocity pressure and Reynolds number), absolute
    roughness of rigid duct, and absolute roughness of flex. The standard values
    are sea-level air, galvanized and corrugated flex; they are only changed for
    cases like interior-insulated (lined) duct, where eps is about 0.005 ft
    against 0.0003.

    Rigid roughness applies to every non-flex duct in the run. Always call this
    once per run, even with all None, so a value set by an earlier run in the
    same session cannot leak into this one.
    """
    global AIR_DENSITY_LB_FT3, _NU_STD_FT2_S, VELOCITY_PRESSURE_K, DEFAULT_ROUGHNESS_FT
    AIR_DENSITY_LB_FT3 = (STANDARD_AIR_DENSITY_LB_FT3 if air_density is None
                          else float(air_density))
    _NU_STD_FT2_S = _MU_DYN_LBM_FT_S / AIR_DENSITY_LB_FT3
    VELOCITY_PRESSURE_K = math.sqrt(
        2.0 * _GRAVITY_FT_S2 * _IN_WG_PER_LBF_FT2 * 3600.0 / AIR_DENSITY_LB_FT3)
    DEFAULT_ROUGHNESS_FT = (STANDARD_RIGID_ROUGHNESS_FT if rigid_roughness is None
                            else float(rigid_roughness))
    ROUGHNESS_FT['Flex Duct (corrugated)'] = (STANDARD_FLEX_ROUGHNESS_FT
                                              if flex_roughness is None
                                              else float(flex_roughness))


def velocity_pressure_inwg(v_fpm):
    """Velocity pressure, in. wc. Pv = (V/K)^2, K ~ 4008 for standard air.

    This is the Pv that fitting losses multiply: a fitting's loss is C * Pv.
    """
    if v_fpm <= 0:
        return 0.0
    return (v_fpm / VELOCITY_PRESSURE_K) ** 2


def duct_friction_factor(reynolds, d_h_ft, eps_ft=None):
    """Darcy friction factor by Altshul-Tsal.

    f = 0.11 * (eps/Dh + 68/Re)^0.25, and if that lands under 0.018 it is
    corrected as f = 0.85f + 0.0028. This is the explicit approximation to
    Colebrook-White that ASHRAE publishes and that ductulator.com uses;
    verified against an iterative Colebrook solve to within 1.9% worst case
    over 6-36 in. at 400-1200 FPM.
    """
    if reynolds <= 0 or d_h_ft <= 0:
        return 0.0
    if eps_ft is None:
        eps_ft = DEFAULT_ROUGHNESS_FT   # read at call time so set_calc_basis() takes effect
    f = 0.11 * (eps_ft / d_h_ft + 68.0 / reynolds) ** 0.25
    if f < 0.018:
        f = 0.85 * f + 0.0028
    return f


def duct_friction_loss_per_100ft(v_fpm, d_h_in, eps_ft=None):
    """Friction loss in in. wc per 100 ft, by Darcy-Weisbach.

        dP/ft = f / Dh * (rho * V^2) / (2g),  converted to in. wc

    with an Altshul-Tsal friction factor. SUPERSEDES the power-law fit
    6.82e-6 * V^1.82 / Dh^1.22 that this function used until 2026-09-24.

    That fit was WRONG, and by a lot: checked against the 11 duct rows of RJA's
    own SP_LOSS_WORKSHEET (column AF, "UNLINED DUCT LOSS /100'"), it read
    -25.1% mean and -31.5% worst. This formula reads -2.5% mean, and on the
    rows the sheet prints to useful precision (AF >= 0.05) it matches to the
    printed digit. ductulator.com states Altshul-Tsal as its method; nothing
    ever justified the power-law, and its docstring claim of being calibrated
    to "10 in. at 910 FPM -> 0.099 (SMACNA 0.1 target)" does not survive
    contact with first principles, which give 0.127 at that point.

    Do not reintroduce the power-law. See Claude Code memory
    reference_rja_sp_loss_worksheet and reference_duct_friction_formula_gap.
    """
    if v_fpm <= 0 or d_h_in <= 0:
        return 0.0
    d_h_ft = d_h_in / 12.0
    v_fps  = v_fpm / 60.0
    re     = v_fps * d_h_ft / _NU_STD_FT2_S
    f      = duct_friction_factor(re, d_h_ft, eps_ft)
    if f <= 0.0:
        return 0.0
    dp_per_ft_lbf = f / d_h_ft * (AIR_DENSITY_LB_FT3 * v_fps ** 2) / (2.0 * _GRAVITY_FT_S2)
    return dp_per_ft_lbf * 100.0 / _IN_WG_PER_LBF_FT2


def fitting_family_name(elem):
    """Family name of a fitting, or '' if unreadable.

    Colin, 2026-09-24: family names ARE the right key for FITTINGS, because RJA
    uses the same standard content on every project. The no-family-names rule
    still applies to mechanical equipment and air terminals, which vary per job.

    Goes through the FamilySymbol rather than reading Element.Name, which throws
    under IronPython (see Claude Code memory reference_ironpython_revit_name).
    """
    try:
        sym = elem.Document.GetElement(elem.GetTypeId())
        if sym is not None:
            return sym.Family.Name
    except Exception:
        pass
    try:
        return elem.MEPModel.ConnectorManager and ''
    except Exception:
        return ''
    return ''


def connector_areas_ft2(elem):
    """Cross-sectional area (ft2) of every connector on a fitting, plus shape.

    Returns a list of (area_ft2, is_round). Empty list if nothing is readable.

    Revit reports Connector.Direction as Bidirectional on duct fittings, so this
    deliberately does NOT try to infer flow direction - only the traversal graph
    knows that. The caller orients these against the upstream duct.
    """
    out = []
    try:
        cm = elem.MEPModel.ConnectorManager
    except Exception:
        return out
    if cm is None:
        return out
    try:
        conns = list(cm.Connectors)
    except Exception:
        return out
    for c in conns:
        try:
            if c.Shape == ConnectorProfileType.Round:
                r = c.Radius
                out.append((math.pi * r * r, True))
            else:
                out.append((c.Width * c.Height, False))
        except Exception:
            continue
    return out


def transition_areas(elem, upstream_area_ft2):
    """Orient a transition's two connectors into (upstream, downstream) areas.

    A transition's own connectors carry both sizes, but not which end the air
    enters. This picks whichever connector is closest to the area of the duct the
    path arrived from as the upstream end, and the other as downstream.

    Returns (upstream_area, downstream_area), or (None, None) if the fitting does
    not present two readable connectors.
    """
    areas = [a for a, _r in connector_areas_ft2(elem)]
    if len(areas) < 2 or not upstream_area_ft2:
        return None, None
    areas.sort(key=lambda a: abs(a - upstream_area_ft2))
    return areas[0], areas[-1]


def fitting_is_round(elem):
    """True if a fitting's connectors are round. Used to pick the elbow C value."""
    shapes = [r for _a, r in connector_areas_ft2(elem)]
    if not shapes:
        return True
    return shapes.count(True) >= shapes.count(False)


def fitting_angle_deg(elem):
    """Turning angle of an elbow in degrees, or None if unreadable.

    Reads the family's 'Angle' instance parameter (internal radians), which the
    stock Rectangular Elbow - Mitered / Radius and Round Elbow families carry
    (live-checked 2026-10-23, 13 elbows, matched the connector geometry on
    all). Falls back to the angle between the two connectors' outward
    directions: a straight run reads 0, a 90 degree elbow 90.
    """
    eid = None
    try:
        eid = eid_int(elem.Id)
    except Exception:
        pass
    try:
        p = elem.LookupParameter('Angle')
        if p is not None and p.HasValue:
            a = math.degrees(p.AsDouble())
            if a > 0.0:
                log.info('fitting_angle_deg: %s Angle param %.1f deg', eid, a)
                return a
    except Exception as ex:
        log.info('fitting_angle_deg: %s Angle param unreadable: %s', eid, ex)
    try:
        conns = list(elem.MEPModel.ConnectorManager.Connectors)
        if len(conns) == 2:
            z0 = conns[0].CoordinateSystem.BasisZ
            z1 = conns[1].CoordinateSystem.BasisZ
            dot = max(-1.0, min(1.0, -z0.DotProduct(z1)))
            a = math.degrees(math.acos(dot))
            log.info('fitting_angle_deg: %s from connectors %.1f deg', eid, a)
            return a
    except Exception as ex:
        log.info('fitting_angle_deg: %s connectors unreadable: %s', eid, ex)
    log.info('fitting_angle_deg: %s NOT FOUND, priced as 90 deg', eid)
    return None


def _fitting_connectors(elem):
    """Connectors of a family instance fitting, [] if unreadable."""
    try:
        return list(elem.MEPModel.ConnectorManager.Connectors)
    except Exception:
        return []


def elbow_geometry(elem):
    """What the ASHRAE elbow tables need, or None if unreadable.

    Returns {'round': bool, 'd_in', 'w_in', 'h_in', 'r_in', 'angle'}.
    Live checked 2026-10-23 on 5 rect elbows, a vertical turn included: the
    connector BasisX (its Width) always lies in the plane of the turn, so W is
    Duct Width and H is Duct Height, as CR3-1 and CR3-6 define them. r is the
    family's 'Center Radius' (centerline), so r/W on a '1.5 W' type is 1.5.
    """
    eid = None
    try:
        eid = eid_int(elem.Id)
    except Exception:
        pass
    conns = _fitting_connectors(elem)
    if not conns:
        log.info('elbow_geometry: %s no connectors, NOT FOUND', eid)
        return None
    c0 = conns[0]
    out = {'angle': fitting_angle_deg(elem), 'r_in': None,
           'round': False, 'd_in': None, 'w_in': None, 'h_in': None}
    try:
        if c0.Shape == ConnectorProfileType.Round:
            out['round'] = True
            out['d_in'] = c0.Radius * 24.0
        else:
            w, h = c0.Width * 12.0, c0.Height * 12.0
            if len(conns) == 2:
                n = c0.CoordinateSystem.BasisZ.CrossProduct(
                    conns[1].CoordinateSystem.BasisZ)
                if not n.IsZeroLength() and abs(
                        c0.CoordinateSystem.BasisX.DotProduct(n.Normalize())) > 0.5:
                    w, h = h, w      # Width lies across the turn: swap
            out['w_in'], out['h_in'] = w, h
    except Exception as ex:
        log.info('elbow_geometry: %s connector size unreadable: %s', eid, ex)
        return None
    try:
        p = elem.LookupParameter('Center Radius')
        if p is not None and p.HasValue and p.AsDouble() > 0:
            out['r_in'] = p.AsDouble() * 12.0
    except Exception:
        pass
    log.info('elbow_geometry: %s %r', eid, out)
    return out


def elbow_turn_normal(elem):
    """The normal of an elbow's turn plane, a unit (x, y, z), or None.

    The cross product of its two connectors' BasisZ, as elbow_geometry
    reads the plane of the turn. Two elbows whose normals are not parallel
    turn in different planes (fan_system_effect.swirl_pair)."""
    eid = None
    try:
        eid = eid_int(elem.Id)
    except Exception:
        pass
    conns = _fitting_connectors(elem)
    if len(conns) != 2:
        log.info('elbow_turn_normal: %s has %d connectors, NOT FOUND', eid, len(conns))
        return None
    try:
        n = conns[0].CoordinateSystem.BasisZ.CrossProduct(conns[1].CoordinateSystem.BasisZ)
        if n.IsZeroLength():
            log.info('elbow_turn_normal: %s connectors parallel, NOT FOUND', eid)
            return None
        n = n.Normalize()
    except Exception as ex:
        log.info('elbow_turn_normal: %s connectors unreadable: %s', eid, ex)
        return None
    log.info('elbow_turn_normal: %s (%.2f, %.2f, %.2f)', eid, n.X, n.Y, n.Z)
    return (n.X, n.Y, n.Z)


def transition_geometry(elem):
    """Both ends of a transition and its included angle, or None.

    Returns [(area_ft2, shape, w_in, h_in, origin), (...)] in connector order
    and theta_deg: the included angle between opposite walls, the larger of
    the two side pairs (SR4-1 / SD4-2 "theta is larger of theta1 and theta2"),
    from the two connector origins and sizes, so no family parameter is
    needed. A round end is compared on its diameter. Coincident ends (no
    length) read as an abrupt 180 deg change.
    """
    conns = _fitting_connectors(elem)
    if len(conns) != 2:
        return None, None
    ends = []
    try:
        for c in conns:
            if c.Shape == ConnectorProfileType.Round:
                d = c.Radius * 24.0
                ends.append((math.pi * c.Radius * c.Radius, 'round', d, d, c.Origin))
            else:
                ends.append((c.Width * c.Height, 'rect', c.Width * 12.0,
                             c.Height * 12.0, c.Origin))
        length_in = ends[0][4].DistanceTo(ends[1][4]) * 12.0
    except Exception as ex:
        log.info('transition_geometry: unreadable: %s', ex)
        return None, None
    if length_in < 0.01:
        return ends, 180.0
    dw = abs(ends[0][2] - ends[1][2]) / 2.0
    dh = abs(ends[0][3] - ends[1][3]) / 2.0
    theta = 2.0 * math.degrees(math.atan(max(dw, dh) / length_in))
    return ends, theta


def tap_positions_ft(duct, from_id):
    """Distance in feet of each tap on an unbroken main from the duct's end
    joined to node from_id (the walk's parent: the unit side).

    A Revit tap adds a ConnectorType.Curve connector to the main duct, sitting
    on the centerline at the tap (live checked 2026-10-23, ducts 3681405 and
    3713669). Returns {tap element int id: feet}, or {} when the duct end
    facing from_id cannot be found (taps then keep the unordered pricing).
    """
    try:
        curve = duct.Location.Curve
        conns = list(duct.ConnectorManager.Connectors)
    except Exception:
        return {}
    start = None
    taps = []
    for c in conns:
        owners = []
        try:
            for r in c.AllRefs:
                o = r.Owner
                if o is not None and o.Id != duct.Id and not isinstance(o, MEPSystem):
                    owners.append(eid_int(o.Id))
        except Exception:
            continue
        try:
            is_curve = c.ConnectorType == ConnectorType.Curve
        except Exception:
            is_curve = False
        if is_curve:
            for o in owners:
                taps.append((o, c.Origin))
        elif from_id in owners:
            start = c.Origin
    if start is None:
        log.info('tap_positions_ft: duct %s end toward %s NOT FOUND',
                 eid_int(duct.Id), from_id)
        return {}
    p0 = curve.Project(start).Parameter
    out = {}
    for tid, origin in taps:
        try:
            out[tid] = abs(curve.Project(origin).Parameter - p0)
        except Exception:
            continue
    return out


def outward_order(root_ids, nodes, children, downstream, positions=tap_positions_ft):
    """[node id] in the order an engineer follows the ductwork, from the unit
    out (Colin, 2026-12-23: numbering starts at the unit, not at the reds).

    At a unit: supply, then return, then exhaust, then the rest. Along an
    unbroken main: each tap by its distance from the unit side end, then the
    duct's end. At any other split: the side serving fewer terminals first
    (the branch), then the one the main carries on in. A branch is followed
    to its end before the main goes on.

    downstream: {node id: set of terminal ids}."""
    rank = {'Supply Air': 0, 'Return Air': 1, 'Exhaust Air': 2}
    out, seen = [], set()
    for rid in root_ids:
        stack = [(rid, None)]
        while stack:
            nid, parent = stack.pop()
            if nid in seen:
                continue
            seen.add(nid)
            out.append(nid)
            kids = children.get(nid, [])
            if not kids:
                continue
            elem = nodes.get(nid)
            at, cls = {}, {}
            if len(kids) > 1 and elem is not None:
                if is_duct(elem):
                    at = positions(elem, parent)
                elif is_equipment(elem):
                    cls = dict((c, rank.get(_branch_sys_class(c, nodes, children), 3))
                               for c in kids)
            kids = sorted(kids, key=lambda c: (
                cls.get(c, 0), at.get(c, float('inf')),
                len(downstream.get(c, ())), c))
            stack.extend((c, nid) for c in reversed(kids))
    return out


def tap_joins_duct_end(duct, tap_id):
    """Is tap tap_id joined at one of the duct's END connectors (the duct
    runs into the tap, as a unit duct teed into the side of a main), rather
    than hosted on its side through a Curve connector? Colin, 2026-11-11.
    False when the connectors cannot be read (logged)."""
    try:
        conns = list(duct.ConnectorManager.Connectors)
    except Exception as ex:
        log.info('tap_joins_duct_end: duct connectors NOT FOUND (%s)', ex)
        return False
    for c in conns:
        try:
            if c.ConnectorType != ConnectorType.End:
                continue
            for r in c.AllRefs:
                o = r.Owner
                if o is not None and eid_int(o.Id) == tap_id:
                    return True
        except Exception:
            continue
    return False


def takeoff_child_ids(node_id, nodes, children):
    """Child node ids of `node_id` that are take-off / tap fittings.

    A Revit tap is a TWO-connector in-line stub hanging off an UNBROKEN main, so
    every tap on a main duct shows up as a child of that duct in the traversal
    (verified on Grantham 4 MP, 2026-09-24). That is what makes the worksheet's
    "MAIN DUCT PRESSURE DROP @ TAKE-OFF" countable at all: there is no element on
    the main to find, so the taps hanging off it get counted instead.
    """
    out = []
    for cid in children.get(node_id, []):
        elem = nodes.get(cid)
        if elem is None or not is_fitting(elem):
            continue
        if fitting_tables.classify_fitting(fitting_family_name(elem)) == 'takeoff':
            out.append(cid)
    return out


def main_end_reaches_tap(node_id, nodes, children, max_steps=40):
    """Does the run below this duct reach a tap before the terminal? Walked
    down the single chain of ducts and non tap fittings (elbows,
    transitions, offsets). True means this piece is the end of a main past
    its next to last tap, the branch starts at the tap further down (Colin,
    2026-11-11, TB-M18: 6x12 piece, elbow, then the last tap). Logged."""
    nid = node_id
    for _ in range(max_steps):
        if takeoff_child_ids(nid, nodes, children):
            log.info('main_end_reaches_tap: %s reaches a tap at %s', node_id, nid)
            return True
        nxt = [c for c in children.get(nid, [])
               if nodes.get(c) is not None
               and (is_duct(nodes[c]) or is_fitting(nodes[c]))]
        if len(nxt) != 1:
            return False
        elem = nodes[nxt[0]]
        if is_fitting(elem) and fitting_tables.classify_fitting(
                fitting_family_name(elem)) == 'takeoff':
            return False      # this run leaves through the tap: a branch
        nid = nxt[0]
    log.info('main_end_reaches_tap: %s walk stopped after %d steps', node_id, max_steps)
    return False


def duct_continues_past(node_id, nodes, children):
    """Does a duct carry on into another DUCT downstream?

    False means the main terminates here, which is the worksheet's "END OF MAIN
    BRANCH" case and swaps the take-off C (supply 0.98 -> 0.54, exhaust
    0.76 -> 3.63, a big swing on the exhaust side).
    """
    for cid in children.get(node_id, []):
        elem = nodes.get(cid)
        if elem is not None and is_duct(elem):
            return True
    return False


def duct_is_capped(node_id, nodes, children):
    """Does a duct end in an end cap fitting?

    A capped main runs on past its last tap to the cap, so the last tap is a
    real side tap, priced from the tap table, not a turn into the branch
    (Colin, 2026-11-05, TB-M10C)."""
    for cid in children.get(node_id, []):
        elem = nodes.get(cid)
        if elem is None or not is_fitting(elem):
            continue
        if fitting_tables.classify_fitting(fitting_family_name(elem)) == 'endcap':
            return True
    return False


def duct_has_open_end(duct):
    """Is an END connector of this duct joined to nothing (no cap, no duct,
    no fitting)? False when the connectors cannot be read (logged)."""
    try:
        conns = list(duct.ConnectorManager.Connectors)
    except Exception as ex:
        log.info('duct_has_open_end: duct connectors NOT FOUND (%s)', ex)
        return False
    for c in conns:
        try:
            if c.ConnectorType == ConnectorType.End and not c.IsConnected:
                return True
        except Exception as ex:
            log.info('duct_has_open_end: connector unreadable (%s)', ex)
    return False


def open_main_ends(downstream, nodes, children):
    """[duct id] of every duct that carries air on to a terminal and still
    has an open end: a main with its end cap missing (Colin, 2026-12-23,
    TB-M01 exhaust main 3692498).

    downstream: {node id: set of terminal ids} for one unit connection
    (compute_downstream_terminal_ids). A duct with no terminal below it is
    already gray, and a fan discharge ends open on purpose (its caller
    leaves those roots out)."""
    out = []
    for nid in sorted(downstream):
        elem = nodes.get(nid)
        if (elem is None or not downstream[nid] or not is_duct(elem)
                or not children.get(nid)):
            continue
        if duct_has_open_end(elem):
            out.append(nid)
    log.info('open_main_ends: %d found %s', len(out), out)
    return out


def open_end_text(duct_id, sys_class, size):
    """The WARNING for one open main end."""
    return ('WARNING: duct %s (%s) has an open end. Cap it. Air can enter or '
            'leave there, and the airflow and static pressure here do not '
            'count it.' % (duct_id, ' '.join(
                str(x) for x in (sys_class, size) if x) or 'size unread'))


def _duct_length_ft(duct):
    """Duct centerline length in feet (Revit internal units). 0.0 if unavailable."""
    try:
        curve = duct.Location.Curve
        if curve is not None:
            return curve.Length
    except Exception:
        pass
    return 0.0


def _duct_d_h_in(duct):
    """Hydraulic diameter in inches from duct element parameters. 0 if unavailable."""
    d = duct.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
    if d is not None and d.AsDouble() > 0:
        return d.AsDouble() * 12.0   # ft → in
    w = duct.get_Parameter(BuiltInParameter.RBS_CURVE_WIDTH_PARAM)
    h = duct.get_Parameter(BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
    if w is not None and h is not None and w.AsDouble() > 0 and h.AsDouble() > 0:
        w_in = w.AsDouble() * 12.0
        h_in = h.AsDouble() * 12.0
        return 4.0 * w_in * h_in / (2.0 * (w_in + h_in))
    return 0.0


# ── branch diffuser check ────────────────────────────────────────────────────
#
# Everything a branch duct (a run feeding exactly one terminal) is judged on
# lives below, so the pushbutton only has to call branch_diffuser_check() and
# render the answer. Mains are untouched by any of this — they keep the
# FIRM_DEFAULTS velocity/friction check.

# Which published table applies, by (diffuser category, terminal system
# classification). Return and Exhaust share one published dataset.
#
# Outside Air and Transfer Air are deliberately absent: the design standard
# publishes no diffuser capacity table for either, so a terminal classified
# that way comes back "cannot check" rather than being quietly judged against
# a table that was never meant for it.
_BRANCH_TABLES = {
    ('ceiling',  'Supply Air'):   diffuser_tables.CEILING_SUPPLY_NECK_TABLE,
    ('ceiling',  'Return Air'):   diffuser_tables.CEILING_RETURN_EXHAUST_NECK_TABLE,
    ('ceiling',  'Exhaust Air'):  diffuser_tables.CEILING_RETURN_EXHAUST_NECK_TABLE,
    ('sidewall', 'Supply Air'):   diffuser_tables.SIDEWALL_SUPPLY_TABLE,
    ('sidewall', 'Return Air'):   diffuser_tables.SIDEWALL_RETURN_EXHAUST_TABLE,
    ('sidewall', 'Exhaust Air'):  diffuser_tables.SIDEWALL_RETURN_EXHAUST_TABLE,
}


class BranchDiffuserResult(object):
    """One branch duct's verdict from branch_diffuser_check().

    status is 'GREEN', 'RED' or 'GRAY' — never YELLOW. There is no tolerance
    band on a size match: a branch duct either is at least the size the
    diffuser connects with or it is not. GRAY means the published data does
    not cover this selection, which is a real third answer and must not be
    rendered as a pass.

    Field roles, since several of them look interchangeable and are not:
      diffuser_size  what the diffuser itself connects with (its own neck/face)
      installed_size what the branch duct actually is
      required_size  what the branch duct should be — the larger of the size
                     the CFM demands and the size the diffuser connects with
    """

    def __init__(self):
        self.status           = 'GRAY'
        self.reason           = ''
        self.category         = None    # 'ceiling' / 'sidewall' / 'slot' / None
        self.sys_class        = 'Unknown'
        self.cfm              = 0.0
        self.diffuser_size    = '-'
        self.installed_size   = '-'
        self.required_size    = '-'
        self.diffuser_max_cfm = None    # published capacity of the installed diffuser


def _ge_in(a, b):
    """a >= b for inch dimensions, tolerant of Revit float noise. Both sides
    are nominal-snapped before they get here, so the tolerance only has to
    absorb representation error, never a real half-size difference."""
    return float(a) >= float(b) - diffuser_tables.SIZE_TOL_IN


# Text parameter the auto-sizing families fill when the Flow is past the Type's
# Max CFM (Smart Diffuser Family over-capacity warning). Blank means in range.
_SIZING_WARNING_PARAM = 'Sizing Warning'


def is_auto_sizing_diffuser(elem):
    """True when the terminal is one of RJA's CFM auto-sizing families, read
    from the Sizing Warning instance parameter all seven carry (confirmed live
    2026-10-22). A parameter, not a family name. Any other diffuser is not
    trusted to size itself, so its branch gets the main duct check (Colin,
    2026-10-22)."""
    for holder in (elem, getattr(elem, 'Symbol', None)):
        if holder is None:
            continue
        try:
            if holder.LookupParameter(_SIZING_WARNING_PARAM) is not None:
                return True
        except Exception:
            continue
    return False


_MODULE_PARAMS = ('Diffuser Width', 'Diffuser Height')


def ceiling_module_in(elem):
    """(width_in, height_in) of a ceiling diffuser's face module, or
    (None, None).

    Read from the RJA auto sizing families' Type parameters "Diffuser Width"
    and "Diffuser Height" (confirmed live 2026-11-02 on the 12x12, 24x12 and
    24x24 Types), parameters, not names. A non RJA family without them reads
    (None, None) and is judged on the 24x24 table."""
    tid = None
    try:
        tid = eid_int(elem.Id)
    except Exception:
        pass
    vals = []
    for name in _MODULE_PARAMS:
        val = None
        for holder in (elem, getattr(elem, 'Symbol', None)):
            if holder is None:
                continue
            try:
                p = holder.LookupParameter(name)
                if p is not None and p.HasValue and p.AsDouble() > 0:
                    val = _nominal_even_in(p.AsDouble() * 12.0)
                    break
            except Exception as ex:
                log.info('ceiling_module_in: terminal %s %s unreadable: %s', tid, name, ex)
        vals.append(val)
    if None in vals:
        log.info('ceiling_module_in: terminal %s module NOT FOUND, 24x24 table used', tid)
        return None, None
    log.info('ceiling_module_in: terminal %s module %sx%s', tid, vals[0], vals[1])
    return vals[0], vals[1]


def _slot_branch_check(res, terminal_elem, geom, installed_branch_size, tid):
    """Branch to an auto-sized linear slot diffuser (Colin, 2026-10-22).

    The design standard publishes no neck table for slots, and the slot
    family sizes its own round inlet, so the family is trusted the same way
    the ceiling and sidewall tables are: (a) the diffuser passes unless its
    Sizing Warning text is filled, and (b) the branch duct must be at least
    the inlet diameter. No velocity or friction verdict, like every branch.
    (c) Colin, 2026-11-09: the slot's Flow is judged against the slot table
    for its own length and slot count (diffuser_tables.slot_max_cfm), a
    consistency check on the family. Over it is RED stating the table
    capacity (no size named, 2026-11-12) or 'Max CFM reached, split slot'. A length
    or count that is unreadable or not in the table skips (c), logged.
    """
    res.sys_class = terminal_sys_class(terminal_elem)
    if geom[0] != 'round' or not geom[1]:
        res.status = 'GRAY'
        res.reason = 'Cannot check: slot inlet unreadable'
        log.warning('branch_diffuser_check: slot id=%s NOT CHECKED, inlet %s', tid, geom[0])
        return res
    inlet_dia = geom[1]
    res.diffuser_size = diffuser_tables.round_size_label(inlet_dia)
    res.required_size = res.diffuser_size

    warning = ''
    for holder in (terminal_elem, getattr(terminal_elem, 'Symbol', None)):
        if holder is None:
            continue
        try:
            p = holder.LookupParameter(_SIZING_WARNING_PARAM)
        except Exception:
            p = None
        if p is not None:
            warning = (p.AsString() or '').strip()
            break
    diffuser_ok = not warning

    # (c) the slot table for its own length and slot count (Colin, 2026-11-09)
    table_fail = None
    is_supply = res.sys_class == 'Supply Air'
    length_in, count = slot_length_count(terminal_elem)
    max_cfm = (diffuser_tables.slot_max_cfm(is_supply, length_in, count)
               if (length_in and count) else None)
    if max_cfm is None:
        log.warning('branch_diffuser_check: slot id=%s table check skipped, length %s '
                    'count %s not in the %s slot table', tid, length_in, count,
                    'supply' if is_supply else 'return')
    elif res.cfm > max_cfm + 1e-6:
        fit = diffuser_tables.slot_fit(is_supply, length_in, count, res.cfm)
        here = diffuser_tables.slot_label(length_in, count)
        if fit is None:
            table_fail = 'Max CFM reached, split slot'
            res.required_size = 'Split slot'
        else:
            res.required_size = diffuser_tables.slot_label(fit[0], fit[1])
            table_fail = 'Slot over table capacity (%s max %d CFM)' % (
                here, max_cfm)   # no size named (Colin, 2026-11-12)
        log.info('branch_diffuser_check: slot id=%s %.0f cfm over %s max %d -> %s',
                 tid, res.cfm, here, max_cfm, table_fail)

    branch_ok = None
    if installed_branch_size is None:
        unverified = 'branch duct size unreadable'
    elif isinstance(installed_branch_size, (tuple, list)):
        res.installed_size = diffuser_tables.rect_size_label(
            installed_branch_size[0], installed_branch_size[1])
        unverified = 'rect duct on round inlet'
    else:
        duct_dia = float(installed_branch_size)
        res.installed_size = diffuser_tables.round_size_label(duct_dia)
        branch_ok = _ge_in(duct_dia, inlet_dia)
        unverified = ''

    if table_fail and branch_ok is False:
        res.status, res.reason = 'RED', table_fail + ', branch undersized'
    elif table_fail:
        res.status, res.reason = 'RED', table_fail
    elif not diffuser_ok and branch_ok is False:
        res.status, res.reason = 'RED', 'Diffuser + branch undersized'
    elif not diffuser_ok:
        res.status, res.reason = 'RED', 'Diffuser undersized for CFM'
    elif branch_ok is False:
        res.status, res.reason = 'RED', 'Branch smaller than diffuser'
    elif branch_ok is None:
        res.status, res.reason = 'GRAY', 'Cannot check: ' + unverified
    else:
        res.status, res.reason = 'GREEN', 'BRANCH DUCTING SIZED OFF DIFFUSER'
    log.info('branch_diffuser_check: slot id=%s inlet=%s installed=%s warning=%r -> %s %s',
             tid, res.diffuser_size, res.installed_size, warning, res.status, res.reason)
    return res


def branch_diffuser_check(terminal_elem, terminal_cfm, installed_branch_size):
    """Judge one branch duct against the published diffuser tables.

    Two independent parts, both of which must pass for GREEN:

      (a) Diffuser adequacy — is the diffuser's own installed neck/face big
          enough for its own Flow, per the design standard? This is checked
          against diffuser_tables rather than against the family's own sizing
          formula on purpose; see that module's docstring.

      (b) Branch duct match — is the installed duct at least as big as the
          connection the diffuser presents? Sidewall grilles are matched
          dimension-to-dimension because RJA matches the grille's rectangular
          size to the connecting ductwork directly, not through an
          area-equivalent adapter calculation.

    Either part failing is RED, with a reason naming which. Either part being
    unverifiable (a size the standard does not publish, an unreadable duct
    size) is GRAY with a reason naming what could not be read — except where
    the other part outright fails, in which case the real failure wins.

    Oversize is never checked or reported on a branch: one fed by the
    auto-sizing diffuser family is routed back to whatever size the diffuser
    computed, so it should not occur.

    Args:
        terminal_elem:  the OST_DuctTerminal element at the end of the branch.
        terminal_cfm:   that terminal's Flow in CFM (already unit-converted).
        installed_branch_size: the branch duct's size as returned by
            duct_installed_size_in() — a number for round, a (w_in, h_in)
            sequence for rectangular, or None if unreadable.

    Returns:
        BranchDiffuserResult. Never raises for bad model data; unreadable
        inputs come back GRAY with a reason.
    """
    res = BranchDiffuserResult()
    tid = eid_int(terminal_elem.Id)
    try:
        res.cfm = float(terminal_cfm)
    except (TypeError, ValueError):
        res.cfm = 0.0

    geom         = terminal_connector_geometry(terminal_elem)
    kind         = geom[0]
    # Same classifier the caller used, so a slot or round sidewall can never
    # be re-read here as a ceiling diffuser from its round neck.
    res.category = classify_diffuser_branch(terminal_elem)

    if res.category == 'slot':
        return _slot_branch_check(res, terminal_elem, geom, installed_branch_size, tid)

    if res.category not in ('ceiling', 'sidewall'):
        res.status = 'GRAY'
        res.reason = 'Cannot classify diffuser'
        log.warning('branch_diffuser_check: terminal id=%s NOT CHECKED — '
                    'connector shape %s maps to category %s', tid, kind, res.category)
        return res

    res.sys_class = terminal_sys_class(terminal_elem)
    table = _BRANCH_TABLES.get((res.category, res.sys_class))
    if table is None:
        res.status = 'GRAY'
        res.reason = 'No table for {}'.format(res.sys_class)
        log.warning('branch_diffuser_check: terminal id=%s NOT CHECKED — no published '
                    '%s table for system class "%s"', tid, res.category, res.sys_class)
        return res

    # Tri-state on purpose: True = passed, False = failed, None = could not be
    # determined. Collapsing None into either of the other two is exactly the
    # silent-failure this codebase forbids.
    diffuser_ok = None
    branch_ok   = None
    unverified  = []
    over_max    = False   # Flow above the largest size in the table

    if res.category == 'ceiling':
        # The module's own bands (Colin, 2026-11-02): a 12x12 runs its last
        # neck to its cap, one cfm past the 24x24 row for the same neck.
        mod_w, mod_h = ceiling_module_in(terminal_elem)
        table        = diffuser_tables.ceiling_module_table(table, mod_w, mod_h)
        neck_dia          = geom[1]
        res.diffuser_size = diffuser_tables.round_size_label(neck_dia)

        # (a) is the neck big enough for its own CFM
        res.diffuser_max_cfm = diffuser_tables.max_cfm_for_diameter(table, neck_dia)
        if res.diffuser_max_cfm is None:
            unverified.append('{} neck not in table'.format(res.diffuser_size))
        else:
            diffuser_ok = res.cfm <= res.diffuser_max_cfm

        # Required size — the larger of what the CFM demands and what the
        # diffuser physically connects with. Both constraints bind the branch
        # duct at once, so showing only one of them would understate it.
        min_dia = diffuser_tables.min_diameter_for_cfm(table, res.cfm)
        if min_dia is None:
            over_max = True
            res.required_size = '>{}'.format(diffuser_tables.round_size_label(
                diffuser_tables.largest_diameter(table)))
        else:
            res.required_size = diffuser_tables.round_size_label(
                max(min_dia, neck_dia))

        # (b) is the branch duct at least the neck size
        if installed_branch_size is None:
            unverified.append('branch duct size unreadable')
        elif isinstance(installed_branch_size, (tuple, list)):
            res.installed_size = diffuser_tables.rect_size_label(
                installed_branch_size[0], installed_branch_size[1])
            unverified.append('rect duct on round neck')
        else:
            duct_dia          = float(installed_branch_size)
            res.installed_size = diffuser_tables.round_size_label(duct_dia)
            branch_ok          = _ge_in(duct_dia, neck_dia)

    else:   # sidewall
        face_w, face_h = geom[1], geom[2]
        res.diffuser_size = diffuser_tables.rect_size_label(face_w, face_h)

        # (a) is the face big enough for its own CFM
        face_row = diffuser_tables.sidewall_row(table, face_w, face_h)
        if face_row is None:
            near, _exact = diffuser_tables.nearest_sidewall_row(table, face_w, face_h)
            unverified.append('{} face not in table (nearest {})'.format(
                res.diffuser_size, diffuser_tables.row_size_label(near)))
        else:
            res.diffuser_max_cfm = face_row[2]
            diffuser_ok = res.cfm <= res.diffuser_max_cfm

        # Required size — same "larger of the two binding constraints" rule as
        # the round case, compared by face area since the published rows span
        # three aspect ratios and are not comparable dimension-by-dimension.
        min_row = diffuser_tables.min_row_for_cfm(table, res.cfm)
        if min_row is None:
            over_max = True
            res.required_size = '>{}'.format(diffuser_tables.row_size_label(
                diffuser_tables.largest_sidewall_row(table)))
        elif face_row is not None and (face_row[0] * face_row[1]) > (min_row[0] * min_row[1]):
            res.required_size = diffuser_tables.row_size_label(face_row)
        else:
            res.required_size = diffuser_tables.row_size_label(min_row)

        # (b) is the branch duct at least the face size
        if installed_branch_size is None:
            unverified.append('branch duct size unreadable')
        elif not isinstance(installed_branch_size, (tuple, list)):
            res.installed_size = diffuser_tables.round_size_label(
                float(installed_branch_size))
            unverified.append('round duct on rect face')
        else:
            duct_w, duct_h     = installed_branch_size[0], installed_branch_size[1]
            res.installed_size = diffuser_tables.rect_size_label(duct_w, duct_h)
            # Either orientation counts. A grille and its duct can legitimately
            # be modelled with width and height swapped relative to each other,
            # and this check is about whether the duct is big enough, not about
            # which way round it was drawn — a genuine orientation problem shows
            # up in the separate diffuser/duct height clearance check instead.
            direct  = _ge_in(duct_w, face_w) and _ge_in(duct_h, face_h)
            flipped = _ge_in(duct_w, face_h) and _ge_in(duct_h, face_w)
            branch_ok = direct or flipped

    # Compose the verdict. A real failure always beats an unverifiable half:
    # not being able to check the diffuser does not excuse an undersized duct.
    # Over the largest published size no neck or face carries the Flow: the
    # diffuser has to be split (Colin, 2026-11-02). No size is named (Colin,
    # 2026-11-12: a check tool, the engineer picks the size).
    if over_max:
        res.status = 'RED'
        res.reason = 'Max CFM reached, split diffuser'
    elif diffuser_ok is False and branch_ok is False:
        res.status = 'RED'
        res.reason = 'Diffuser + branch undersized'
    elif diffuser_ok is False:
        res.status = 'RED'
        res.reason = 'Diffuser undersized for CFM'
    elif branch_ok is False:
        res.status = 'RED'
        res.reason = 'Branch smaller than diffuser'
    elif diffuser_ok is None or branch_ok is None:
        res.status = 'GRAY'
        res.reason = 'Cannot check: ' + '; '.join(unverified)
    else:
        res.status = 'GREEN'
        # A passing branch states WHY it passed rather than leaving Reason
        # blank: a branch is never judged on velocity or friction, so a reader
        # seeing its (real, printed) FPM next to an empty Reason would assume
        # the velocity limit is what cleared it. Colin, 2026-09-24.
        res.reason = 'BRANCH DUCTING SIZED OFF DIFFUSER'

    log.info('branch_diffuser_check: terminal id=%s cat=%s class=%s cfm=%.0f '
             'diffuser=%s installed=%s required=%s -> %s %s',
             tid, res.category, res.sys_class, res.cfm, res.diffuser_size,
             res.installed_size, res.required_size, res.status, res.reason)
    return res


# ── find AHU from any connected element ─────────────────────────────────────
def find_ahu(elem):
    """Return (ahu_element, method_used) or (None, reason_string)."""
    # Direct .MEPSystem property (works on Duct)
    try:
        sys = elem.MEPSystem
        if sys is not None:
            base = sys.BaseEquipment
            if base is not None:
                log.info('find_ahu: found via MEPSystem.BaseEquipment id=%s', eid_int(base.Id))
                return base, 'MEPSystem.BaseEquipment'
    except Exception as ex:
        log.debug('find_ahu MEPSystem attempt failed: %s', ex)

    # Via connectors (terminals, fittings, equipment)
    cm = _connector_manager(elem)
    if cm is not None:
        for conn in cm.Connectors:
            try:
                if conn.Domain != Domain.DomainHvac:
                    continue
                sys = conn.MEPSystem
                if sys is None:
                    continue
                base = sys.BaseEquipment
                if base is not None:
                    log.info('find_ahu: found via connector MEPSystem id=%s', eid_int(base.Id))
                    return base, 'connector.MEPSystem.BaseEquipment'
            except Exception:
                continue

    log.warning('find_ahu: no base equipment found on element id=%s', eid_int(elem.Id))
    return None, 'no base equipment found'


def _peek_branch_class(start_elem, exclude_id, max_hops=2):
    """Classify a branch WITHOUT adding anything to the traversal graph —
    used to decide whether to prune it before ever visiting it. Walks up to
    max_hops connector-hops from start_elem (skipping exclude_id, the node
    we're branching away from) looking for the first duct/terminal with a
    resolvable system classification. Returns None if nothing classified is
    found within the hop limit."""
    seen = set([exclude_id])
    frontier = [start_elem]
    hops = 0
    while frontier and hops <= max_hops:
        nxt = []
        for e in frontier:
            eid = eid_int(e.Id)
            if eid in seen:
                continue
            seen.add(eid)
            cls = elem_sys_class(e)
            if cls is not None:
                return cls
            cm = _connector_manager(e)
            if cm is None:
                continue
            for conn in cm.Connectors:
                try:
                    if conn.Domain != Domain.DomainHvac:
                        continue
                except Exception:
                    continue
                for ref in conn.AllRefs:
                    try:
                        owner = ref.Owner
                        oid   = eid_int(owner.Id)
                        if oid in seen:
                            continue
                        nxt.append(owner)
                    except Exception:
                        continue
        frontier = nxt
        hops += 1
    return None


# ── BFS traversal ────────────────────────────────────────────────────────────
def traverse(root, allowed_ids=None, equipment_level=False):
    """BFS outward through all HVAC connectors from root.

    allowed_ids: optional set of int element IDs.  When provided the BFS will
    only visit nodes whose ID is in this set.  Use this to re-root the tree
    after a first undirected pass without re-traversing the full model.

    equipment_level: when True, any branch found while expanding a
    mechanical equipment node (VAV, FCU, AHU, ...) is pruned — not visited,
    not sized, not reported — if either:
      (a) it classifies as 'Outside Air' (any direction), or
      (b) it classifies as 'Supply Air' AND flows INTO the equipment
          (Connector.Direction == In) — the upstream trunk connection back
          toward an AHU/source.
    Classification is resolved via a short connector-hop peek
    (_peek_branch_class) before the branch is ever added to the graph, so
    pruned branches never touch nodes/children/cfm_map. Return Air is never
    pruned by (b) even though it's also typically an 'In' connector — RA is
    part of equipment-level scope by design (a box's own local return).
    Exhaust Air is unaffected either way.

    This means: rooting directly at one or more pieces of equipment (rather
    than at a shared AHU) with equipment_level=True never walks back
    upstream past that equipment — only that equipment's own Supply
    discharge and Return branches are traversed. When equipment is instead
    reached mid-tree from an AHU root, rule (b) is naturally inert (the
    upstream connector is already in `visited` by the time it's reached, so
    it's never re-evaluated) — equipment_level only changes behavior for
    equipment used AS the root.

    Returns:
        nodes    dict  int_id -> element
        children dict  int_id -> [child_int_ids]  (directed away from root)
        log_lines list of strings for diagnostic output
    """
    nodes    = {}
    children = {}
    visited  = set()
    log_lines = []

    root_id = eid_int(root.Id)
    visited.add(root_id)
    nodes[root_id]    = root
    children[root_id] = []
    log_lines.append('ROOT  id={} cat={}'.format(root_id, _cat_id(root)))

    queue = [root]
    skipped = 0
    pruned_oa = 0
    pruned_upstream = 0

    while queue:
        elem = queue.pop(0)
        eid  = eid_int(elem.Id)
        cm   = _connector_manager(elem)
        if cm is None:
            skipped += 1
            continue
        elem_is_equip = is_equipment(elem)
        for conn in cm.Connectors:
            try:
                if conn.Domain != Domain.DomainHvac:
                    continue
            except Exception:
                continue
            for ref in conn.AllRefs:
                try:
                    owner    = ref.Owner
                    owner_id = eid_int(owner.Id)
                    if owner_id in visited:
                        continue
                    # When re-rooting, stay within the already-known node set
                    if allowed_ids is not None and owner_id not in allowed_ids:
                        continue
                    if equipment_level and elem_is_equip:
                        branch_cls = _peek_branch_class(owner, eid)
                        if branch_cls == 'Outside Air':
                            pruned_oa += 1
                            log_lines.append(
                                '  PRUNED OA branch id={} parent={} '
                                '(equipment-level mode)'.format(owner_id, eid))
                            continue
                        if vav_checks.is_supply_class(branch_cls):
                            try:
                                conn_dir = conn.Direction
                            except Exception:
                                conn_dir = None
                            if conn_dir == FlowDirectionType.In:
                                pruned_upstream += 1
                                log_lines.append(
                                    '  PRUNED upstream Supply Air branch id={} parent={} '
                                    '(equipment-level mode — never goes upstream)'
                                    .format(owner_id, eid))
                                continue
                    visited.add(owner_id)
                    nodes[owner_id]    = owner
                    children[owner_id] = []
                    children[eid].append(owner_id)
                    queue.append(owner)
                    log_lines.append(
                        '  FOUND id={} cat={} parent={}'.format(owner_id, _cat_id(owner), eid))
                except Exception as ex:
                    log_lines.append('  CONNECTOR ERROR: {}'.format(str(ex)))
                    continue

    if skipped:
        log_lines.append('Skipped {} elements with no ConnectorManager.'.format(skipped))
    if pruned_oa:
        log_lines.append(
            'Pruned {} Outside Air branch(es) at equipment (equipment-level mode).'
            .format(pruned_oa))
    if pruned_upstream:
        log_lines.append(
            'Pruned {} upstream Supply Air branch(es) at equipment (equipment-level mode).'
            .format(pruned_upstream))

    return nodes, children, log_lines


# ── post-order CFM accumulation (iterative) ──────────────────────────────────
def _upward_children(nid, root_id, nodes, children, parents):
    """Children of nid whose flow and terminals count toward nid's own total.

    Every child, except at NON-ROOT equipment: there only the children on the
    same side as the class the walk entered it from (vav_checks
    .counted_children). A fan powered box entered from a supply duct passes
    up its supply diffusers, never its own ducted return, so the return can
    neither inflate the MP inlet cfm nor block Size Duct through a return
    grille with no Flow (code review C1, 2026-10-22). The root keeps its
    combined total. An unknown class on either side matches anything.
    """
    kids = children.get(nid, [])
    elem = nodes.get(nid)
    if nid == root_id or elem is None or not is_equipment(elem):
        return kids

    def _own_class(n):
        e = nodes.get(n)
        return elem_sys_class(e) if e is not None else None

    entry = vav_checks.entry_class(nid, parents, _own_class)
    return vav_checks.counted_children(
        kids, entry, lambda c: _branch_sys_class(c, nodes, children))


def compute_cfm(root_id, nodes, children, terminal_cfms):
    """Iterative post-order DFS. Returns (cfm_map, equip_class_cfm).

    cfm_map: dict int_id -> cfm (every node, same as before).

    equip_class_cfm: dict int_id -> {sys_class: cfm}, populated only for
    OST_MechanicalEquipment nodes (VAV boxes, FCUs, AHUs). At a normal node
    cfm_map[nid] is still the flat sum of all children (unchanged behavior —
    this is what upstream/trunk ductwork continues to use). But AT an
    equipment node, children are also grouped by branch system
    classification (Outside Air vs Supply Air vs Return/Exhaust, via
    _branch_sys_class) so callers can tell "outside air feeding into this
    box" apart from "supply air leaving this box" instead of only ever
    seeing them pre-summed into one number. cfm_map[nid] for an equipment
    node stays the same combined total either way — equip_class_cfm is the
    breakdown layered on top, not a replacement.
    """
    cfm_map = {}
    equip_class_cfm = {}
    parents = vav_checks.parents_of(children)
    stack   = [(root_id, False)]
    while stack:
        nid, done = stack.pop()
        if done:
            elem = nodes.get(nid)
            if nid in terminal_cfms:
                cfm_map[nid] = float(terminal_cfms[nid])
            elif elem is not None and is_equipment(elem):
                by_class = {}
                for cid in children.get(nid, []):
                    cls = _branch_sys_class(cid, nodes, children) or 'Unknown'
                    by_class[cls] = by_class.get(cls, 0.0) + cfm_map.get(cid, 0.0)
                equip_class_cfm[nid] = by_class
                # sum(..., 0.0) forces float — sum([]) returns int 0 in Python 2.7
                if nid == root_id:
                    cfm_map[nid] = sum(by_class.values(), 0.0)
                else:
                    cfm_map[nid] = sum((cfm_map.get(c, 0.0) for c in _upward_children(
                        nid, root_id, nodes, children, parents)), 0.0)
            else:
                # sum(..., 0.0) forces float — sum([]) returns int 0 in Python 2.7
                cfm_map[nid] = sum((cfm_map.get(c, 0.0) for c in children.get(nid, [])), 0.0)
        else:
            stack.append((nid, True))
            for cid in children.get(nid, []):
                stack.append((cid, False))
    return cfm_map, equip_class_cfm


def compute_downstream_terminal_ids(root_id, nodes, children, terminal_ids):
    """Iterative post-order DFS. Returns {node_id: set of terminal int-ids
    reachable at or below that node}.

    This is what separates a branch from a main: a duct is a BRANCH when
    exactly one terminal is reachable downstream of it (however many segments
    and fittings that tap-off is made of), and a MAIN when two or more are.
    Counting terminals rather than looking at duct size or position is what
    makes the split hold on real geometry — a long multi-segment tap with
    three elbows in it is still one branch, and a short stub that happens to
    split two ways is still a main.

    Iterative rather than recursive for the same reason compute_cfm() is:
    real networks are deep enough to be worth not trusting to Python's
    recursion limit.

    A node's own id is included in its set when it is itself a terminal, so
    the terminal at the end of a branch reports itself and the check stays
    consistent all the way down the run.

    terminal_ids: any container supporting `in`; a set is expected. Nodes not
    reachable from root_id simply do not appear in the result — callers should
    use .get(nid, ...) rather than indexing.
    """
    result = {}
    parents = vav_checks.parents_of(children)
    stack  = [(root_id, False)]
    while stack:
        nid, done = stack.pop()
        if done:
            acc = set()
            if nid in terminal_ids:
                acc.add(nid)
            # Same side filter at mid tree equipment as compute_cfm().
            for cid in _upward_children(nid, root_id, nodes, children, parents):
                acc.update(result.get(cid, ()))
            result[nid] = acc
        else:
            stack.append((nid, True))
            for cid in children.get(nid, []):
                stack.append((cid, False))
    return result


# ── branch rule (pure, CPython tested in _test_branch_split.py) ──────────────
def single_terminal_runs(root_id, children, downstream, equipment_ids=()):
    """{first node id: set of node ids on that run} for each connection of
    the root UNIT that serves exactly one terminal.

    A duct with one terminal downstream is a BRANCH, and such a run, trunk
    included, stays one branch: judged on the diffuser tables, and left as
    drawn by Size Duct when the diffuser is an RJA auto-sizing one. The
    callers only NAME it a single diffuser main in one short note, so the
    designer knows (Colin, 2026-11-02): it is very rare, seen in core and
    shell work or a grocery store four way drop box diffuser, and otherwise
    points at a run disconnected from the rest of the system.

    Only the root unit's own connections count. A VAV box serving one
    diffuser is normal and keeps the branch rule; a root that is a picked
    duct has no unit connection and returns {}. The run stops at equipment.

    downstream: compute_downstream_terminal_ids() for the same root.
    equipment_ids: node ids that are equipment (the root unit among them).
    """
    out = {}
    if root_id not in equipment_ids:
        return out
    for first in children.get(root_id, []):
        if first in equipment_ids or len(downstream.get(first, ())) != 1:
            continue
        run = set()
        stack = [first]
        while stack:
            nid = stack.pop()
            if nid in run:
                continue
            run.add(nid)
            stack.extend(c for c in children.get(nid, []) if c not in equipment_ids)
        out[first] = run
    return out


def single_terminal_text(unit_id, first_id):
    """The NOTE line for one single terminal unit run, shared by Duct
    Performance and Size Duct so the wording matches."""
    return ('NOTE: unit %s connection at element %s is a single diffuser main '
            '(one terminal); its run is judged as a branch. Rare (core and '
            'shell, a four way drop box diffuser); otherwise check the model '
            'for a disconnected run.' % (unit_id, first_id))


# ── solid fill pattern ───────────────────────────────────────────────────────
def solid_fill_pattern_id(doc):
    from Autodesk.Revit.DB import FilteredElementCollector
    for fp in FilteredElementCollector(doc).OfClass(FillPatternElement):
        try:
            if fp.GetFillPattern().IsSolidFill:
                return fp.Id
        except Exception:
            pass
    return ElementId.InvalidElementId


# ── VAV: the Revit side of vav_checks ───────────────────────────────────────
#
# vav_checks.py holds every rule and is pure Python. Everything below only
# reads connectors and hands it ids, strings and numbers.

def connector_size_in(conn):
    """Largest dimension of a connector, inches: the diameter if round, else
    the larger of width and height. 0.0 if unreadable.

    Moved here from duct_size_run (2026-10-22), used by Size Duct's tap
    sizing.
    """
    try:
        if conn.Shape == ConnectorProfileType.Round:
            return conn.Radius * 2.0 * 12.0
        return max(conn.Width, conn.Height) * 12.0
    except Exception:
        return 0.0


def _ref_owners(conn, exclude_id):
    """[(owner element, the owner's connector)] joined to conn, skipping
    exclude_id and anything that is not ductwork, a terminal or equipment
    (the MEP system's own logical connector, for one)."""
    out = []
    try:
        refs = list(conn.AllRefs)
    except Exception:
        return out
    for ref in refs:
        try:
            owner = ref.Owner
            if owner is None or eid_int(owner.Id) == exclude_id:
                continue
            if not (is_duct(owner) or is_fitting_or_accessory(owner)
                    or is_terminal(owner) or is_equipment(owner)):
                continue
            out.append((owner, ref))
        except Exception:
            continue
    return out


def _hvac_connectors(elem):
    cm = _connector_manager(elem)
    if cm is None:
        return []
    out = []
    try:
        for c in cm.Connectors:
            try:
                if c.Domain == Domain.DomainHvac:
                    out.append(c)
            except Exception:
                continue
    except Exception:
        pass
    return out


def _connector_to(elem, other_id):
    """elem's HVAC connector joined to element other_id, or None."""
    own = eid_int(elem.Id)
    for c in _hvac_connectors(elem):
        for owner, _ref in _ref_owners(c, own):
            if eid_int(owner.Id) == other_id:
                return c
    return None


def junction_legs(elem, neighbor_ids):
    """{neighbor id: {'shape': 'round'|'rect', 'area_ft2', 'd_in', 'w_in',
    'h_in', 'dir': (x, y, z)}} for the connectors of a tee, cross or wye
    joined to each neighbor. 'dir' is Connector.CoordinateSystem.BasisZ, the
    connector's outward axis (the same read elbow_geometry uses). A neighbor
    whose connector cannot be read is left out, logged.
    Colin, 2026-11-11: tees, crosses and wyes priced from the 2001 tables."""
    out = {}
    eid = eid_int(elem.Id) if elem is not None else '?'
    for nid in neighbor_ids:
        c = _connector_to(elem, nid) if elem is not None else None
        if c is None:
            log.info('junction_legs: fitting %s connector to %s NOT FOUND', eid, nid)
            continue
        try:
            z = c.CoordinateSystem.BasisZ
            d = (z.X, z.Y, z.Z)
            if c.Shape == ConnectorProfileType.Round:
                r = c.Radius
                leg = {'shape': 'round', 'area_ft2': math.pi * r * r,
                       'd_in': 2.0 * r * 12.0, 'w_in': None, 'h_in': None, 'dir': d}
            elif c.Shape == ConnectorProfileType.Rectangular:
                leg = {'shape': 'rect', 'area_ft2': c.Width * c.Height, 'd_in': None,
                       'w_in': c.Width * 12.0, 'h_in': c.Height * 12.0, 'dir': d}
            else:
                leg = None
        except Exception as ex:
            log.info('junction_legs: fitting %s connector to %s unreadable: %s', eid, nid, ex)
            continue
        if leg is None:
            # Oval (or anything else): no 2001 junction table, and its
            # Width x Height is not its area. Left out, so the junction takes
            # the worksheet, FALLBACK (review, 2026-11-11).
            log.info('junction_legs: fitting %s connector to %s is not round or '
                     'rectangular (oval?), unreadable', eid, nid)
            continue
        if not leg['area_ft2'] or leg['area_ft2'] <= 0:
            log.info('junction_legs: fitting %s connector to %s has no area', eid, nid)
            continue
        out[nid] = leg
    log.info('junction_legs: fitting %s read %d of %d legs', eid, len(out), len(neighbor_ids))
    return out


def _direction_word(conn):
    """'in', 'out' or None (unreadable or bidirectional)."""
    try:
        d = conn.Direction
    except Exception:
        return None
    if d == FlowDirectionType.In:
        return 'in'
    # UNVERIFIED API: FlowDirectionType.Out. FlowDirectionType.In is already
    # used by traverse(); Out is believed to be its sibling member.
    if d == FlowDirectionType.Out:
        return 'out'
    return None


def is_ceiling_exhaust_fan(equip):
    """True when every CONNECTED air connector on equip is Exhaust Air,
    direction Out: a ceiling exhaust fan, whose grille is part of the family
    and whose only duct is its discharge (Colin, 2026-11-02). An inline fan
    has an In connector with grilles upstream and is judged the normal way.
    An unconnected connector (the grille face on Ceiling-Exhaust-SP-A, which
    carries no flow) is ignored. Connector.DuctSystemType and Direction read
    ExhaustAir / Out on Ceiling-Exhaust-SP-A, checked live 2026-11-02."""
    eid = eid_int(equip.Id)
    found = 0
    for c in _hvac_connectors(equip):
        try:
            if not c.IsConnected:
                continue
            system = str(c.DuctSystemType)
        except Exception:
            log.info('is_ceiling_exhaust_fan: id=%s connector unreadable', eid)
            return False
        if system != 'ExhaustAir' or _direction_word(c) != 'out':
            log.info('is_ceiling_exhaust_fan: id=%s no (%s, %s)', eid, system,
                     _direction_word(c))
            return False
        found += 1
    log.info('is_ceiling_exhaust_fan: id=%s %s (%d connected)', eid,
             'yes' if found else 'no', found)
    return found > 0


def is_exhaust_fan(equip):
    """True when equip has connected air connectors and every one is
    Exhaust Air, any direction: a ceiling or inline exhaust fan. Used to
    list exhaust fans only under the Exhaust System Scope, and to hide them
    under the others (Colin, 2026-11-03)."""
    eid = eid_int(equip.Id)
    found = 0
    for c in _hvac_connectors(equip):
        try:
            if not c.IsConnected:
                continue
            if str(c.DuctSystemType) != 'ExhaustAir':
                return False
        except Exception:
            log.info('is_exhaust_fan: id=%s connector unreadable', eid)
            return False
        found += 1
    return found > 0


# Instance parameters a fan family may carry its airflow in, first match wins.
_FAN_FLOW_PARAM_NAMES = ('Air Flow Rate', 'Airflow', 'Flow', 'CFM')


def fan_rated_cfm(equip):
    """The fan's own airflow in cfm when its family carries one above 0,
    else None (Ceiling-Exhaust-SP-A reads 0, so the CFM is entered)."""
    for name in _FAN_FLOW_PARAM_NAMES:
        try:
            p = equip.LookupParameter(name)
            if p is not None and p.AsDouble() > 0:
                cfm = to_cfm(p.AsDouble())
                log.info('fan_rated_cfm: id=%s %s = %.1f cfm', eid_int(equip.Id), name, cfm)
                return cfm
        except Exception:
            continue
    log.info('fan_rated_cfm: id=%s NOT FOUND', eid_int(equip.Id))
    return None


CAP_LABEL = 'Wall / roof cap'


def discharge_ends(root_id, nodes, children):
    """Node ids at the end of every run leaving root_id: the ductwork nodes
    with no children. A ceiling exhaust fan discharge has exactly one, its
    cap. The unit connector's logical Duct System element is also a node
    with no children; it is not ductwork and is left out."""
    out = []
    for nid, kids in children.items():
        if nid == root_id or kids:
            continue
        e = nodes.get(nid)
        if e is not None and (is_duct(e) or is_fitting_or_accessory(e)
                              or is_terminal(e)):
            out.append(nid)
    return sorted(out)


def inline_discharge(root_id, nodes, children, terminal_cfms, cfm_map):
    """(discharge node ids, cfm) for an inline exhaust fan root (Colin,
    2026-11-03), or (set(), 0.0) when it has no discharge (a roof fan, inlet
    only) or no intake.

    The connection whose ductwork reaches a terminal is the inlet; one with
    none is the discharge. Its airflow is the cfm picked up walking back
    from every grille to the fan, the post-order sum at each intake
    connection (cfm_map), the same way every duct's airflow is found. Only
    the first discharge connection is given it, the one Duct Performance
    prices. Equipment and the unit connector's logical Duct System element
    are not ductwork and are skipped."""
    intake, dis = [], []
    for f in children.get(root_id, []):
        e = nodes.get(f)
        if e is None or not (is_duct(e) or is_fitting_or_accessory(e)):
            continue
        sub, todo = set(), [f]
        while todo:
            n = todo.pop()
            if n in sub:
                continue
            sub.add(n)
            todo.extend(children.get(n, []))
        if any(n in terminal_cfms for n in sub):
            intake.append(f)
        else:
            dis.append(sub)
    log.info('inline_discharge: root %s, intake %r, %d discharge connection(s)',
             root_id, intake, len(dis))
    if not intake or not dis:
        return set(), 0.0
    return dis[0], sum([float(cfm_map.get(f, 0.0) or 0.0) for f in intake], 0.0)


def equipment_entry_direction(equip, parent_id):
    """Direction of the equipment connector the walk entered it through.

    'in' is a VAV box entered through its supply inlet, 'out' is equipment
    entered through its supply outlet (parallel units). None when the
    connector cannot be found or its Direction reads Bidirectional; the plan
    treats that as a box and logs it. Connector.Direction is believed to read
    In / Out reliably on Price and Trane box families, unverified.
    """
    eid = eid_int(equip.Id)
    if parent_id is None:
        log.info('equipment_entry_direction: id=%s NOT FOUND (no parent)', eid)
        return None
    conn = _connector_to(equip, parent_id)
    if conn is None:
        log.info('equipment_entry_direction: id=%s NOT FOUND (no connector to %s)',
                 eid, parent_id)
        return None
    word = _direction_word(conn)
    log.info('equipment_entry_direction: id=%s via %s -> %s', eid, parent_id, word)
    return word


def equipment_connection_geometry(equip, other_id):
    """Size of the equipment connector joined to element other_id: a unit's
    supply outlet or return inlet, for the fan system effect (Ao, and the
    velocity pressure at the connection).

    Returns {'round': bool, 'area_ft2', 'd_in', 'w_in', 'h_in'}, or None
    (logged NOT FOUND) when the connector or its size cannot be read; the
    caller then falls back to the first duct and says so. An oval connector
    is read as Width x Height, as connector_areas_ft2 does.
    """
    if equip is None:
        log.info('equipment_connection_geometry: no equipment, NOT FOUND')
        return None
    try:
        eid = eid_int(equip.Id)
    except Exception:
        eid = None
    conn = _connector_to(equip, other_id)
    if conn is None:
        log.info('equipment_connection_geometry: id=%s connector to %s NOT FOUND',
                 eid, other_id)
        return None
    out = {'round': False, 'area_ft2': None, 'd_in': None, 'w_in': None, 'h_in': None}
    try:
        if conn.Shape == ConnectorProfileType.Round:
            r = conn.Radius
            out['round'] = True
            out['d_in'] = r * 24.0
            out['area_ft2'] = math.pi * r * r
        else:
            out['w_in'], out['h_in'] = conn.Width * 12.0, conn.Height * 12.0
            out['area_ft2'] = conn.Width * conn.Height
    except Exception as ex:
        log.info('equipment_connection_geometry: id=%s connector to %s size '
                 'unreadable: %s', eid, other_id, ex)
        return None
    if not out['area_ft2'] or out['area_ft2'] <= 0:
        log.info('equipment_connection_geometry: id=%s connector to %s zero area, '
                 'NOT FOUND', eid, other_id)
        return None
    log.info('equipment_connection_geometry: id=%s to %s %r', eid, other_id, out)
    return out


def is_fed_from_upstream_supply(equip):
    """True when this equipment takes Supply Air IN from a duct: a VAV or fan
    powered box, not the RTU or AHU that serves it.

    Same test traverse() prunes on at equipment level: a connected connector
    whose Direction is In, on a branch that peeks as supply
    (vav_checks.is_supply_class).
    """
    eid = eid_int(equip.Id)
    for c in _hvac_connectors(equip):
        if _direction_word(c) != 'in':
            continue
        for owner, _ref in _ref_owners(c, eid):
            if vav_checks.is_supply_class(_peek_branch_class(owner, eid)):
                log.info('is_fed_from_upstream_supply: id=%s yes (via %s)',
                         eid, eid_int(owner.Id))
                return True
    log.info('is_fed_from_upstream_supply: id=%s no', eid)
    return False


def node_kind(elem):
    """'duct', 'terminal', 'equipment', 'fitting', 'accessory' or None."""
    if elem is None:
        return None
    if is_duct(elem):
        return 'duct'
    if is_terminal(elem):
        return 'terminal'
    if is_equipment(elem):
        return 'equipment'
    if is_fitting(elem):
        return 'fitting'
    if is_accessory(elem):
        return 'accessory'
    return None


def analyze_vav(net):
    """vav_checks.analyze_system() on one network. Returns VavSystem."""
    nodes, children = net.nodes, net.children
    root_id = eid_int(net.root.Id)
    parents = vav_checks.parents_of(children)

    def kind_of(nid):
        return node_kind(nodes.get(nid))

    def class_of(nid):
        elem = nodes.get(nid)
        return elem_sys_class(elem) if elem is not None else None

    def entry_dir_of(nid):
        return equipment_entry_direction(nodes[nid], parents.get(nid))

    vs = vav_checks.analyze_system(root_id, children, kind_of, class_of, entry_dir_of)
    for nid in vs.unknown_direction:
        net.warnings.append(
            'Equipment id {}: inlet connector direction could not be read, so it '
            'is treated as a VAV box.'.format(nid))
    return vs


# ── full network build (used by both Diagnose and Duct Velocity) ─────────────
class HvacNetwork(object):
    """Holds everything about one traversal run."""

    def __init__(self):
        self.root            = None      # AHU element or fallback root
        self.ahu_method      = ''        # how AHU was found
        self.nodes           = {}        # int_id -> element
        self.children        = {}        # int_id -> [child_ids]
        self.traverse_log    = []        # raw BFS log lines
        self.terminal_cfms   = {}        # int_id -> cfm
        self.zero_terminals  = []        # int_ids with Flow = 0
        self.missing_flow    = []        # int_ids where Flow param not found
        self.cfm_map         = {}        # int_id -> cfm (all nodes)
        self.equip_class_cfm = {}        # int_id -> {sys_class: cfm} (equipment nodes only)
        self.duct_results    = {}        # ElementId -> DuctResult
        self.no_area_ducts   = []        # int_ids
        self.discharge_end   = None      # ceiling exhaust fan: the cap node id
        self.errors          = []
        self.warnings        = []

    @property
    def terminals(self):
        return [e for e in self.nodes.values() if is_terminal(e)]

    @property
    def ducts(self):
        return [e for e in self.nodes.values() if is_duct(e)]

    @property
    def equipment_nodes(self):
        return [e for e in self.nodes.values() if is_equipment(e)]

    @property
    def accessories(self):
        return [e for e in self.nodes.values() if is_accessory(e)]

    @property
    def fittings(self):
        """Fittings only (OST_DuctFitting) - excludes accessories, which
        Diagnose reports as their own row. is_fitting_or_accessory() covers
        both categories for callers that don't need the split."""
        return [e for e in self.nodes.values() if is_fitting(e)]

    @property
    def ready_for_visualization(self):
        return len(self.errors) == 0 and len(self.ducts) > 0

    @property
    def terminal_count(self):
        return len(self.terminal_cfms)

    @property
    def duct_count(self):
        return len(self.duct_results)

    def equipment_discharge_cfm(self, equip_id):
        """Supply Air CFM leaving this equipment node (its real discharge
        total) — excludes Outside/Return/Exhaust Air branches feeding into
        it. Falls back to the old combined total (cfm_map) if no branch on
        this equipment resolved to a known classification at all (e.g. no
        System Classification data in the model), so unclassified projects
        keep working exactly as before."""
        by_class = self.equip_class_cfm.get(equip_id)
        if not by_class:
            return self.cfm_map.get(equip_id, 0.0)
        if 'Supply Air' in by_class:
            return by_class['Supply Air']
        # No Supply Air branch resolved (e.g. this equipment IS the terminal
        # end, or classification data is missing) — fall back to the combined
        # total rather than silently reporting 0.
        return self.cfm_map.get(equip_id, 0.0)

    def equipment_other_class_cfm(self, equip_id):
        """dict {sys_class: cfm} for every branch on this equipment node
        EXCEPT Supply Air (e.g. {'Outside Air': 100.0}) — the CFM that
        equipment_discharge_cfm() deliberately excludes from its total."""
        by_class = self.equip_class_cfm.get(equip_id, {})
        return dict((k, v) for k, v in by_class.items() if k != 'Supply Air')


class DuctResult(object):
    def __init__(self, elem, cfm, area, sys_class):
        self.elem              = elem
        self.element_id        = eid_int(elem.Id)
        self.cfm               = cfm
        self.area_ft2          = area
        self.sys_class         = sys_class
        self.fpm               = (cfm / area) if area > 0 and cfm > 0 else 0.0
        self.label             = smacna_label(self.fpm, sys_class)
        self.size              = duct_size_label(elem)
        self.d_h_in            = _duct_d_h_in(elem)
        self.is_flex           = is_flex_duct(elem)
        # Flex gets its real roughness instead of being priced as sheet metal.
        self.roughness_ft      = (ROUGHNESS_FT['Flex Duct (corrugated)']
                                  if self.is_flex else DEFAULT_ROUGHNESS_FT)
        self.friction_per_100ft = duct_friction_loss_per_100ft(
            self.fpm, self.d_h_in, self.roughness_ft)
        self.length_ft          = _duct_length_ft(elem)
        self.friction_loss_inwc = self.length_ft / 100.0 * self.friction_per_100ft
        # Medium pressure supply (between the unit and the VAV box inlets).
        # Set by the caller from analyze_vav(), never from the System Type
        # name: MP and LP supply usually share one System Type.
        self.is_mp              = False
        # The class the air moves like, for fitting tables and the fan
        # system effect: None is sys_class. A ceiling exhaust fan discharge
        # is Exhaust Air (its limits) but leaves the fan, like supply.
        self.flow_class         = None


def build_network(selected_elem, doc, cfm_is_direct=False, equipment_level=False,
                  discharge_cfm=None):
    """Full traversal from selection → AHU → network.

    equipment_level: Supply + Return Air only, no Outside Air and no
    upstream travel past equipment used as root — see traverse(). Only
    applied to the final, rooted-at-equipment traversal; the PASS-2
    undirected discovery pass (used only to locate the equipment itself)
    always runs unpruned so equipment-finding isn't affected by it.

    discharge_cfm: a ceiling exhaust fan picked as equipment (the caller
    checks is_ceiling_exhaust_fan and asks for the cfm). The one end of its
    discharge run is taken as the wall or roof cap and carries this cfm in
    place of a terminal's Flow (Colin, 2026-11-02); every duct on the run is
    Supply-like for its fittings (DuctResult.flow_class). More or fewer than
    one end is an error.

    Returns HvacNetwork populated with all traversal data.
    """
    net = HvacNetwork()

    # If the selected element is itself mechanical equipment (fan coil, VRF
    # indoor unit, split system — no central AHU), use it as root directly.
    if is_equipment(selected_elem):
        net.root       = selected_elem
        net.ahu_method = 'selected element is mechanical equipment'
        net.nodes, net.children, net.traverse_log = traverse(
            net.root, equipment_level=equipment_level)
    else:
        # PASS 1: try fast MEPSystem.BaseEquipment lookup
        ahu, method = find_ahu(selected_elem)
        if ahu is not None:
            net.root       = ahu
            net.ahu_method = method
            net.nodes, net.children, net.traverse_log = traverse(
                net.root, equipment_level=equipment_level)
        else:
            # PASS 2: undirected BFS then re-root at any equipment found.
            # Always unpruned — pruning here could hide the very equipment
            # this pass exists to locate.
            all_nodes, all_children, all_log = traverse(selected_elem)
            all_ids = set(all_nodes.keys())

            sel_id = eid_int(selected_elem.Id)
            equip_found = [
                elem for nid, elem in all_nodes.items()
                if is_equipment(elem) and nid != sel_id
            ]

            if equip_found:
                # Prefer the unit over a box: a VAV or fan powered box takes
                # supply in from a duct, so rooting there would walk the MP
                # main backwards (code review W1, 2026-10-22).
                cands = [e for e in equip_found
                         if not is_fed_from_upstream_supply(e)] or equip_found
                net.root       = cands[0]
                net.ahu_method = (
                    'found in traversal: OST_MechanicalEquipment id={}'
                    .format(eid_int(net.root.Id))
                )
                net.nodes, net.children, net.traverse_log = traverse(
                    net.root, allowed_ids=all_ids,
                    equipment_level=equipment_level
                )
                net.traverse_log.insert(0,
                    'NOTE: re-rooted from selection id={} to equipment id={}'
                    .format(sel_id, eid_int(net.root.Id)))
            else:
                # True fallback — no AHU found anywhere in the network
                net.warnings.append(
                    'No base equipment (AHU) found in traversal. '
                    'CFM sums are computed away from the selected element '
                    'and may not reflect actual flow direction.')
                net.root       = selected_elem
                net.ahu_method = 'fallback: selected element used as root'
                net.nodes      = all_nodes
                # Only here: in the re-rooted branch above these two lines
                # used to sit one level out and overwrote the re-rooted
                # children (directed away from the equipment) with the
                # undirected pass's, directed away from the selection.
                net.children   = all_children
                net.traverse_log = all_log

    if equipment_level:
        pruned_oa = sum(1 for ln in net.traverse_log if 'PRUNED OA branch' in ln)
        pruned_up = sum(1 for ln in net.traverse_log if 'PRUNED upstream Supply Air branch' in ln)
        if pruned_oa:
            net.warnings.append(
                '{} Outside Air branch(es) not traversed — equipment-level '
                'mode is on. OA ductwork is not sized or colored.'.format(pruned_oa))
        if pruned_up:
            net.warnings.append(
                '{} upstream Supply Air branch(es) not traversed — equipment-level '
                'mode never travels back toward an AHU/source.'.format(pruned_up))

    if len(net.nodes) == 0:
        net.errors.append('No elements found in traversal. Check that the selected element is connected to a duct system.')
        return net

    # Collect terminal CFMs — try multiple param names to handle
    # supply diffusers ("Flow"), return/exhaust grilles ("Airflow", built-in)
    _FLOW_PARAM_NAMES = ['Flow', 'Airflow', 'Air Flow', 'CFM']

    for nid, elem in net.nodes.items():
        if not is_terminal(elem):
            continue

        # Try named parameters first. 'found' remembers that a flow
        # parameter exists even when it reads 0, so a terminal with Flow = 0
        # is reported as zero flow, not as missing the parameter (Colin,
        # 2026-11-02).
        fp = None
        found = False
        for pname in _FLOW_PARAM_NAMES:
            candidate = elem.LookupParameter(pname)
            if candidate is not None:
                found = True
                if candidate.AsDouble() > 0:
                    fp = candidate
                    break
        # Fall back to built-in RBS_DUCT_FLOW_PARAM
        if fp is None:
            builtin = elem.get_Parameter(BuiltInParameter.RBS_DUCT_FLOW_PARAM)
            if builtin is not None:
                found = True
                if builtin.AsDouble() > 0:
                    fp = builtin

        if fp is None and found:
            net.terminal_cfms[nid] = 0.0
            net.zero_terminals.append(nid)
            log.info('build_network: terminal id=%s flow parameter reads 0', nid)
        elif fp is None:
            net.terminal_cfms[nid] = 0.0
            net.missing_flow.append(nid)
            log.info('build_network: terminal id=%s flow parameter NOT FOUND', nid)
        else:
            cfm = to_cfm(fp.AsDouble(), cfm_is_direct)
            net.terminal_cfms[nid] = cfm
            if cfm <= 0:
                net.zero_terminals.append(nid)

    if discharge_cfm is not None:
        root_id = eid_int(net.root.Id)
        ends = discharge_ends(root_id, net.nodes, net.children)
        if len(ends) != 1:
            net.errors.append(
                'Ceiling exhaust fan discharge has {} ductwork ends ({}); one run '
                'to one wall or roof cap is needed. Check that the discharge does '
                'not join other ductwork and ends in duct, a fitting or a '
                'terminal.'.format(
                    len(ends), ', '.join(str(e) for e in ends[:6]) or 'none'))
            return net
        net.discharge_end = ends[0]
        if ends[0] in net.zero_terminals:
            net.zero_terminals.remove(ends[0])
        if ends[0] in net.missing_flow:
            net.missing_flow.remove(ends[0])
        net.terminal_cfms[ends[0]] = float(discharge_cfm)
        log.info('build_network: ceiling exhaust fan %s, cap at %s, %.1f cfm',
                 root_id, ends[0], float(discharge_cfm))

    # Post-order CFM sum
    net.cfm_map, net.equip_class_cfm = compute_cfm(
        eid_int(net.root.Id), net.nodes, net.children, net.terminal_cfms)

    # An inline exhaust fan's discharge carries the air picked up on the
    # intake, so it is colored and sized like any duct (Colin, 2026-11-03).
    inline_ids = set()
    net.inline_discharge_cfm = 0.0
    if (discharge_cfm is None and is_equipment(net.root)
            and is_exhaust_fan(net.root)):
        inline_ids, net.inline_discharge_cfm = inline_discharge(
            eid_int(net.root.Id), net.nodes, net.children, net.terminal_cfms,
            net.cfm_map)
        for n in inline_ids:
            net.cfm_map[n] = net.inline_discharge_cfm
        log.info('build_network: inline exhaust fan %s, %d discharge nodes at %.1f cfm',
                 eid_int(net.root.Id), len(inline_ids), net.inline_discharge_cfm)

    # Duct results
    for nid, elem in net.nodes.items():
        if not is_duct(elem):
            continue
        cfm      = net.cfm_map.get(nid, 0.0)
        area     = duct_area_ft2(elem)
        sys_class = duct_sys_class(elem)
        if area <= 0:
            net.no_area_ducts.append(nid)
        dr = DuctResult(elem, cfm, area, sys_class)
        if net.discharge_end is not None or nid in inline_ids:
            dr.flow_class = 'Supply Air'
        net.duct_results[elem.Id] = dr

    # Errors and warnings
    if len(net.terminal_cfms) == 0:
        net.errors.append(
            'No air terminals (OST_DuctTerminal) found in traversal. '
            'Check that diffusers are physically connected to the duct system.'
            + (' If this is a ceiling exhaust fan, its family\'s duct connector '
               'shall be Exhaust Air, direction Out, to be read as one.'
               if is_equipment(net.root) else ''))
    if len(net.zero_terminals) > 0:
        net.warnings.append(
            '{} terminal(s) have Flow = 0: {}. Assign CFM values in the model '
            'before running Duct Performance.'.format(
                len(net.zero_terminals), _terminal_names(net, net.zero_terminals)))
    if len(net.missing_flow) > 0:
        net.warnings.append(
            '{} terminal(s) are missing the "Flow" parameter entirely: {}.'.format(
                len(net.missing_flow), _terminal_names(net, net.missing_flow)))
    if len(net.no_area_ducts) > 0:
        net.warnings.append(
            '{} duct(s) have no dimension data — will show gray.'.format(
                len(net.no_area_ducts)))
    if len(net.ducts) == 0:
        net.errors.append('No duct segments found in traversal.')

    return net
