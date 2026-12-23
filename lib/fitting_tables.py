# -*- coding: utf-8 -*-
"""
fitting_tables.py  --  duct fitting loss coefficients ("C" values)

Source: RJA's own standard, `SP_LOSS_WORKSHEET(1).xls`
(FOR CLAUDE\\Design Resources\\MECHANICAL\\3 - Mechanical Calculations), which
cites 1985 ASHRAE fitting numbers. Transcribed 2026-09-24; the sum of all 16
published C values is 19.91, which matches that sheet's own AN30 check cell, so
the transcription is verified against the source. Two departures since, see
DEPARTURES_FROM_WORKSHEET below (supply main 0.28 -> 0.20; offset now K x elbow C).

A fitting's pressure loss is

    dP = C * Pv          Pv = (V / K)^2 in. wc, K ~ 4008 for standard air

with Pv from `hvac_graph.velocity_pressure_inwg()`. C is dimensionless and
depends on the fitting's geometry and, for a junction, WHICH WAY the air being
traced goes through it.

DO NOT size from memory here. Every number below is from the worksheet, and any
new fitting needs a real source before it gets a C. Values Colin has explicitly
ruled on are marked.

IronPython 2.7 / pyRevit -- no f-strings, no walrus, no nonlocal.
"""

import logging
import re

import vav_checks

log = logging.getLogger(__name__)


# ── Published C values ───────────────────────────────────────────────────────
#
# One row per fitting: (key, label shown in the dialog, 1985 ASHRAE fitting
# number as the worksheet lists it, published C). The label and number are here
# so the dialog can present the table without restating it, and so an override
# typed at runtime is always traceable back to the published figure it replaced.
C_TABLE = (
    ('rect_elbow_90',        '90 deg rect elbow',                        '3-5/3-7', 0.25),
    ('round_elbow_90',       '90 deg round elbow',                       '3-1',     0.33),
    ('supply_tap_branch',    'Supply take-off, typ branch',              '6-29',    0.98),
    ('supply_tap_end',       'Supply take-off, end of main',             '6-25',    0.54),
    ('supply_tap_main',      'Main duct @ supply take-off',              '6-23',    0.20),
    ('supply_tap_conical',   'Supply conical take-off (rect/round)',     '6-27',    1.40),
    ('exhaust_tap_branch',   'Exhaust take-off, typ branch',             '6-9',     0.76),
    ('exhaust_tap_end',      'Exhaust take-off, end of main',            '6-9',     3.63),
    ('exhaust_tap_main',     'Main duct @ exhaust take-off',             '6-3',     0.60),
    ('exhaust_tap_conical',     'Exhaust conical take-off, typ branch',  '6-7',     1.27),
    ('exhaust_tap_conical_end', 'Exhaust conical take-off, end of main', '6-7',     5.95),
    ('transition_expansion',   'Transition expansion (60 deg max)',      '4-3',     0.84),
    ('transition_contraction', 'Transition contraction (60 deg max)',    '5-1',     0.08),
    ('wye_bullhead',         'Bull head 90 deg wye',                     '6-33',    0.30),
    ('offset',               'Offset (K x elbow C)',                     '3-13',    1.70),
    ('abrupt_exit',          'Abrupt exit (stacks, no cone)',            '2-11',    1.00),
    ('flex_bend',            'Flex duct bend (one per flex run)',        'DSDG Ch2', 3.30),
)

DEFAULT_C = {}
for _k, _lbl, _no, _v in C_TABLE:
    DEFAULT_C[_k] = _v

# The worksheet's own checksum cell (AN30). Asserted by the self-test against
# the DEFAULTS, so a typo in the table above cannot pass silently. Runtime
# overrides are deliberately not checked against it - the engineer may have a
# reason to depart from the published figure, and that is their call.
PUBLISHED_C_SUM = 19.91

# Departures from the worksheet, 2026-10-09, after checking each row against the
# 2001 ASHRAE Fundamentals (duct fitting tables, p. 34.29 on) and the 2021 Principles
# of HVAC fitting supplement. Worksheet figures that sat inside or above ASHRAE's
# band were left alone. Two changes were made:
#
#   supply_tap_main  0.28 -> 0.20  (Colin, 2026-10-09). ASHRAE SD5-9 / SD5-10 give
#       Cs of about 0.13 to 0.20 for the air continuing past a take-off. 0.20 is the
#       top of that band, so it stays conservative. Net change to the C table:
#       -0.08, so the defaults now sum to 19.83, not PUBLISHED_C_SUM.
#   offset  1.70 is a K MULTIPLIER, not a C. ASHRAE 2021 fitting 3-13 gives
#       C = K x (single elbow C), with K = 1.70 only for a 90 deg offset at zero
#       spacing. fitting_c() now multiplies it by the elbow C (0.25 rect, 0.33 round),
#       about 0.43 / 0.56, instead of charging 1.70 outright. K = 1.70 is the worst
#       case (a 45 deg offset is 0.60 to 1.2), so it stays conservative.
DEPARTURES_FROM_WORKSHEET = (
    ('supply_tap_main', 0.28, 0.20),
)

# flex_bend is NOT a worksheet row (the worksheet has no flex fitting), so it sits
# outside PUBLISHED_C_SUM too. Source: ASHRAE Duct Systems Design Guide, Ch. 2,
# Pressure Loss Considerations, citing Abushakra et al. 2004: loss coefficients for
# bends in flexible duct run 0.9 to 3.3 with no consistent trend. Colin,
# 2026-10-21: use the top of that range, 3.3, and charge ONE bend per continuous
# flex run, because straight flex friction alone covered only a C of about 0.04
# to 0.18 (6 to 12 in. flex, 4 to 8 ft), far short of a single bend.


def c_of(key, c=None):
    """One C value: the caller's override if given, else the published default.

    Unknown keys return 0.0 rather than raising, because a missing coefficient
    must show up as an unpriced fitting in the report, not as a crash mid-run.
    """
    if c is not None and key in c:
        return c[key]
    return DEFAULT_C.get(key, 0.0)


# ── Component pressure drops ─────────────────────────────────────────────────
#
# Not C values and not geometry. These are the worksheet's column D ("INPUT
# KNOWN PRESS. DROP") entries, in in. wc, taken from the two rows of its filled
# example. The model supplies the COUNT of each; these supply the value.
#
# Treated as GIVENS with an override, per Colin 2026-09-24 ("remove diffuser and
# balancing drops inputs and have them as givens ... a drop down with input
# values for components"), rather than as required entries on the main dialog.
#
# NOT read from the Revit families, both checked against a live model: air
# terminals carry "Total Pressure = 0.09 in-wg" but on only 11 of 22 terminals
# and as a non-builtin parameter whose internal unit could not be verified, and
# `Balancing Damper - Round` carries "Pressure Drop = 1.00 in-wg" which reads as
# content boilerplate (15 of those would swamp the whole system, and the builtin
# RBS_DUCT_PRESSURE_DROP is empty).
#
# The VAV box drop is deliberately NOT a row here: it is a field of the VAV
# section of the Duct Performance dialog (vav_checks.DEFAULT_BOX_DROP_INWC),
# charged under the component key 'vav_box' by _critical_path_loss. Mid tree
# equipment that is not a VAV box is charged as 'damper' (VAV plan, 2026-10-22).
COMPONENT_TABLE = (
    ('diffuser',    'Diffuser / grille',   0.05),
    ('damper',      'Balancing damper',    0.15),
    # Colin, 2026-12-23: a set drop, editable in the dialog. The baseline family
    # is 'RJA - Zone Damper - Automatic' (Cliff House).
    ('zone_damper', 'Zone damper',         0.06),
    ('fire_damper', 'Fire / smoke damper', 0.05),
    # Colin, 2026-11-02: 0.05, the same as a fire / smoke damper (open or
    # closed, so its wide open figure is its design figure).
    ('backdraft',   'Backdraft damper',    0.05),
    # The end of a ceiling exhaust fan discharge (Colin, 2026-11-02). Greenheck
    # WC-6 hooded damper wall cap and RJ-6x9 roof cap read 0.015 at 100 cfm
    # (SP/CSP catalog 00.F&V.1013 R24, p.19), about 1 Pv; 4 in. caps are not
    # plotted (1 Pv is about 0.08 at 100 cfm). Seiho SFX 6 louvered reads 0.14
    # at 80 cfm (vent caps catalog p.44). 0.10 covers a 4 or 6 in. hooded
    # cap with margin; a louvered cap takes its cut sheet value.
    ('cap',         'Wall / roof cap',     0.10),
)

DEFAULT_COMPONENTS = {}
for _k, _lbl, _v in COMPONENT_TABLE:
    DEFAULT_COMPONENTS[_k] = _v


# Return filter known pressure drop, in. wc. Off by default: the filter is normally
# inside the unit and already deducted from the published ESP. Colin, 2026-10-08:
# an "Include Return Filter" option adds this once to the RETURN path total. The
# 0.10 is the RJA MERV 8 filter drop (Colin, 2026-11-12; was 0.14 from the PM's
# Kyrus RTU-3 hand calc), a known drop, not a C value; it is editable in the dialog.
DEFAULT_RETURN_FILTER_INWC = 0.10


def component_of(key, comps=None):
    """One component drop in in. wc: override if given, else the given default."""
    if comps is not None and key in comps:
        return comps[key]
    return DEFAULT_COMPONENTS.get(key, 0.0)


# ── Colin's rulings, 2026-09-24 ──────────────────────────────────────────────
#
# 1. "assume vaned"  -> every rectangular elbow gets the rect elbow C (0.25),
#    the vaned value, including the plain `Rectangular Elbow - Mitered` family.
#    A bare mitered elbow is physically worse than a vaned one; the worksheet
#    publishes a single rect elbow C and this is the firm's number.
# 2. "thats fine .33" -> every round elbow gets 0.33 regardless of radius
#    ratio, so `Round Elbow / 1 D` and `/ 1.5 D` are treated alike. In ASHRAE
#    (2021 fitting 3-1) 0.33 is the r/D 0.75 value (r/D 1.0 is 0.22, 1.5 is 0.15),
#    and 2001 CD3-1 die-stamped r/D 1.5 reads 0.11 to 0.30, so 0.33 is conservative
#    for 1D and 1.5D elbows alike.
# 3. "use dovetail"  -> supply take-offs use the DOVETAIL coefficients, never
#    the conical 1.40, whatever the branch shape. The conical values stay in
#    C_TABLE as data, and are now editable, in case that is revisited.
USE_DOVETAIL_TAKEOFFS = True


# ── Classifying a fitting by family name ─────────────────────────────────────
#
# Colin, 2026-09-24: "for elbows and tees we have standard ones we use across
# all projects so we can use the family. just for mechanical equipment that may
# change we dont want to use that as the definitive name." So family names ARE
# the right key for FITTINGS. The no-family-names rule still holds for
# mechanical equipment and air terminals, which vary per job -- those are
# classified by connector shape and System Classification (see diffuser_tables).
#
# Names below are Revit's stock duct fitting content, confirmed against a live
# model. Matching is lowercase substring, FIRST RULE WINS, and order matters:
#   - 'endcap' before any 'cap'-ish rule
#   - 'takeoff'/'tap' before 'damper', so `Round Takeoff w_Damper` is a takeoff
#   - 'wye' before 'transition', so `Round Wye with Transition - Lateral` is a wye
_ROLE_RULES = (
    ('endcap',     ('endcap', 'end cap')),
    ('takeoff',    ('takeoff', 'take-off', 'take off', 'tap ', 'tap-', ' tap')),
    ('wye',        ('wye', 'lateral')),
    ('cross',      ('cross',)),
    ('tee',        ('tee',)),
    ('transition', ('transition',)),
    ('elbow',      ('elbow', 'bend')),
    ('offset',     ('offset',)),
    ('union',      ('union',)),
)

# Roles that carry no loss at all. An endcap is a dead end (no air passes
# through it) and a union is a straight coupling.
ZERO_LOSS_ROLES = frozenset(['endcap', 'union'])


def classify_fitting(family_name):
    """Fitting role from its Revit family name.

    Returns one of: 'endcap', 'takeoff', 'wye', 'cross', 'tee', 'transition',
    'elbow', 'offset', 'union', or 'unknown'.

    'unknown' is logged and costs 0.0, and the caller must report it rather than
    let it quietly vanish -- an unpriced fitting is a hole in the total, not a
    fitting that happens to be free.
    """
    if not family_name:
        log.info('classify_fitting: empty family name -> unknown')
        return 'unknown'
    name = family_name.lower()
    for role, keywords in _ROLE_RULES:
        for kw in keywords:
            if kw in name:
                return role
    log.info('classify_fitting: NO RULE MATCHED family %r -> unknown', family_name)
    return 'unknown'


def _is_supply(sys_class):
    """Supply side? Anything else uses the exhaust/return coefficients.

    The worksheet publishes separate supply and exhaust take-off coefficients
    and they are far apart (0.98 vs 0.76 on the branch, 3.63 vs 0.54 at the end
    of a main), so getting this wrong matters. The test itself is
    vav_checks.is_supply_class, the one supply test every duct module shares
    (Colin, 2026-11-02; this used to be an exact 'Supply Air' match).
    """
    return vav_checks.is_supply_class(sys_class)


def flows_toward_unit(sys_class):
    """True when air in this system moves TOWARD the unit (return, exhaust,
    outside air), i.e. against the traversal, which always walks unit outward.

    Which way the air really goes decides whether a transition is an expansion
    or a contraction. The ASHRAE Duct Systems Design Guide, Ch. 1 (fitting
    nomenclature), keeps entries and converging junctions to the return/exhaust
    side for the same reason. Colin, 2026-10-21: price return transitions in the
    direction the air actually flows.
    """
    return not _is_supply(sys_class)


def flex_bend_c(c=None):
    """C for the one bend charged per continuous flex run (see C_TABLE)."""
    return c_of('flex_bend', c)


def takeoff_c(sys_class, is_end_of_main=False, conical=False, c=None):
    """C for the air that TURNS OFF through a take-off into a branch."""
    side = 'supply' if _is_supply(sys_class) else 'exhaust'
    if conical and not USE_DOVETAIL_TAKEOFFS:
        if side == 'supply':
            return c_of('supply_tap_conical', c)
        return c_of('exhaust_tap_conical_end' if is_end_of_main
                    else 'exhaust_tap_conical', c)
    return c_of('%s_tap_%s' % (side, 'end' if is_end_of_main else 'branch'), c)


def takeoff_main_c(sys_class, c=None):
    """C for the air that CONTINUES STRAIGHT past a take-off, staying in the main.

    Applied once per take-off the traced path passes BY, never together with
    takeoff_c() on the same fitting: those are two different air streams through
    one junction, and charging both to one path double-counts it.

    Revit does not model this as an element. A tap is a 2-connector in-line stub
    hanging off an unbroken main, so there is nothing on the main to find. The
    caller counts the taps attached to each main duct it traverses instead.
    """
    return c_of('supply_tap_main' if _is_supply(sys_class)
                else 'exhaust_tap_main', c)


def elbow_c(is_round, c=None):
    """C for a 90 degree elbow. Rect elbows assumed vaned, round ignores radius."""
    return c_of('round_elbow_90' if is_round else 'rect_elbow_90', c)


# FALLBACK PATH ONLY since 2026-10-23: elbows are priced from the 2001 tables
# in ashrae_fittings, and this worksheet C x K is used only when an elbow's
# geometry cannot be read.
# Elbow angle factor K: C at angle = K x the 90 degree C. Source: 2001 ASHRAE
# Fundamentals, p. 34.54, fitting CR3-1 (Elbow, Smooth Radius, Without Vanes),
# "Angle Factor K" table; CR3-3 repeats the same K at 30/45/60/90. Colin,
# 2026-10-23: apply it to every elbow, round and rectangular. ASHRAE publishes
# the vaned mitered elbows (CR3-9 on) at 90 degrees only and gives no separate K
# for round elbows, so CR3-1's K is applied to both as the firm's correction
# (2001 CD3-3 45 deg die stamped over CD3-1 90 deg reads about 0.64, in line
# with K 0.60). Linear between rows. An angle that cannot be read gets K 1.0,
# the full 90 degree C, so an unreadable elbow is never priced low.
ELBOW_ANGLE_FACTORS = (
    (0.0, 0.00), (20.0, 0.31), (30.0, 0.45), (45.0, 0.60), (60.0, 0.78),
    (75.0, 0.90), (90.0, 1.00), (110.0, 1.13), (130.0, 1.20), (150.0, 1.28),
    (180.0, 1.40),
)


def elbow_angle_factor(angle_deg):
    """ASHRAE CR3-1 angle factor K for an elbow turning angle_deg degrees.

    None (angle unreadable) returns 1.0, the 90 degree value. Angles outside
    0 to 180 are clamped to the table ends.
    """
    if angle_deg is None:
        return 1.0
    a = float(angle_deg)
    rows = ELBOW_ANGLE_FACTORS
    if a <= rows[0][0]:
        return rows[0][1]
    for i in range(1, len(rows)):
        a1, k1 = rows[i]
        if a <= a1:
            a0, k0 = rows[i - 1]
            return k0 + (k1 - k0) * (a - a0) / (a1 - a0)
    return rows[-1][1]


def transition_c(upstream_area_ft2, downstream_area_ft2, c=None):
    """C for a transition, expansion or contraction by which way the air goes.

    Both areas come off the fitting's own two connectors, so this needs no
    look at the neighbouring ducts -- but it DOES need the flow direction, which
    only the graph knows (every Revit connector reports Bidirectional). The
    caller passes the areas in the direction the AIR flows, not the walk
    direction (see flows_toward_unit).

    Returns 0.0 when either area is unreadable: a transition that cannot be
    measured is reported as unpriced, not silently charged the wrong direction.
    """
    if not upstream_area_ft2 or not downstream_area_ft2:
        return 0.0
    if downstream_area_ft2 > upstream_area_ft2:
        return c_of('transition_expansion', c)
    if downstream_area_ft2 < upstream_area_ft2:
        return c_of('transition_contraction', c)
    return 0.0          # same size both ends: a coupling, not a transition


def fitting_c(role, sys_class, is_round=True, upstream_area_ft2=None,
              downstream_area_ft2=None, is_end_of_main=False, c=None,
              angle_deg=None):
    """One dispatch point: C for a fitting the traced path passes THROUGH.

    angle_deg: an elbow's turning angle. The 90 degree C is scaled by
    elbow_angle_factor(); None prices it as a 90.

    Returns (c_value, note). `note` names what was priced, or why nothing was,
    so the caller can print it and the total is never silently short.
    """
    if role in ZERO_LOSS_ROLES:
        return 0.0, 'no loss (%s)' % role
    if role == 'elbow':
        shape = 'round' if is_round else 'rect'
        if angle_deg is None:
            return elbow_c(is_round, c), '90 deg %s elbow (angle unreadable)' % shape
        k = elbow_angle_factor(angle_deg)
        return (k * elbow_c(is_round, c),
                '%.0f deg %s elbow, K %.2f' % (float(angle_deg), shape, k))
    if role == 'takeoff':
        return (takeoff_c(sys_class, is_end_of_main=is_end_of_main, c=c),
                'take-off into branch%s' % (' (end of main)' if is_end_of_main else ''))
    if role in ('tee', 'cross'):
        # A tee or cross the path turns through behaves as a take-off branch;
        # the worksheet publishes no separate tee coefficient. Since
        # 2026-11-11 this is only the FALLBACK: Duct Performance prices tees,
        # crosses and wyes from the 2001 tables when their legs read.
        return (takeoff_c(sys_class, is_end_of_main=is_end_of_main, c=c),
                '%s, priced as a take-off branch' % role)
    if role == 'wye':
        return c_of('wye_bullhead', c), 'bull head 90 deg wye'
    if role == 'offset':
        # 'offset' is the ASHRAE K multiplier, not a C: C = K x single elbow C.
        k = c_of('offset', c)
        return (k * elbow_c(is_round, c),
                'offset, K %.2f x %s elbow C' % (k, 'round' if is_round else 'rect'))
    if role == 'transition':
        val = transition_c(upstream_area_ft2, downstream_area_ft2, c)
        if val == c_of('transition_expansion', c) and val != 0.0:
            return val, 'transition expansion'
        if val == c_of('transition_contraction', c) and val != 0.0:
            return val, 'transition contraction'
        return 0.0, 'transition, size change unreadable (UNPRICED)'
    return 0.0, 'unrecognised fitting (UNPRICED)'


# ── Duct accessories: components, not fittings ───────────────────────────────
#
# A balancing damper is not a fitting and has no C value in the worksheet. RJA's
# sheet carries it as a hand-entered known pressure drop in column D (its example
# uses 0.25 in. wc for an OBD), because a damper's drop is a cutsheet number and
# a function of how far it is throttled, not of duct geometry.
#
# RJA standard 0.15 in. wc from 2026-11-11 (Colin, "balancing damper at 0.15
# new standard"). History: 0.25 (Colin 2026-09-25, "most of the time the balancing damper will be
# slightly closed so maybe we lean towards the .25") AFTER being checked against
# a real cutsheet: Ruskin PDD-109 galvanized steel airfoil averages 0.058 in. wc
# over all 112 sizes at 1000 FPM, and reads 0.03 at 24 x 24. That is the WIDE
# OPEN number. Sizing a fan off a wide open balancing damper under-predicts the
# static a balanced system actually needs, so the catalog figure is recorded
# here as evidence, not adopted as the default. Do not "correct" 0.15 to 0.06.
#
# NOT read from the Revit family. The `Balancing Damper - Round` family in
# Grantham 4 MP carries an instance parameter "Pressure Drop = 1.00 in-wg",
# which is almost certainly Revit content boilerplate rather than a real
# selection: a balancing damper near wide open is an order of magnitude below
# that, and 15 of them at 1.00 would swamp every other loss in the system. The
# built-in RBS_DUCT_PRESSURE_DROP is empty, which is what Revit would populate
# if its own pressure-loss calc had ever been run. So the drop is a user input,
# and the count comes from the model.
# Accessory family name -> COMPONENT_TABLE key. First match wins. The keyword
# sets are disjoint, so a fire or smoke damper can never inherit the balancing
# damper's value and vice versa; anything matching none of them comes back None
# and the caller reports it as an uncounted accessory rather than pricing it
# wrong. Backdraft dampers are their own key (Colin, 2026-11-02).
#
# fire_damper defaults to 0.05, NOT to the balancing damper's 0.15 (Colin
# 2026-09-25, superseding the 2026-09-24 "default same as damper"). A balancing
# damper earns more because it spends its life throttled; a fire or smoke damper
# is open or it is closed, so its catalog wide open figure IS its design
# figure. Ruskin SDPDD-799 (AIR PERFORMANCE DATA FOR ALL SMOKE DAMPERS, SD60 /
# 60-2 / 37 / SD50 and SD36 / 35 / 34) puts an SD series damper between 0.017
# and 0.031 in. wc at 1000 FPM face velocity across its whole size table, so
# 0.05 sits above every published value and stays conservative.
#
# Note the provenance difference: the diffuser 0.05 and balancing damper (0.25
# then, 0.15 RJA standard from 2026-11-11) are the two column D entries in the worksheet's filled example, whereas the
# worksheet has no fire damper row at all, so 0.05 here is a cutsheet figure
# rounded up, not an RJA published number. The report prints each component's
# count and the rate applied, so the number in use is always visible.
_ACCESSORY_ROLES = (
    ('damper',      ('balancing damper', 'balance damper', 'obd', 'opposed blade',
                     'volume damper')),
    ('zone_damper', ('zone damper',)),
    ('fire_damper', ('fire damper', 'smoke damper', 'fire/smoke', 'fire smoke')),
    ('backdraft',   ('backdraft', 'back draft', 'gravity damper')),
)
# Short tags matched as whole words only, so 'mvd' never hits inside a longer
# word (Colin, 2026-11-04: a manual volume damper is a balancing damper).
_ACCESSORY_WORDS = (
    ('damper', ('mvd',)),
)


def classify_accessory(family_name):
    """COMPONENT_TABLE key for a duct accessory, or None if it is not priced."""
    if not family_name:
        return None
    name = family_name.lower()
    for key, keywords in _ACCESSORY_ROLES:
        for kw in keywords:
            if kw in name:
                return key
    for key, words in _ACCESSORY_WORDS:
        for w in words:
            if re.search(r'(?<![a-z0-9])%s(?![a-z0-9])' % re.escape(w), name):
                return key
    log.info('classify_accessory: not priced -> %r', family_name)
    return None


def is_balancing_damper(family_name):
    """Kept for callers that only care about the balancing case."""
    return classify_accessory(family_name) == 'damper' 
