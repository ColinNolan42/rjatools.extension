# -*- coding: ascii -*-
# sizing_engine.py
# IFGC Longest Run Method gas pipe sizing engine.
# Pure Python - no Revit API calls. All table lookups via gas_tables.py.
#
# IronPython 2.7

import gas_tables
import shared_params


# ---------------------------------------------------------------------------
# Nominal size -> decimal inches mapping
# Used when writing sizes back to Revit (Size Gas script converts to feet).
# Keys must match pipe_sizes_nominal strings in ifgc_gas_sizing_tables.json.
# ---------------------------------------------------------------------------

MIN_PIPE_INCHES = 0.75  # 3/4" firm minimum regardless of table result

NOMINAL_TO_INCHES = {
    # Schedule 40 Steel and PE Plastic Pipe (standard nominal sizes)
    "1/2":   0.5,
    "3/4":   0.75,
    "1":     1.0,
    "1-1/4": 1.25,
    "1-1/2": 1.5,
    "2":     2.0,
    "2-1/2": 2.5,
    "3":     3.0,
    "4":     4.0,
    "5":     5.0,
    "6":     6.0,
    "8":     8.0,
    "10":    10.0,
    "12":    12.0,
    # Semirigid Copper Tubing, nominal K&L sizes per IFGC Table 402.4(8)-(14)
    # and (29)-(31). The ACR column of those tables is stored separately in
    # the JSON (pipe_sizes_acr); 1.625 in. is the OUTSIDE diameter of
    # 1-1/2 K&L, not a size of its own.
    "1/4 K&L":   0.25,
    "3/8 K&L":   0.375,
    "1/2 K&L":   0.5,
    "5/8 K&L":   0.625,
    "3/4 K&L":   0.75,
    "1 K&L":     1.0,
    "1-1/4 K&L": 1.25,
    "1-1/2 K&L": 1.5,
    "2 K&L":     2.0,
    # Polyethylene plastic tubing, CTS nominal OD, Tables 402.4(23), (24), (37)
    "1/2 CTS":   0.5,
    "3/4 CTS":   0.75,
    "1 CTS":     1.0,
    # CSST (approximate nominal equivalent per EHD designation)
    "EHD-13": 0.25,
    "EHD-15": 0.375,
    "EHD-18": 0.5,
    "EHD-19": 0.5,
    "EHD-23": 0.75,
    "EHD-25": 0.75,
    "EHD-30": 1.0,
    "EHD-31": 1.0,
    "EHD-37": 1.25,
    "EHD-39": 1.25,
    "EHD-46": 1.5,
    "EHD-48": 1.5,
    "EHD-60": 2.0,
    "EHD-62": 2.0,
}


def nominal_for_diameter(table_id, diameter_in, tolerance_in=0.1):
    """The table's own nominal size name for a drawn pipe diameter, or None.

    The inverse map is built from gas_tables.list_pipe_sizes(table_id) only,
    so a copper pipe reads as '1 K&L' on a copper table and a CSST pipe as
    an EHD name on a CSST table, never as the steel name that shares its
    diameter (Colin, 2026-11-02). Where two names in the same table share a
    diameter (EHD-18 and EHD-19 are both 1/2 in.), the first, the smaller
    and lower capacity one, is kept, which is the conservative read.

    Args:
        table_id:     IFGC table the pipe is checked on.
        diameter_in:  drawn diameter, inches.
        tolerance_in: largest difference accepted, inches.

    Returns:
        str nominal size name from that table, or None when no size in the
        table is within tolerance_in.
    """
    inverse = {}
    for nominal in gas_tables.list_pipe_sizes(table_id):
        inches = NOMINAL_TO_INCHES.get(nominal)
        if inches is not None and inches not in inverse:
            inverse[inches] = nominal
    if not inverse or diameter_in is None:
        return None
    closest = min(inverse.keys(), key=lambda k: abs(k - diameter_in))
    if abs(closest - diameter_in) < tolerance_in:
        return inverse[closest]
    return None


# ---------------------------------------------------------------------------
# Heat Content of Gas -> CFH conversion (RJA standard)
# ---------------------------------------------------------------------------

def mbh_to_cfh(demand_mbh, heat_content_btu_per_cf):
    """Convert an MBH gas load to the CFH figure compared against IFGC
    Table 402.4 capacities.

    RJA standard (2026-09-23): CFH = BTUH / Heat Content of Gas. Heat
    Content of Gas is project/location-specific (get it from the utility),
    not a fixed altitude derate - this is the ONLY adjustment applied to
    gas pipe sizing. Matches RJA's real "Low Pressure Gas Size.xls" calc
    template. At sea level (1000 BTU/CF), CFH = MBH exactly.

    Args:
        demand_mbh:               float  cumulative downstream load, MBH.
        heat_content_btu_per_cf:  float  project/location Heat Content of
                                  Gas, BTU per actual cubic foot.

    Returns:
        float  CFH.
    """
    if heat_content_btu_per_cf <= 0:
        return float("inf")
    return (demand_mbh * 1000.0) / heat_content_btu_per_cf


def heat_content_for_table(table_id, heat_content_btu_per_cf,
                           propane_heat_content_btu_per_cf=None):
    """The heat content a table's demand is converted with, or None.

    None for a table in MBH (no conversion). A propane table in CFH (2024
    IFGC Table 402.4(37), the only one) uses the propane heat content,
    default shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF; every other
    CFH table uses the natural gas heat content entered in the dialog
    (Colin, 2026-11-20). The table is identified from its metadata
    (gas_tables.is_propane_table), not its id.
    """
    if gas_tables.table_units(table_id) == "MBH":
        return None
    if gas_tables.is_propane_table(table_id):
        if propane_heat_content_btu_per_cf is None:
            return shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF
        return propane_heat_content_btu_per_cf
    return heat_content_btu_per_cf


def demand_in_table_units(demand_mbh, table_id, heat_content_btu_per_cf,
                          propane_heat_content_btu_per_cf=None):
    """The demand to compare with a table's capacities, in that table's units.

    IFGC Tables 402.4(25) to (36) (propane) publish capacity in MBH
    (thousands of Btu per hour); every other table publishes CFH. An MBH
    table is compared with the MBH load directly, so heat content has no
    effect on it (Colin, 2026-11-04). A CFH table uses mbh_to_cfh() with
    the heat content heat_content_for_table() picks: the propane value for
    the propane CFH Table 402.4(37), the natural gas value otherwise.

    Returns:
        (value, units)  float demand and "MBH" or "CFH".
    """
    units = gas_tables.table_units(table_id)
    if units == "MBH":
        return float(demand_mbh), units
    heat = heat_content_for_table(table_id, heat_content_btu_per_cf,
                                  propane_heat_content_btu_per_cf)
    return mbh_to_cfh(demand_mbh, heat), units


# ---------------------------------------------------------------------------
# Low/High Pressure pipe capacity formulas (RJA standard, 2026-09-23)
#
# Ported directly from RJA's real calc templates ("Template Low Pressure Gas
# Size.xls" and "Template - High Pressure Gas Size.xlsx",
# FOR CLAUDE\Calc Tools\Plumbing\Gas Piping) via their live Excel formulas
# (read through COM, not the flattened values), then numerically verified
# to reproduce those workbooks' exact computed capacities. This is a
# DIFFERENT methodology from the discrete IFGC Appendix A capacity tables
# in ifgc_gas_sizing_tables.json (which are fixed at 0.60 specific gravity
# with no adjustment mechanism) - these formulas are genuinely Specific
# Gravity - sensitive and are RJA's own standard for both low and high
# pressure sizing, superseding the discrete table lookup.
# ---------------------------------------------------------------------------

LOW_PRESSURE_K_BINS = [
    # (K constant, max diameter this bin covers, in.) - from the Low
    # Pressure workbook's "Table" sheet Q1:T6 (its own named categories:
    # "3/4"-1"", "1-1/2"", "2"", "3"", "4""). No category exists above 4" -
    # per Colin, a low-pressure system needing more than 4" should be
    # stepped up to a higher design pressure (High Pressure/Weymouth-Cox
    # method) instead, not extrapolated.
    (1000.0, 1.0),
    (1100.0, 1.5),
    (1200.0, 2.0),
    (1300.0, 3.0),
    (1400.0, 4.0),
]

LOW_PRESSURE_MAX_DIAMETER_IN = 4.0


def _low_pressure_required_diameter(demand_cfh, k, specific_gravity,
                                     length_ft, pressure_loss_inwc):
    """Inverse of the Low Pressure workbook's capacity formula - the
    diameter (in.) that would exactly carry demand_cfh at the given K."""
    length_factor = length_ft / 3.59
    return ((demand_cfh / k) ** 2 * specific_gravity * length_factor
             / pressure_loss_inwc) ** 0.2


def low_pressure_required_diameter(demand_cfh, specific_gravity, length_ft,
                                    pressure_loss_inwc):
    """Required pipe diameter (in.) for demand_cfh under RJA's Low Pressure
    formula, resolving the workbook's manual "guess a size category, check
    for self-consistency" step automatically instead of requiring a human
    guess.

    The workbook's capacity formula (Capacity = K * sqrt(D^5 * PressureLoss
    / (SpecificGravity * (Length_ft/3.59)))) uses one K constant, chosen by
    which of 5 named pipe-size categories the answer is expected to fall
    in (LOW_PRESSURE_K_BINS) - the same K then applies to every diameter
    checked against it. Rather than guess, this tries each category's own
    K, computes what diameter would be required at that K, and returns the
    one that is self-consistent (falls within that same category's own
    diameter range) - the same condition a person manually iterating the
    spreadsheet would be checking for by eye.

    Raises:
        ValueError: if no category is self-consistent within 4" - per
                    Colin (2026-09-23), a real design would step up to a
                    higher pressure class rather than use a pipe this
                    large at low pressure; this is not extrapolated.
    """
    prev_max = 0.0
    for k, max_diameter in LOW_PRESSURE_K_BINS:
        d = _low_pressure_required_diameter(
            demand_cfh, k, specific_gravity, length_ft, pressure_loss_inwc)
        if prev_max < d <= max_diameter or (prev_max == 0.0 and d <= max_diameter):
            return d
        prev_max = max_diameter
    raise ValueError(
        "Demand {:.1f} CFH requires more than {:.0f}\" pipe under the Low "
        "Pressure method - step up to a higher design pressure (High "
        "Pressure / Weymouth-Cox sizing) instead.".format(
            demand_cfh, LOW_PRESSURE_MAX_DIAMETER_IN))


def low_pressure_capacity_cfh(diameter_in, specific_gravity, length_ft,
                               pressure_loss_inwc):
    """Capacity (CFH) of a given pipe diameter under RJA's Low Pressure
    formula, using the K constant for whichever named category
    diameter_in itself falls into (LOW_PRESSURE_K_BINS)."""
    k = None
    for bin_k, max_diameter in LOW_PRESSURE_K_BINS:
        if diameter_in <= max_diameter + 1e-9:
            k = bin_k
            break
    if k is None:
        raise ValueError(
            "{:.3f}\" exceeds the Low Pressure method's {:.0f}\" scope."
            .format(diameter_in, LOW_PRESSURE_MAX_DIAMETER_IN))
    length_factor = length_ft / 3.59
    return k * ((diameter_in ** 5) * pressure_loss_inwc
                / (specific_gravity * length_factor)) ** 0.5


def weymouth_capacity_cfh(diameter_in, inlet_absolute_psi, outlet_absolute_psi,
                           specific_gravity, length_ft, atm_pressure_psi):
    """High Pressure capacity (CFH) via the Weymouth Formula, for pipe 3"
    and larger. Ported verbatim from the High Pressure workbook:
    Q = 18.062 x (T/P) x sqrt((P1^2 - P2^2) x D^(16/3) / (G x T1 x L))
    where T = 520 (absolute temp, deg R, fixed), T1 = T+60 = 580 (flowing
    temp), P = atm_pressure_psi (base pressure), P1/P2 = inlet/outlet
    ABSOLUTE pressure (gauge + atm_pressure_psi), L = length in miles.
    """
    T = 520.0
    T1 = T + 60.0
    length_miles = length_ft / 5280.0
    return (18.062 * (T / atm_pressure_psi)
            * ((inlet_absolute_psi ** 2 - outlet_absolute_psi ** 2)
               * diameter_in ** (16.0 / 3.0)
               / (specific_gravity * T1 * length_miles)) ** 0.5)


def cox_capacity_cfh(diameter_in, inlet_absolute_psi, outlet_absolute_psi,
                      specific_gravity, length_ft):
    """High Pressure capacity (CFH) via the Cox Formula, for pipe under 3".
    Ported verbatim from the High Pressure workbook:
    Q = 33.3 x sqrt((P1^2 - P2^2) x D^5 / (G x L)), L = length in miles.
    """
    length_miles = length_ft / 5280.0
    return 33.3 * ((inlet_absolute_psi ** 2 - outlet_absolute_psi ** 2)
                    * (diameter_in ** 5) / (specific_gravity * length_miles)) ** 0.5


def high_pressure_capacity_cfh(diameter_in, inlet_absolute_psi,
                                outlet_absolute_psi, specific_gravity,
                                length_ft, atm_pressure_psi):
    """Dispatches to the Weymouth Formula (>=3") or Cox Formula (<3"),
    matching the High Pressure workbook's own two-section split."""
    if diameter_in >= 3.0:
        return weymouth_capacity_cfh(
            diameter_in, inlet_absolute_psi, outlet_absolute_psi,
            specific_gravity, length_ft, atm_pressure_psi)
    return cox_capacity_cfh(
        diameter_in, inlet_absolute_psi, outlet_absolute_psi,
        specific_gravity, length_ft)


# ---------------------------------------------------------------------------
# Main sizing function
# ---------------------------------------------------------------------------

def _leads_only_to(edge, graph, error_ids):
    """Sorted ids of the data error fixtures a pipe leads to, when every
    terminal downstream of it is one of error_ids; else []. A terminal is a
    gas fixture or a node nothing leaves (a cap). Joints are walked through."""
    out = {}
    for e in graph.edges.values():
        out.setdefault(e.from_node_id, []).append(e.to_node_id)
    children = getattr(graph, "node_children", None) or {}
    terminals, seen, stack = set(), set(), [edge.to_node_id]
    while stack:
        nid = stack.pop()
        if nid is None or nid in seen:
            continue
        seen.add(nid)
        node = graph.nodes.get(nid)
        nxt = [i for i in out.get(nid, []) if i is not None]
        nxt += list(children.get(nid, []))
        if (node is not None and node.is_gas_fixture) or not nxt:
            terminals.add(nid)
            continue
        stack.extend(nxt)
    if terminals and terminals <= error_ids:
        return sorted(terminals)
    return []


def _zone_label(graph, key):
    """Human label for the system fed by the meter or a PRV."""
    if key == graph.origin_id:
        return "Meter to regulator(s)" if graph.midstream_prv_ids else "Meter"
    return "After PRV {}".format(key)


def _zone_has_pipe(graph, key):
    """True when any pipe with a downstream end belongs to the system fed by
    the meter or PRV key (its run_key)."""
    for edge in graph.edges.values():
        if edge.to_node_id is not None and getattr(edge, "run_key", None) == key:
            return True
    return False


def _build_zone_contexts(graph, table_id, downstream_table_id, overall_run_ft):
    """Table, pipe sizes and longest-run row for each system being sized.

    Without a downstream table there is one context (key None) using the
    whole-system longest run - exactly the behaviour before regulators were
    supported. With one, the meter's system uses table_id and each PRV's
    system uses downstream_table_id, each on its OWN longest run (IFGC A103.1:
    one length per system, and a regulator splits the piping into systems).

    Returns:
        dict  key -> {"table_id", "pipe_sizes", "run_ft", "row_ft", "label",
                      "farthest_name"}
    """
    if downstream_table_id is None:
        row_ft, _ = gas_tables.get_length_row(table_id, overall_run_ft)
        return {None: {
            "table_id": table_id,
            "pipe_sizes": gas_tables.list_pipe_sizes(table_id),
            "run_ft": overall_run_ft,
            "row_ft": row_ft,
            "label": "Meter",
            "farthest_name": (graph.longest_run or {}).get(
                "farthest_fixture_name", ""),
        }}

    contexts = {}
    for key, run in graph.zone_runs.items():
        this_table = table_id if key == graph.origin_id else downstream_table_id
        label = _zone_label(graph, key)
        run_ft = run["total_length_feet"]
        if run_ft <= 0 and not _zone_has_pipe(graph, key):
            # Nothing to size in this system: the meter is joined straight
            # to the mid-stream PRV with no pipe between them (n=22). It
            # keeps a context, at the table's first row, so the result and
            # the console still have the meter's table.
            contexts[key] = {
                "table_id": this_table,
                "pipe_sizes": gas_tables.list_pipe_sizes(this_table),
                "run_ft": 0.0,
                "row_ft": gas_tables.first_length_row(this_table),
                "label": label,
                "farthest_name": "no pipe, joined straight to the regulator",
                "empty": True,
            }
            continue
        if run_ft <= 0:
            raise ValueError(
                "{}: no fixture found downstream, so there is no run to "
                "size. Check that its gas appliances are connected and have "
                "GAS_LOAD_MBH.".format(label))
        try:
            row_ft, _ = gas_tables.get_length_row(this_table, run_ft)
        except ValueError as e:
            raise ValueError("{}: {}".format(label, str(e)))
        contexts[key] = {
            "table_id": this_table,
            "pipe_sizes": gas_tables.list_pipe_sizes(this_table),
            "run_ft": run_ft,
            "row_ft": row_ft,
            "label": label,
            "farthest_name": run.get("farthest_fixture_name", ""),
        }
    return contexts


def _largest_size(table_id, run_ft, sizes):
    """(size, capacity) of the largest size the table lists at this run, or
    None."""
    for size in reversed(list(sizes)):
        try:
            return size, gas_tables.get_capacity(table_id, run_ft, size)
        except ValueError:
            continue
    return None


def minimum_note(selected):
    """The note on a pipe raised to the firm 3/4 in. minimum. A table with
    no 3/4 size (CTS: 1/2, 1) names the size it went to (Colin, 2026-12-02,
    G14-MA: a 1 CTS pipe read "upsized to 3/4\" firm minimum")."""
    if abs(NOMINAL_TO_INCHES.get(selected, 0.0) - MIN_PIPE_INCHES) < 1e-6:
        return "upsized to 3/4\" firm minimum"
    return ("upsized to {0}, the smallest size at or above the 3/4\" firm "
            "minimum".format(selected))


def capacity_error_text(errors):
    """One line per demand and table limit, with the pipes that carry it
    (Colin, 2026-12-02, G8-1: six identical lines for one main), then what
    to do."""
    groups = []
    seen = {}
    for e in errors:
        key = (e["demand"], e["row_ft"], e["table_id"])
        if key not in seen:
            seen[key] = len(groups)
            groups.append((e, []))
        groups[seen[key]][1].append(str(e["pipe_id"]))
    lines = []
    for e, ids in groups:
        big = e.get("largest")
        limit = ""
        if big:
            limit = " ({0}, {1:g} {2})".format(
                big[0], float(big[1]), e.get("units") or "CFH")
        lines.append(
            "{0} is more than the largest pipe on Table {1} at the {2:.0f} ft "
            "row{3}. Pipe{4} {5}.".format(
                e["demand"], e["table_id"], e["row_ft"], limit,
                "s" if len(ids) > 1 else "", ", ".join(ids)))
    lines.append("")
    lines.append("Use a higher pressure table, or size per IFGC A104.")
    return "\n".join(lines)


def size_system(graph, pipe_material, inlet_pressure_psi, table_id=None,
                 heat_content_btu_per_cf=None, downstream_table_id=None,
                 propane_heat_content_btu_per_cf=None):
    """Size every pipe segment using the IFGC Longest Run Method.

    Per IFGC A103.1:
      - One longest run length is used for ALL segments.
      - Each segment is sized for its cumulative downstream demand (CFH).
      - Smallest nominal size whose table capacity >= demand is selected.
      - CFH = BTUH / Heat Content of Gas (see mbh_to_cfh()) - the sole
        adjustment applied when converting MBH demand to CFH for table
        lookup. Per Colin (2026-09-23): this Heat Content conversion is
        the only piece of the real Low/High Pressure Excel calc templates
        that belongs in this tool - pipe capacity/sizing itself stays on
        the discrete IFGC Table 402.4 lookup (gas_tables.get_capacity()),
        not the templates' own K-constant/Weymouth/Cox capacity formulas
        (see low_pressure_capacity_cfh()/high_pressure_capacity_cfh()
        above - verified working, kept for possible future use, but not
        called from here).

    Args:
        graph:               NetworkGraph from pipe_graph.build_network()
        pipe_material:       str  e.g. "Schedule 40 Steel"
        inlet_pressure_psi:  float  supply pressure at the meter (used if
                             table_id is None)
        table_id:            str  optional - IFGC table ID to use directly,
                             e.g. "402.4(2)". When supplied, inlet_pressure_psi
                             is stored in the result but not used for lookup.
        heat_content_btu_per_cf: float  project/location Heat Content of
                             Gas, BTU per actual cubic foot. Defaults to
                             shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF
                             (Denver) if not supplied. Used for every CFH
                             table except a propane one.
        propane_heat_content_btu_per_cf: float  heat content for a propane
                             table published in CFH (402.4(37) only),
                             default shared_params.
                             DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF. Applied
                             per system, so 402.4(37) after a PRV uses it
                             (Colin, 2026-11-20).
        downstream_table_id: str  optional - IFGC table for the piping
                             downstream of a mid-stream PRV. When supplied
                             the graph shall contain at least one mid-stream
                             PRV (see pipe_graph._classify_midstream_prvs); pipes
                             on the meter side use table_id, pipes after a
                             PRV use this table, and each of those systems is
                             sized on its own longest run. When None the
                             whole graph is one system (PRVs, if any, are
                             ignored).

    Returns:
        dict with keys:
            sizes                 {pipe_element_id (int): nominal_size (str)}
            table_id              str  e.g. "402.4(2)"  (the meter's table)
            table_length_used_ft  float  (table row of the meter's system)
            longest_run_ft        float  (the meter's system when zoned,
                                  else the whole system)
            pipe_material         str
            inlet_pressure_psi    float
            heat_content_btu_per_cf  float  (natural gas, as entered)
            propane_heat_content_btu_per_cf  float
            downstream_table_id   str or None
            zones                 list of dicts - one per system sized
                                  (label, table_id, run_ft, row_ft,
                                  farthest_name, heat_content_btu_per_cf:
                                  the value that system's demand used, None
                                  on an MBH table)
            edge_context          {pipe_id: {"table_id", "longest_run_ft"}}
                                  the table and run each pipe was sized on
            segment_detail        list of dicts - one per sized segment
            unsized_zero_load     list of dicts {pipe_id, fixture_ids,
                                  table_id}: pipes that lead only to 0 MBH
                                  data error fixtures, left unsized

    Raises:
        ValueError: If longest run is missing, table not available, any
                    pipe demand exceeds the maximum table capacity, or a
                    downstream table is given with no PRV / with nested PRVs.
    """
    if heat_content_btu_per_cf is None:
        heat_content_btu_per_cf = shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF
    if propane_heat_content_btu_per_cf is None:
        propane_heat_content_btu_per_cf = (
            shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF)

    if graph.longest_run is None:
        raise ValueError(
            "Longest run not found. Run Diagnose and verify the system "
            "has at least one reachable fixture before sizing.")

    longest_run_ft = graph.longest_run["total_length_feet"]
    if longest_run_ft <= 0:
        name = (graph.longest_run.get("farthest_fixture_name") or "").strip()
        raise ValueError(
            "The longest run is 0 ft: {0} is connected straight to the meter "
            "outlet with no pipe between them. Draw the gas pipe from the "
            "meter to the fixture cap, then run Gas Sizer again.".format(
                name or "the fixture"))

    if table_id is None:
        table_id = gas_tables.select_table(inlet_pressure_psi, pipe_material)
    else:
        gas_tables.get_table(table_id)  # validate table exists

    zoned = downstream_table_id is not None
    if zoned:
        gas_tables.get_table(downstream_table_id)  # validate table exists
        if not graph.midstream_prv_ids:
            raise ValueError(
                "A downstream table was given but no mid-stream pressure "
                "regulating valve was found. A PRV counts as mid-stream when "
                "more than {:g} ft of pipe runs downstream of it; nearer "
                "ones are equipment PRVs and are ignored.".format(
                    shared_params.PRV_MIDSTREAM_MIN_DOWNSTREAM_FT))
        if graph.nested_prv_ids:
            raise ValueError(
                "Mid-stream PRV(s) {} sit downstream of another mid-stream "
                "PRV. Only a single step down is supported.".format(
                    ", ".join(str(i) for i in graph.nested_prv_ids)))

    contexts = _build_zone_contexts(
        graph, table_id, downstream_table_id, longest_run_ft)
    meter_key = graph.origin_id if zoned else None
    meter_ctx = contexts[meter_key]
    table_length_used = meter_ctx["row_ft"]
    if zoned:
        longest_run_ft = meter_ctx["run_ft"]

    sizes = {}
    segment_detail = []
    sizing_errors = []
    edge_context = {}
    # Pipes that lead only to 0 MBH (data error) fixtures: left unsized and
    # listed, never written at the minimum (Colin, 2026-11-20).
    error_ids = set(d.get("element_id") for d in
                    (getattr(graph, "data_errors", None) or []))
    unsized_zero_load = []

    def _apply_minimum(nom, pipe_sizes_list):
        """If nom is smaller than MIN_PIPE_INCHES, return the first size in
        pipe_sizes_list whose decimal equivalent meets the minimum."""
        if NOMINAL_TO_INCHES.get(nom, 0.0) >= MIN_PIPE_INCHES:
            return nom, False
        for s in pipe_sizes_list:
            if NOMINAL_TO_INCHES.get(s, 0.0) >= MIN_PIPE_INCHES:
                return s, True
        return nom, False  # fallback: no larger size available

    for edge in graph.edges.values():
        # Skip open-ended pipes - no downstream node to size for
        if edge.to_node_id is None:
            continue

        demand_mbh = edge.cumulative_load_mbh

        # Which system this pipe belongs to sets its table and its run. A
        # pipe with no zone (not reached by the zone walk) is treated as
        # meter-side.
        ctx = contexts.get(edge.run_key if zoned else None)
        if ctx is None:
            ctx = meter_ctx
        e_table_id = ctx["table_id"]
        e_sizes    = ctx["pipe_sizes"]
        e_run_ft   = ctx["run_ft"]
        e_row_ft   = ctx["row_ft"]
        edge_context[edge.element_id] = {
            "table_id":       e_table_id,
            "longest_run_ft": e_run_ft,
        }

        # Demand in the table's own units: CFH = BTUH / Heat Content of Gas
        # for a CFH table (the propane value on 402.4(37)), the MBH load
        # itself for a propane MBH table (see demand_in_table_units()).
        demand_cfh_effective, e_units = demand_in_table_units(
            demand_mbh, e_table_id, heat_content_btu_per_cf,
            propane_heat_content_btu_per_cf)

        # Zero demand: the smallest size at or above the firm minimum that
        # has a published capacity at this run. Copper tables leave the small
        # sizes blank at long rows, so the first size can have no value
        # (Colin, 2026-11-02).
        if demand_mbh <= 0 and error_ids:
            only = _leads_only_to(edge, graph, error_ids)
            if only:
                unsized_zero_load.append({"pipe_id": edge.element_id,
                                          "fixture_ids": only,
                                          "table_id": e_table_id})
                continue

        if demand_mbh <= 0:
            selected = None
            capacity_at_size = None
            upsized = False
            at_min = [s for s in e_sizes
                      if NOMINAL_TO_INCHES.get(s, 0.0) >= MIN_PIPE_INCHES]
            for s in (at_min or e_sizes):
                try:
                    capacity_at_size = gas_tables.get_capacity(
                        e_table_id, e_run_ft, s)
                except ValueError:
                    continue
                selected = s
                upsized = (s != e_sizes[0])
                break
            if selected is None:
                sizing_errors.append(
                    "Pipe {}: zero demand, and no size in Table {} has a "
                    "published capacity at {:.0f} ft.".format(
                        edge.element_id, e_table_id, float(e_row_ft)))
                continue
            note = "zero demand - minimum size assigned"
            if upsized:
                note += " (smallest published size at or above the 3/4\" " \
                        "firm minimum)"
            segment_detail.append({
                "pipe_id":             edge.element_id,
                "demand_mbh":          0.0,
                "demand_cfh":          0.0,
                "selected_size":       selected,
                "capacity_mbh":        capacity_at_size,
                "units":               e_units,
                "table_id":            e_table_id,
                "note":                note
            })
            sizes[edge.element_id] = selected
            continue

        # Find smallest size whose capacity >= demand
        selected = None
        selected_capacity = None
        for size in e_sizes:
            try:
                capacity = gas_tables.get_capacity(
                    e_table_id, e_run_ft, size)
                if capacity >= demand_cfh_effective:
                    selected = size
                    selected_capacity = capacity
                    break
            except ValueError:
                # Size not available at this length - try the next size up
                continue

        if selected is None:
            if e_units == "MBH":
                demand_text = "{:.1f} MBH".format(float(demand_mbh))
            else:
                demand_text = "{:.1f} MBH ({:.1f} CFH)".format(
                    float(demand_mbh), float(demand_cfh_effective))
            sizing_errors.append({
                "pipe_id": edge.element_id, "demand": demand_text,
                "row_ft": float(e_row_ft), "table_id": e_table_id,
                "largest": _largest_size(e_table_id, e_run_ft, e_sizes),
                "units": e_units})
            continue

        selected, upsized = _apply_minimum(selected, e_sizes)
        if upsized:
            selected_capacity = gas_tables.get_capacity(
                e_table_id, e_run_ft, selected)

        sizes[edge.element_id] = selected
        segment_detail.append({
            "pipe_id":             edge.element_id,
            "demand_mbh":          round(demand_mbh, 1),
            "demand_cfh":          round(demand_cfh_effective, 1),
            "selected_size":       selected,
            "capacity_mbh":        selected_capacity,
            "units":               e_units,
            "table_id":            e_table_id,
            "note":                minimum_note(selected) if upsized else ""
        })

    if sizing_errors:
        raise ValueError(capacity_error_text(sizing_errors))

    ordered_keys = [meter_key] + sorted(
        k for k in contexts if k != meter_key)

    return {
        "sizes":                  sizes,
        "table_id":               table_id,
        "table_length_used_ft":   table_length_used,
        "longest_run_ft":         longest_run_ft,
        "pipe_material":          pipe_material,
        "inlet_pressure_psi":     inlet_pressure_psi,
        "heat_content_btu_per_cf": heat_content_btu_per_cf,
        "propane_heat_content_btu_per_cf": propane_heat_content_btu_per_cf,
        "downstream_table_id":    downstream_table_id,
        "zones":                  [
            {"label":         c["label"],
             "table_id":      c["table_id"],
             "run_ft":        c["run_ft"],
             "row_ft":        c["row_ft"],
             "farthest_name": c["farthest_name"],
             "empty": bool(c.get("empty")),
             "heat_content_btu_per_cf": heat_content_for_table(
                 c["table_id"], heat_content_btu_per_cf,
                 propane_heat_content_btu_per_cf)}
            for c in [contexts[k] for k in ordered_keys]],
        "edge_context":           edge_context,
        "segment_detail":         segment_detail,
        "unsized_zero_load":      unsized_zero_load,
    }

# ---------------------------------------------------------------------------
# Table load limits (Intended Use rows)
# ---------------------------------------------------------------------------

# Tables whose Intended Use row caps the load they may size. 2024 IFGC Table
# 402.4(13) Intended Use: "Pipe sizing between point of delivery and the
# house line regulator. Total load supplied by a single house line regulator
# not exceeding 150 cubic feet per hour." (PDF pages 149 and 150, read from
# the page image, 2026-11-04.) Tables 402.4(12) and (14) carry no such row.
TABLE_LOAD_LIMITS_CFH = {
    "402.4(13)": (150.0, "total load supplied by a single house line "
                         "regulator"),
}


def table_limit_warnings(table_id, demand_cfh, demand_mbh):
    """Pre-sizing warnings for a table used above its Intended Use load.

    Args:
        table_id:   the IFGC table the system is sized on.
        demand_cfh: the total system load in CFH (the meter sees it all).
        demand_mbh: the same load in MBH, for the message.

    Returns:
        list of warning strings, empty when the table has no limit or the
        load is within it.
    """
    limit = TABLE_LOAD_LIMITS_CFH.get(table_id)
    if limit is None or demand_cfh is None:
        return []
    limit_cfh, use = limit
    if float(demand_cfh) <= limit_cfh:
        return []
    return ["Table {} is limited to {:.0f} CFH (Intended Use: {}). This "
            "system carries {:.0f} CFH ({:.0f} MBH). Use Table 402.4(12) or "
            "(14), or size per IFGC A104.".format(
                table_id, limit_cfh, use, float(demand_cfh),
                float(demand_mbh))]


# ---------------------------------------------------------------------------
# Calculation basis
# ---------------------------------------------------------------------------

def basis_of_design_rows():
    """The gas sizing basis as (label, value) pairs for the dialog.

    Built from the constants the engine actually uses, so the dialog cannot
    state a basis different from the one the sizing ran on.

    Returns:
        List of (label, value) ASCII string pairs.
    """
    # The Longest run row follows from the dialog's Scope rows
    # (sizer_dialogs._EXISTING_BASIS_ROWS, Colin 2026-11-20).
    return [
        ("Code", gas_tables.code_edition() + ", Table 402.4 for the pipe "
                 "material, pressure and pressure drop selected above."),
        _developed_length_row(),
        _heat_content_row(),
        ("Specific gravity", "{:g}, matching the IFGC tables.".format(
            float(shared_params.SPECIFIC_GRAVITY))),
        ("Pipe size", "Smallest size in the table whose capacity covers the "
                      "demand, not smaller than {} in. (firm "
                      "minimum).".format(_min_size_label())),
        _midstream_row(),
    ]


def oneline_basis_rows():
    """The One-Line basis for its own dialog (Plan B). It sizes nothing.
    Colin, 2026-11-20: developed length, heat content, loads and the mid
    stream PRV equation only."""
    return [
        _developed_length_row(),
        _heat_content_row(),
        _loads_row(),
        _midstream_row(),
    ]


def gas_sizer_basis_rows():
    """The Gas Sizer basis: the sizing basis plus the loads rule and the
    TOTAL FLOW equation of the diagram notes (2026-12-02)."""
    return basis_of_design_rows() + [
        _loads_row(),
        ("Total flow", "TOTAL FLOW (CFH) = total connected load (MBH) x 1000 "
                       "/ heat content (BTU/CF), in the One-Line notes. Not "
                       "printed for a table in MBH."),
    ]


def _loads_row():
    """The fixture rule in plain words (Colin, 2026-12-02)."""
    return ("Loads", "GAS_LOAD_MBH and FIXTURE_NAME on each gas fixture or "
                     "cap. A fixture or cap at 0 MBH or with no name stops "
                     "the run. A name starting FUTURE draws a cap.")


def _developed_length_row():
    """Developed length = longest pipe run + fitting losses (Colin,
    2026-11-20), in equation form."""
    return ("Developed length",
            "L = sum of pipe lengths on the longest run (reducers counted "
            "as pipe) + fitting losses. "
            "Fitting losses = ({:g} ft x elbows) + ({:g} ft x tees).".format(
                float(shared_params.ELBOW_EQUIV_LENGTH_FT),
                float(shared_params.TEE_EQUIV_LENGTH_FT)))


def _heat_content_row():
    """Where heat content is used (Colin, 2026-11-20)."""
    return ("Heat content",
            "CFH = (MBH x 1000) / Heat Content (BTU/CF). Converts each "
            "pipe's MBH load to CFH for the Table 402.4 capacity lookup. "
            "Not used on Propane Tables 402.4(25) to (36), which publish "
            "capacity in MBH. Propane Table 402.4(37) is in CFH and uses the "
            "propane heat content (default {:.0f} BTU/CF).".format(float(
                shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF)))


def _midstream_row():
    """The mid stream PRV in equation form, no words on regulators
    (Colin, 2026-11-20)."""
    return ("Mid stream PRV",
            "MBH(PRV) = sum of appliance MBH downstream of the PRV. "
            "L(PRV) = developed length from the PRV to its farthest outlet. "
            "Pipe after the PRV is sized on the downstream table at L(PRV).")


def _min_size_label():
    """Nominal label of the firm minimum pipe size, e.g. '3/4'."""
    for nominal in ("1/2", "3/4", "1", "1-1/4", "1-1/2", "2"):
        if NOMINAL_TO_INCHES.get(nominal) == MIN_PIPE_INCHES:
            return nominal
    return "{:g}".format(float(MIN_PIPE_INCHES))


# ---------------------------------------------------------------------------
# Existing pipe check (existing building tie-in)
# ---------------------------------------------------------------------------

def check_existing_pipe(sizing_result, graph):
    """Check the existing pipe between the meter and the new connection.

    Colin, 2026-10-13: the entered existing size passes if its table capacity,
    at the existing length plus the new longest run, covers the existing load
    plus the new load. The existing pipe is never sized or resized, the
    caller only warns.

    Returns:
        None when the run did not start at an existing connection, else a
        dict: size_nominal, length_ft, existing_load_mbh, new_load_mbh,
        total_load_mbh, demand_cfh, capacity_cfh (None when the size is not
        in the table), units, run_ft, table_id, adequate (bool).
        demand_cfh and capacity_cfh are in the table's units, given by
        units: CFH, or MBH for a propane table 402.4(25) to (36).
    """
    existing = graph.existing
    if existing is None:
        return None

    origin = graph.nodes.get(graph.origin_id)
    new_load = origin.cumulative_load_mbh if origin is not None else 0.0
    total_load = existing["load_mbh"] + new_load
    heat = sizing_result.get("heat_content_btu_per_cf",
                             shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF)
    run_ft = sizing_result["longest_run_ft"]
    table_id = sizing_result["table_id"]
    demand_cfh, units = demand_in_table_units(
        total_load, table_id, heat,
        sizing_result.get("propane_heat_content_btu_per_cf"))

    try:
        capacity = gas_tables.get_capacity(
            table_id, run_ft, existing["size_nominal"])
    except ValueError:
        capacity = None     # size not in this table, or not at this length

    return {
        "size_nominal":      existing["size_nominal"],
        "length_ft":         existing["length_ft"],
        "existing_load_mbh": existing["load_mbh"],
        "new_load_mbh":      new_load,
        "total_load_mbh":    total_load,
        "demand_cfh":        demand_cfh,
        "capacity_cfh":      capacity,
        "units":             units,
        "run_ft":            run_ft,
        "table_id":          table_id,
        "adequate":          capacity is not None and capacity >= demand_cfh,
    }


def format_existing_check(check):
    """The existing pipe check as plain lines for the output window."""
    if check is None:
        return []
    units = check.get("units", "CFH")
    load_line = "Load carried:    {:.1f} MBH existing + {:.1f} MBH new = " \
                "{:.1f} MBH".format(
                    float(check["existing_load_mbh"]),
                    float(check["new_load_mbh"]),
                    float(check["total_load_mbh"]))
    if units != "MBH":
        load_line += " ({:.1f} {})".format(float(check["demand_cfh"]), units)
    lines = [
        "=== EXISTING PIPE, METER TO NEW CONNECTION (entered, not modeled) ===",
        "Existing size:   {}\"".format(check["size_nominal"]),
        "Existing length: {:.1f} ft, added to the new longest run".format(
            float(check["length_ft"])),
        load_line,
    ]
    if check["capacity_cfh"] is None:
        lines.append(
            "Capacity:        size {}\" is not in Table {} at {:.1f} ft. NOT "
            "CHECKED.".format(check["size_nominal"], check["table_id"],
                              float(check["run_ft"])))
    else:
        lines.append(
            "Capacity:        {:.0f} {} at {:.1f} ft developed length, Table "
            "{}".format(float(check["capacity_cfh"]), units,
                        float(check["run_ft"]), check["table_id"]))
    lines.append("Result:          {}".format(
        "ADEQUATE" if check["adequate"]
        else "NOT ADEQUATE - EXISTING PIPE WAS NOT RESIZED"))
    lines.append(
        "Basis: the new piping is assumed to be the longest run. The "
        "engineer shall verify that existing appliances farther from the "
        "meter still receive adequate gas.")
    return lines


# ---------------------------------------------------------------------------
# Downstream fixture helper
# ---------------------------------------------------------------------------

def _downstream_fixtures(start_node_id, graph):
    """Return list of fixture names reachable downstream from start_node_id."""
    names = []
    visited = set()
    stack = [start_node_id]

    while stack:
        nid = stack.pop()
        if nid is None or nid in visited:
            continue
        visited.add(nid)

        node = graph.nodes.get(nid)
        if node is None:
            continue

        if node.is_gas_fixture:
            names.append(node.fixture_name or "UNNAMED")
            continue

        for edge in graph.edges.values():
            if edge.from_node_id == nid and edge.to_node_id is not None:
                stack.append(edge.to_node_id)

        for child_id in graph.node_children.get(nid, []):
            stack.append(child_id)

    return names


def serves_text(edge, graph):
    """What a pipe serves: one fixture name, "trunk (N: A, B, C ...)" for
    several, or "" for an open end or no fixture."""
    if edge is None or edge.to_node_id is None:
        return ""
    fixtures = _downstream_fixtures(edge.to_node_id, graph)
    if len(fixtures) == 1:
        return fixtures[0]
    if len(fixtures) > 1:
        return "trunk ({}: {})".format(
            len(fixtures), ", ".join(fixtures[:3]) +
            (" ..." if len(fixtures) > 3 else ""))
    return ""


def _largest_nominal(sizes, node_id):
    """The largest of several nominal sizes by NOMINAL_TO_INCHES. Raises
    ValueError on a size that is unknown or unreadable (None), so a fitting
    is never sized below a pipe whose size could not be read."""
    best, best_in = None, None
    for pipe_id, nominal in sizes:
        inches = NOMINAL_TO_INCHES.get(nominal) if nominal else None
        if inches is None:
            raise ValueError(
                "fitting {}: the size of existing pipe {} could not be read "
                "('{}'), so it was not resized (it shall never be smaller "
                "than an existing pipe it joins).".format(
                    node_id, pipe_id, nominal))
        if best_in is None or inches > best_in:
            best, best_in = nominal, inches
    return best


def edge_table_id(sizing_result, edge):
    """The IFGC table a pipe of the graph is read on, or None.

    The table of its own system (size_system's edge_context, set from the
    edge's run_key: the meter table, or the downstream table after a mid
    stream PRV). None for an open ended pipe (no downstream node): size_system
    does not size it, so it has no system table and is never read on the
    meter table by default (review, 2026-11-20).
    """
    if getattr(edge, "to_node_id", None) is None:
        return None
    ctx = (sizing_result.get("edge_context") or {}).get(edge.element_id)
    if ctx is None:
        return None
    return ctx.get("table_id")


def fitting_resize_exempt(node, graph):
    """Why a node shall never be resized by the fitting resize, or None.

    The meter and every PRV are left at the size drawn: a regulator is
    selected by the designer, and a mid-stream PRV sits between two
    systems sized on different tables (n=29, Colin 2026-11-20).
    """
    if node is None:
        return None
    if node.element_id == getattr(graph, "origin_id", None):
        return "the gas meter (start of the run) is never resized"
    if getattr(node, "is_prv", False):
        return "a pressure regulating valve is never resized"
    return None


def fitting_target_size(node_id, graph, new_sizes, transition_ids=(),
                        existing_sizes=None):
    """Size a fitting or valve shall take: the highest load new pipe sized
    this run that touches it.

    A valve drawn at another size than its line has a transition on each
    side and touches no pipe (Horse Creek ball valve, 1-1/4" on a 2" line,
    2026-11-19). When no sized pipe touches the node, the pipes on the far
    side of a directly joined transition are used, so the valve takes the
    line size and Revit removes the transitions.

    A new fitting that also joins existing phase pipes (a new tee cut into an
    existing main) takes the largest size among ALL its pipes, existing at
    their modeled size and new at their new size, so it is never smaller
    than an existing pipe it joins (n=3, Colin 2026-11-20). An existing pipe
    alone never makes a fitting resize: a new pipe has to touch it.

    Args:
        node_id:        the fitting's element id.
        graph:          the sized NetworkGraph (edges, node_children).
        new_sizes:      {pipe element id: nominal size}, new pipes only.
        transition_ids: ids of the transitions in the graph.
        existing_sizes: {pipe element id: modeled nominal size or None} for
                        the existing phase pipes. None skips the rule.

    Returns:
        (nominal size or None, True when read through a transition).

    Raises:
        ValueError: an existing pipe on the fitting has no readable size.
    """
    existing_sizes = existing_sizes or {}
    children = getattr(graph, "node_children", None) or {}
    linked = set(children.get(node_id, []))
    for parent, kids in children.items():
        if node_id in kids:
            linked.add(parent)
    # only a tee looks through its reducers: an elbow joined to existing pipe
    # by a reducer keeps its new pipe size
    node = (getattr(graph, "nodes", None) or {}).get(node_id)
    is_tee = getattr(node, "node_type", None) == "tee"
    linked_transitions = ([n for n in linked if n in (transition_ids or ())]
                          if is_tee else [])

    def existing_on(nid):
        """(pipe id, modeled nominal) of the existing pipes touching nid."""
        return [(edge.element_id, existing_sizes[edge.element_id])
                for edge in graph.edges.values()
                if nid in (edge.from_node_id, edge.to_node_id)
                and edge.element_id in existing_sizes]

    def best_on(nid, through=()):
        size, load = None, -1
        touching = []      # (pipe id, nominal) of every new and existing pipe
        has_existing = False
        for edge in graph.edges.values():
            if nid not in (edge.from_node_id, edge.to_node_id):
                continue
            if edge.element_id in new_sizes:
                touching.append((edge.element_id, new_sizes[edge.element_id]))
                if edge.cumulative_load_mbh > load:
                    load = edge.cumulative_load_mbh
                    size = new_sizes[edge.element_id]
            elif edge.element_id in existing_sizes:
                touching.append((edge.element_id,
                                 existing_sizes[edge.element_id]))
                has_existing = True
        # An existing pipe joined through a reducer counts too (Colin,
        # 2026-12-07, G17 TN): a new tee drawn smaller than the existing
        # main it is cut into joins it through reducers, and was sized
        # down to its branch.
        for t in through:
            far = existing_on(t)
            if far:
                touching.extend(far)
                has_existing = True
        if size is not None and has_existing:
            size = _largest_nominal(touching, nid)
        return size, load

    size, _load = best_on(node_id, linked_transitions)
    if size is not None or not transition_ids:
        return size, False
    best, best_load = None, -1
    for nid in linked:
        if nid not in transition_ids:
            continue
        s, load = best_on(nid)
        if s is not None and load > best_load:
            best, best_load = s, load
    return best, best is not None


def sizing_rows(sizing_result, graph):
    """One dict per sized pipe, for the Size Gas console table.

    The same numbers format_sizing_output prints, as data (Plan B). Keys:
    pipe_id, serves, mbh, cfh (None on a table in MBH), units, size,
    capacity (table units, None when unsized), length_ft, status, note,
    table_id, zone (the system label). status is OK, MIN SIZE (zero load,
    minimum size assigned) or OVER TABLE (no size carries the load; the
    engine raises before this in practice, kept so a pipe is never dropped
    silently). Open ended pipes carry no size and have no row.
    """
    zones = sizing_result.get("zones") or []
    meter_label = zones[0]["label"] if zones else "Meter"
    labels = set(z["label"] for z in zones)
    zoned = bool(sizing_result.get("downstream_table_id"))

    def _zone(edge):
        if not zoned or edge is None:
            return meter_label
        label = _zone_label(graph, getattr(edge, "run_key", None))
        return label if label in labels else meter_label

    rows = []
    for d in sizing_result["segment_detail"]:
        edge = graph.edges.get(d["pipe_id"])
        units = d.get("units", "CFH")
        mbh = float(d["demand_mbh"])
        cfh = None
        if units != "MBH":
            cfh = float(d.get("demand_cfh", mbh))
        cap = d.get("capacity_mbh")
        rows.append({
            "pipe_id": d["pipe_id"],
            "serves": serves_text(edge, graph),
            "mbh": mbh,
            "cfh": cfh,
            "units": units,
            "size": d["selected_size"],
            "capacity": None if cap is None else float(cap),
            "length_ft": float(edge.length_feet) if edge else None,
            "status": "MIN SIZE" if mbh <= 0 else "OK",
            "note": d.get("note") or "",
            "table_id": d.get("table_id") or sizing_result["table_id"],
            "zone": _zone(edge),
        })
    sized = set(sizing_result["sizes"])
    for z in sizing_result.get("unsized_zero_load") or []:
        edge = graph.edges.get(z["pipe_id"])
        sized.add(z["pipe_id"])
        rows.append({
            "pipe_id": z["pipe_id"],
            "serves": serves_text(edge, graph),
            "mbh": 0.0,
            "cfh": None,
            "units": gas_tables.table_units(z["table_id"]),
            "size": "",
            "capacity": None,
            "length_ft": float(edge.length_feet) if edge else None,
            "status": "DATA ERROR",
            "note": "leads only to 0 MBH fixture(s) {}, not sized".format(
                ", ".join(str(i) for i in z["fixture_ids"])),
            "table_id": z["table_id"],
            "zone": _zone(edge),
        })
    for edge in graph.edges.values():
        if edge.to_node_id is None or edge.element_id in sized:
            continue
        rows.append({
            "pipe_id": edge.element_id,
            "serves": serves_text(edge, graph),
            "mbh": float(edge.cumulative_load_mbh),
            "cfh": None,
            "units": "CFH",
            "size": "",
            "capacity": None,
            "length_ft": float(edge.length_feet),
            "status": "OVER TABLE",
            "note": "no size in the table carries this load",
            "table_id": sizing_result["table_id"],
            "zone": _zone(edge),
        })
    return rows


# ---------------------------------------------------------------------------
# Diagnostic formatter
# ---------------------------------------------------------------------------

def format_sizing_output(sizing_result, graph):
    """Return a formatted string summarizing sizing results for the output window.

    Args:
        sizing_result: dict returned by size_system()
        graph:         NetworkGraph used for sizing

    Returns:
        str
    """
    lines = []

    # Total load and fixture count
    fixture_nodes = [n for n in graph.nodes.values() if n.is_gas_fixture]
    total_mbh = sum(n.gas_load_mbh for n in fixture_nodes)

    lines.append("=== SIZING RESULTS ===")
    lines.append("Table:         {}".format(sizing_result["table_id"]))
    lines.append("Table row:     {} ft  (longest run {:.2f} ft rounded up)".format(
        sizing_result["table_length_used_ft"],
        sizing_result["longest_run_ft"]))
    lines.append("Pipe material: {}".format(sizing_result["pipe_material"]))
    lines.append("Inlet PSI:     {}".format(sizing_result["inlet_pressure_psi"]))
    if sizing_result.get("downstream_table_id"):
        lines.append("Downstream:    {}  (after each PRV)".format(
            sizing_result["downstream_table_id"]))
        for z in sizing_result.get("zones", []):
            lines.append(
                "  {}: Table {}, longest run {:.2f} ft (row {} ft), "
                "farthest {}".format(
                    z["label"], z["table_id"], z["run_ft"], z["row_ft"],
                    z["farthest_name"] or "-"))
    table_units = gas_tables.table_units(sizing_result["table_id"])
    lines.append("Capacity in:   {}  (Table {} as published)".format(
        table_units, sizing_result["table_id"]))
    if table_units == "MBH":
        lines.append("Heat Content:  not used. The table is in MBH, so the "
                     "MBH load is compared directly.")
    else:
        # The propane value on a propane CFH table (402.4(37)), else the
        # natural gas value entered.
        lines.append("Heat Content:  {:.0f} BTU/CF".format(
            float(heat_content_for_table(
                sizing_result["table_id"],
                sizing_result.get(
                    "heat_content_btu_per_cf",
                    shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF),
                sizing_result.get("propane_heat_content_btu_per_cf")))))
    lines.append("Total load:    {:.1f} MBH  |  {} fixtures".format(
        float(total_mbh), len(fixture_nodes)))
    lines.append("")

    sizes = sizing_result["sizes"]
    lines.append("=== PIPE SIZES ({} segments) ===".format(len(sizes)))

    for detail in sizing_result["segment_detail"]:
        edge = graph.edges.get(detail["pipe_id"])
        length_str = "{:.1f}'".format(edge.length_feet) if edge else "?"

        # Downstream fixture label
        serves = serves_text(edge, graph)
        fixture_label = "  -> {}".format(serves) if serves else ""

        note = "  ({})".format(detail["note"]) if detail["note"] else ""
        if (sizing_result.get("downstream_table_id")
                and detail.get("table_id") == sizing_result["downstream_table_id"]
                and detail.get("table_id") != sizing_result["table_id"]):
            note += "  [Table {}]".format(detail["table_id"])
        units = detail.get("units", "CFH")
        cfh_note = ""
        if (units != "MBH" and abs(detail.get("demand_cfh", detail["demand_mbh"])
                                   - detail["demand_mbh"]) > 0.05):
            cfh_note = "  [{:.1f} {}]".format(detail.get("demand_cfh", 0.0),
                                              units)
        lines.append(
            "  [{}]  {:.1f} MBH{}  ->  {}\"  "
            "(cap {} {})  {}{}{}".format(
                detail["pipe_id"],
                detail["demand_mbh"],
                cfh_note,
                detail["selected_size"],
                int(detail["capacity_mbh"]),
                units,
                length_str,
                fixture_label,
                note))

    return "\n".join(lines)


def format_stub_report(skipped_stubs):
    """Return a formatted section listing fixture stub pipes that were skipped.

    Args:
        skipped_stubs: list of dicts with keys:
            pipe_id, fixture_name, demand_mbh, recommended_size

    Returns:
        str
    """
    if not skipped_stubs:
        return ""

    lines = ["=== FIXTURE STUB PIPES (not written - manually resize these) ==="]
    for s in skipped_stubs:
        lines.append(
            "  [{}]  {}  {:.1f} MBH  ->  recommend {}\"".format(
                s["pipe_id"],
                s["fixture_name"],
                s["demand_mbh"],
                s["recommended_size"]))
    return "\n".join(lines)
