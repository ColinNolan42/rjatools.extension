# -*- coding: ascii -*-
# gas_run.py
# The gas sizing pipeline (IFGC Longest Run Method), shared by the Gas
# Sizer and Size Gas buttons and the headless entry (pyRevit agent runtime).
#
#   dialog (Scope: New Construction or Connect into Existing) -> pick meter
#   or first new pipe -> traverse -> fixture data stop -> PRV zones -> size
#   -> report -> (Gas Sizer) One-Line gate and layout, nothing written yet
#   -> pre sizing warnings (yes/no) -> one TransactionGroup (one undo):
#   each pipe, then each fitting, then each fixture stub pipe in its own
#   transaction (revit_helpers.run_each); a pipe Revit rolls back undoes the
#   whole run, a fitting or stub rolls back alone; (Gas Sizer) the One-Line
#   drawn last in its own nested group, so a failed drawing keeps the sizes.
#
# Buttons: run() (Size Gas) and run_sizer() (Gas Sizer); the agent path is
# run_headless() on the headless branch. All go through resolve_start()
# and size_core(), so there is one code path after the pick. Only `output`, the yes/no question and
# the transaction runner are passed in.
#
# The IFGC table has NO default: the delivery pressure, pipe material and
# allowable drop are asked at the start of every gas job (Colin, 2026-10-13).
#
# IronPython 2.7 / pyRevit, CPython 3 for the tests.

import console_report as cr
import gas_console
import shared_params
import revit_helpers
import pipe_graph
import report_generator
import gas_tables
import sizing_engine
import tie_in
import oneline_gate
import oneline_run


TOOL = "size_gas"
START_METER = "meter"
START_PIPE = "pipe"
DETAILS = ("flagged", "all")
QID_WARNINGS = "presizing_warnings"
QIDS = (QID_WARNINGS,)
TITLE = "Size Gas"
SIZER_TITLE = "Gas Sizer"

PIPE_STEP = "pipe sizes"

# The pipe write approach that worked first this run (shown in the Summary).
_confirmed_approach = [None]


class _Console(object):
    """The themed console for the button, plain markdown for a headless
    recorder. themed=True sends each section through output.print_html (the
    markdown twin prints if that fails); themed=False prints the markdown
    twin only, so a headless log stays readable text."""

    def __init__(self, output, themed=False):
        self.output = output
        self.themed = themed
        self.logger = None
        if themed:
            try:
                from pyrevit import script
                self.logger = script.get_logger()
            except Exception:
                self.logger = None

    def emit(self, html, md):
        if self.themed:
            # a failed print_html is logged, as the button always did
            cr.emit(self.output, html, lambda: self.output.print_md(md),
                    self.logger, TITLE)
        else:
            self.output.print_md(md)

    def say(self, text, kind="info"):
        self.emit(gas_console.message(text, kind),
                  gas_console.message_md(text, kind))


class _RjaPrompter(object):
    """Button prompter: the RJA themed popup (ui_helpers.rja_alert) in place
    of forms.alert, titled by the button (Size Gas or Gas Sizer)."""

    def __init__(self, title=TITLE):
        self.title = title

    def confirm(self, qid, text, title="", suggested="continue"):
        import ui_helpers
        return bool(ui_helpers.rja_alert(self.title, text, "warn",
                                         yes_no=True))

    def notify(self, text, title="", **kwargs):
        import ui_helpers
        ui_helpers.rja_alert(self.title, text, "info")


# ---------------------------------------------------------------------------
# Button path
# ---------------------------------------------------------------------------

def run(doc, uidoc, output, forms):
    """Size Gas behind the button: dialog (with its Scope), pick, core.
    Returns True if it finished. forms is kept for the button's signature;
    every popup is the RJA themed ui_helpers.rja_alert."""
    return _run_button(doc, uidoc, output, sizer=False)


def run_sizer(doc, uidoc, output, forms):
    """Gas Sizer behind its button (2026-12-02): the Size Gas run plus the
    One-Line diagram as an output. Open ends, disconnected elements and
    any other incomplete piping stop it before anything is written, the
    diagram is laid out before the writes, and the sizes and the diagram
    are one undo. Returns True if it finished."""
    return _run_button(doc, uidoc, output, sizer=True)


def _run_button(doc, uidoc, output, sizer):
    import ui_helpers

    title = SIZER_TITLE if sizer else TITLE
    con = _Console(output, themed=True)
    revit_helpers.clear_log()

    if sizer:
        choice = ui_helpers.show_gas_sizer_dialog(
            "Gas Sizer - Select IFGC Table")
    else:
        choice = ui_helpers.show_size_gas_dialog(
            "Size Gas - Select IFGC Table")
    if choice is None:
        con.say("Cancelled at table selection. No changes were made to the "
                "model.")
        return False
    settings = settings_from_dialog(choice)

    # Scope, chosen in the dialog before the pick (Colin, 2026-11-20): None
    # is New Construction, else the existing gas piping entered there.
    connect_existing = choice.get("existing")

    # the shared pick step, same words and window as One-Line (2026-11-19);
    # Connect into Existing takes the first new pipe only
    selected_element = ui_helpers.pick_element(
        uidoc, doc, title,
        ui_helpers.PICK_GAS_EXISTING if connect_existing
        else ui_helpers.PICK_GAS)
    if selected_element is None:
        pick_error = ui_helpers.last_pick_error()
        if pick_error:
            con.say("The pick failed: {}. No changes were made to the "
                    "model.".format(pick_error), "error")
        else:
            con.say("Selection cancelled. No changes were made to the "
                    "model.")
        return False

    start = resolve_start(doc, selected_element, settings)
    if start["stop"]:
        ui_helpers.rja_alert(start.get("title") or title, start["stop"],
                             "error")
        return False

    inputs = {"selected": "Element ID {}".format(
        revit_helpers.eid_int(selected_element.Id)),
        "check": start["check"]}
    if start["existing_text"]:
        inputs["existing"] = start["existing_text"]

    oneline = None
    if sizer:
        oneline = {"draw": bool(choice.get("draw_oneline")),
                   "breakdown": bool(choice.get(
                       "developed_length_breakdown")),
                   "is_tie_in": start["upstream"] is not None}
    outcome = size_core(doc, settings, selected_element, start["upstream"],
                        start["existing"], output, _RjaPrompter(title),
                        write=True, themed=True, inputs_extra=inputs,
                        oneline=oneline)
    if outcome["stop"]:
        ui_helpers.rja_alert(outcome.get("stop_title") or title,
                             outcome["stop"],
                             outcome.get("stop_kind") or "error")
    view = outcome.get("view")
    if view is not None:
        # Open the new view only AFTER the command returns (Revit 2024 and
        # 2025 froze when ActiveView was set inside the command, 2026-11-19)
        try:
            uidoc.RequestViewChange(view)
        except Exception as ex:
            con.say("Open {0} from the Project Browser, Drafting Views "
                    "({1}).".format(outcome.get("view_name"), ex), "info")
    return outcome["status"] == "ok"


def _propane_heat_content(choice):
    """The propane heat content from the dialog choice, BTU/CF. The key is
    'propane_heat_content_btu_per_cf'; a dialog without the box gives the
    firm default (Colin, 2026-11-20)."""
    value = choice.get("propane_heat_content_btu_per_cf")
    if value is None:
        return shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF
    return float(value)


def settings_from_dialog(choice):
    """The dialog's answer as headless settings (same keys as
    default_settings). existing is the dialog's Scope value: None for New
    Construction, else {size_nominal, length_ft, load_mbh}."""
    material = choice["pipe_material"]
    opt = gas_tables.get_table_option_by_material_and_short_label(
        material, choice["table_label"])
    down = None
    if choice.get("mid_stream_prv"):
        down = gas_tables.get_table_option_by_material_and_short_label(
            material, choice["downstream_table_label"])["table_id"]
    return {
        "table_id": opt["table_id"],
        "pipe_material": material,
        "heat_content_btu_per_cf": float(choice["heat_content"]),
        "propane_heat_content_btu_per_cf": _propane_heat_content(choice),
        "downstream_table_id": down,
        "existing": choice.get("existing"),
    }


# ---------------------------------------------------------------------------
# Settings (headless)
# ---------------------------------------------------------------------------

def table_options():
    """Every IFGC table the dialog offers, for the agent to ask Colin from."""
    return [{"table_id": o["table_id"], "material": o["material"],
             "gas": o["gas"], "inlet_pressure_psi": o["inlet_pressure_psi"],
             "label": o["label"]} for o in gas_tables.TABLE_OPTIONS]


def default_settings():
    """What the dialog prefills. table_id is None on purpose: the table is
    asked at the start of every gas job, never assumed. The propane heat
    content is used only on the propane CFH Table 402.4(37)."""
    return {
        "table_id": None,
        "pipe_material": None,
        "heat_content_btu_per_cf":
            float(shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF),
        "propane_heat_content_btu_per_cf":
            float(shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF),
        "downstream_table_id": None,
        "existing": None,
    }


def merge_settings(overrides):
    """default_settings with the caller's values on top. An unknown key is an
    error, so a typo never runs silently on the default."""
    settings = default_settings()
    unknown = sorted(set(overrides or {}) - set(settings))
    if unknown:
        raise ValueError("unknown Size Gas setting(s): {}".format(
            ", ".join(unknown)))
    settings.update(overrides or {})
    return settings


def _option(table_id, material=None):
    """The TABLE_OPTIONS entry for a table id (and material when given)."""
    for o in gas_tables.TABLE_OPTIONS:
        if o["table_id"] == table_id and (material is None
                                          or o["material"] == material):
            return o
    return None


def validate_settings(settings):
    """Problems as text, empty when the settings can run. Same rules as the
    dialog: a known table, both heat contents in the plausible range
    (gas_tables.read_heat_content, 500 to 3,000 BTU/CF), a downstream table
    of the same material and gas that is not a higher pressure."""
    problems = []
    up = None
    if not settings.get("table_id"):
        problems.append(
            "table_id is required: ask the delivery pressure, pipe material "
            "and allowable pressure drop (gas_run.table_options())")
    else:
        up = _option(settings["table_id"], settings.get("pipe_material"))
        if up is None:
            problems.append("table_id {} is not an offered IFGC table{}".format(
                settings["table_id"],
                " for {}".format(settings["pipe_material"])
                if settings.get("pipe_material") else ""))
    for key in ("heat_content_btu_per_cf", "propane_heat_content_btu_per_cf"):
        _value, message = gas_tables.read_heat_content(settings.get(key), key)
        if message:
            problems.append(message)

    down_id = settings.get("downstream_table_id")
    if down_id and up is not None:
        down = _option(down_id, up["material"])
        if down is None or down["gas"] != up["gas"]:
            problems.append(
                "downstream_table_id {} shall be a {} {} table".format(
                    down_id, up["material"], up["gas"]))
        elif down["inlet_pressure_psi"] > up["inlet_pressure_psi"]:
            problems.append(
                "downstream_table_id {} is a higher pressure than {}".format(
                    down_id, up["table_id"]))

    existing = settings.get("existing")
    if existing is not None:
        problems.extend(_existing_problems(existing, settings.get("table_id")))
    return problems


def _existing_problems(existing, table_id):
    problems = []
    if not isinstance(existing, dict):
        return ["existing shall be {size_nominal, length_ft, load_mbh}"]
    if tie_in.is_new_construction(existing):
        return problems
    missing = [k for k in ("size_nominal", "length_ft", "load_mbh")
               if k not in existing]
    if missing:
        return ["existing is missing {}".format(", ".join(missing))]
    if table_id and _option(table_id) is not None:
        sizes = gas_tables.list_pipe_sizes(table_id)
        if existing["size_nominal"] not in sizes:
            problems.append(
                "existing size_nominal {} is not in Table {} ({})".format(
                    existing["size_nominal"], table_id, ", ".join(sizes)))
    for k in ("length_ft", "load_mbh"):
        try:
            if float(existing[k]) < 0:
                problems.append("existing {} shall be 0 or more".format(k))
        except (TypeError, ValueError):
            problems.append("existing {} is not a number".format(k))
    return problems


# ---------------------------------------------------------------------------
# Start point (shared by the pick and run_headless)
# ---------------------------------------------------------------------------

def _connect_existing(settings):
    """The entered existing piping when the run connects into existing
    (the dialog's Connect into Existing), else None (New Construction)."""
    existing = settings.get("existing")
    if not existing or tie_in.is_new_construction(existing):
        return None
    return existing


def resolve_start(doc, element, settings):
    """Check the picked meter or first new pipe and find where the walk
    begins, through the one gas start check (tie_in.check_gas_start).

    settings["existing"] is the Scope: None or {"new_construction": True}
    is New Construction (a pipe pick starts the system with no existing
    piping, Colin 2026-11-20); {size_nominal, length_ft, load_mbh} is
    Connect into Existing, which takes the first new pipe only.
    Returns dict: kind ("meter" | "pipe"), upstream, existing, check (one line
    for the inputs table), existing_text (inputs line, or None), stop (None
    to go on, or the message that stopped the run), title.
    """
    out = {"kind": START_METER, "upstream": None, "existing": None,
           "check": None, "existing_text": None,
           "stop": None, "title": "Gas Sizer - Invalid Selection"}
    if element is None:
        out["stop"] = "Could not retrieve selected element."
        out["title"] = "Gas Sizer - Selection Error"
        return out

    connect_existing = _connect_existing(settings)
    start = tie_in.check_gas_start(element, doc,
                                   pipe_only=bool(connect_existing))
    if start["kind"] == "tie_in" or revit_helpers.is_pipe(element):
        out["kind"] = START_PIPE
    if not start["ok"]:
        out["stop"] = start["message"] + "\n\nNothing was changed."
        return out
    out["upstream"] = start["upstream"]
    out["check"] = start["message"]
    if start["kind"] == "tie_in":
        # New Construction from a pipe: full new construction, new meter.
        existing = tie_in.existing_from_scope(connect_existing)
        out["existing"] = existing
        out["existing_text"] = tie_in.existing_inputs_text(existing)
    return out


# ---------------------------------------------------------------------------
# Run checks
# ---------------------------------------------------------------------------

def _table_limit_check(table_id, graph, heat_content, propane_heat_content):
    """Table Intended Use load limit warnings (2024 IFGC Table 402.4(13):
    150 CFH through the house line regulator). The meter carries the whole
    system, so the total is the new fixtures plus the existing load entered
    for Connect into Existing (n=35/52, Colin 2026-11-20)."""
    total_mbh = pipe_graph.total_connected_mbh(graph)
    existing = getattr(graph, "existing", None) or {}
    total_mbh += float(existing.get("load_mbh") or 0.0)
    demand, _units = sizing_engine.demand_in_table_units(
        total_mbh, table_id, heat_content, propane_heat_content)
    return sizing_engine.table_limit_warnings(table_id, demand, total_mbh)


def _graph_notices(graph, result):
    """(text, kind) lines for the pipes left unsized because they lead only
    to 0 MBH (data error) fixtures. The data errors and tapped pipes
    themselves print in the pre-sizing warnings (gas_console)."""
    lines = []
    for z in result.get("unsized_zero_load") or []:
        lines.append((
            "Pipe {} leads only to 0 MBH fixture(s) {} and was NOT sized or "
            "written. Fix the fixture load and run Gas Sizer again.".format(
                z["pipe_id"], ", ".join(str(i) for i in z["fixture_ids"])),
            "error"))
    return lines


# ---------------------------------------------------------------------------
# Core (one code path after the pick)
# ---------------------------------------------------------------------------

def size_core(doc, settings, element, upstream, existing, output, prompter,
              write=True, run_step=None, themed=False, inputs_extra=None,
              oneline=None):
    """Traverse, zone, size, report and (write=True) write the sizes.

    The yes/no pre sizing warnings question goes through prompter.confirm
    (qid "presizing_warnings") and is asked only when writing; with
    HeadlessPrompter it raises NeedsDecision before anything is written.
    run_step(doc, name, action) runs one element's write and returns None
    when it committed, else the error text (default
    revit_helpers.run_in_transaction, warnings deleted, no Revit dialog). themed=True (the button) prints the
    RJA themed console sections through gas_console; themed=False prints
    their markdown twins. inputs_extra adds the pick lines (selected, check,
    existing) to the inputs section.

    oneline (Gas Sizer, 2026-12-02): {"draw", "breakdown", "is_tie_in"}.
    The One-Line gate runs before any write, so incomplete piping (open
    ends, disconnected elements, an end that is not a gas fixture) stops
    the run with nothing changed, ticked or not; with "draw" the diagram is
    laid out before the writes and drawn after them inside the same undo.

    Returns dict: status ("ok" | "cancelled" | "refused"), stop (message
    that stopped the run, or None), stop_title, stop_kind (the popup kind),
    graph, result, existing_check, warnings (dict of lists), writes (None
    when nothing was written).
    """
    # popup titles name the button that ran (Gas Sizer or Size Gas)
    tool_title = SIZER_TITLE if oneline is not None else TITLE
    outcome = {"status": "ok", "stop": None, "stop_title": tool_title,
               "stop_kind": "error", "graph": None, "result": None,
               "existing_check": None, "warnings": {}, "writes": None,
               "view": None, "view_name": None, "oneline": None}
    con = _Console(output, themed)

    def _alert(text, title, kind="error"):
        """The stop the caller shows: the button's popup, the headless
        envelope's first error."""
        outcome["status"] = "refused"
        outcome["stop"] = text
        outcome["stop_title"] = title
        outcome["stop_kind"] = kind
        return outcome

    _confirmed_approach[0] = None
    # revit_helpers keeps its own cache and stays loaded between runs
    revit_helpers.reset_pipe_diameter_approach()

    table_id = settings["table_id"]
    selected_opt = _option(table_id, settings.get("pipe_material"))
    pipe_material = selected_opt["material"]
    inlet_pressure_psi = selected_opt["inlet_pressure_psi"]
    heat_content_btu_per_cf = float(settings["heat_content_btu_per_cf"])
    propane_heat_content = settings.get("propane_heat_content_btu_per_cf")
    if propane_heat_content is None:
        propane_heat_content = (
            shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF)
    propane_heat_content = float(propane_heat_content)
    downstream_table_id = settings.get("downstream_table_id") or None
    mid_stream_prv = downstream_table_id is not None
    downstream_opt = (_option(downstream_table_id, pipe_material)
                      if mid_stream_prv else None)

    # The inputs section prints once the pick is known, so the table,
    # material, gas, heat content and start show together.
    inputs = {
        "lib": revit_helpers.lib_folder(),
        "material": pipe_material,
        "table": selected_opt["label"].split("  [")[0],
        "table_id": table_id,
        "gas": selected_opt["gas"],
        # gas_console.heat_content_text prints what the table used: the
        # propane value on 402.4(37), none on an MBH table (n=24)
        "heat_content": heat_content_btu_per_cf,
        "propane_heat_content": propane_heat_content,
        "downstream_table": (downstream_opt["label"].split("  [")[0]
                             if downstream_opt is not None else None),
        "downstream_table_id": downstream_table_id,
    }
    inputs.update(inputs_extra or {})
    con.emit(gas_console.sizegas_inputs(inputs),
             gas_console.sizegas_inputs_md(inputs))

    # STEP 4 - Traverse piping network
    try:
        graph = pipe_graph.build_network(element, doc, upstream)
    except Exception as e:
        con.say("Traversal ERROR: {}".format(str(e)), "error")
        return _alert("Traversal failed:\n\n{}".format(str(e)),
                      tool_title + " - Traversal Error")
    outcome["graph"] = graph

    trav = {"nodes": len(graph.nodes), "segments": len(graph.edges),
            "existing_connections": list(graph.existing_connections or [])}
    con.emit(gas_console.traversal(trav), gas_console.traversal_md(trav))
    if getattr(graph, "existing_appliances", None):
        appliance_rows = report_generator.existing_appliance_rows(graph)
        con.emit(gas_console.existing_appliances(appliance_rows),
                 gas_console.existing_appliances_md(appliance_rows))

    fixture_nodes = pipe_graph.gas_fixtures(graph)
    if len(fixture_nodes) == 0:
        return _alert(
            "No gas fixtures found (no element carrying GAS_LOAD_MBH).\n\n"
            "Common causes:\n"
            "  1. Pipe caps were inadvertently changed when resizing all "
            "piping in Revit -- verify cap families have not replaced fixture "
            "families at pipe terminations.\n"
            "  2. Fixture families are not physically connected to the piping.\n"
            "  3. The appliances or gas caps do not carry GAS_LOAD_MBH.\n\n"
            "Run Diagnose to see which terminal elements were found.",
            tool_title + " - No Fixtures")

    # Any gas fixture or cap at 0 MBH, with an unreadable load or with no
    # name stops the run before sizing, every one listed by id (Colin,
    # 2026-12-02): the engineer completes the system first. The popup is
    # capped, the console carries every id.
    fixture_stop = pipe_graph.fixture_stop_message(graph)
    if fixture_stop is not None:
        con.say(fixture_stop, "error")
        outcome["warnings"] = {
            "data_errors": [dict(d) for d in graph.data_errors]}
        return _alert(pipe_graph.fixture_stop_message(
            graph, limit=pipe_graph.STOP_ALERT_LINES),
            tool_title + " - Fixture Data")

    # Safety net: a 0 MBH total means every fixture is a data error, which
    # the fixture stop above already catches.
    zero_load = pipe_graph.zero_load_stop_message(graph)
    if zero_load is not None:
        con.say("Stopped: total connected load is 0 MBH. No changes were "
                "made to the model.", "error")
        return _alert(zero_load, tool_title + " - Zero Load")

    if graph.longest_run is None:
        return _alert("Could not determine longest run. "
                      "Run Diagnose first and resolve all errors.",
                      tool_title + " - Sizing Error")

    # Existing building: the existing length joins the developed length that
    # picks the table row, before anything is sized or zoned. New construction
    # has nothing to apply and nothing to check.
    new_construction = tie_in.is_new_construction(existing)
    if tie_in.existing_for_sizing(existing) is not None:
        pipe_graph.apply_existing_conditions(
            graph, existing["size_nominal"], existing["length_ft"],
            existing["load_mbh"])

    # STEP 4b - Pressure regulating valves (only a mid-stream one is a step
    # down; nothing changes unless a downstream table is given).
    min_ft = shared_params.PRV_MIDSTREAM_MIN_DOWNSTREAM_FT
    prv_nodes = [graph.nodes[i] for i in graph.prv_ids]
    midstream_prvs = [graph.nodes[i] for i in graph.midstream_prv_ids]
    prv_warnings = []

    # the same stop and words as One-Line (pipe_graph; the PRV keywords come
    # from shared_params.PRV_FAMILY_KEYWORDS)
    prv_stop = pipe_graph.midstream_prv_stop_message(graph, mid_stream_prv)
    if prv_stop is not None:
        return _alert(prv_stop, tool_title + " - No Mid-Stream PRV", "warn")

    if mid_stream_prv and graph.nested_prv_ids:
        return _alert(
            "Mid-stream PRV(s) {} sit downstream of another mid-stream "
            "PRV.\n\nOnly a single step down is supported. Nothing was "
            "sized or drawn.".format(
                ", ".join(str(i) for i in graph.nested_prv_ids)),
            tool_title + " - Nested PRVs")

    if prv_nodes:
        prv_rows = [{
            "id": n.element_id, "family": n.family_name,
            "downstream_ft": n.downstream_pipe_ft or 0.0,
            "treated": ("mid-stream step down" if n.is_midstream_prv else
                        "equipment PRV, ignored (within {:g} ft)".format(
                            min_ft))} for n in prv_nodes]
        con.emit(gas_console.prv_table(prv_rows),
                 gas_console.prv_table_md(prv_rows))
        if midstream_prvs and not mid_stream_prv:
            prv_warnings.append(
                "{} mid-stream PRV(s) found but Mid Stream PRV is unchecked - "
                "the whole system is sized as one system on the meter's "
                "table, including the piping after the regulator(s).".format(
                    len(midstream_prvs)))

    # STEP 5 - IFGC sizing calculation
    try:
        result = sizing_engine.size_system(
            graph, pipe_material, inlet_pressure_psi, table_id,
            heat_content_btu_per_cf=heat_content_btu_per_cf,
            downstream_table_id=downstream_table_id,
            propane_heat_content_btu_per_cf=propane_heat_content)
    except ValueError as e:
        con.say("Sizing ERROR: {}".format(str(e)), "error")
        return _alert("Sizing failed. Nothing was sized or drawn.\n\n"
                      "{}".format(str(e)),
                      tool_title + " - Sizing Error")
    outcome["result"] = result

    # Sizing results: the basis, then one table per system.
    total_load = pipe_graph.total_connected_mbh(graph)
    units = gas_tables.table_units(result["table_id"])
    con.emit(gas_console.sizing_basis(result, total_load, len(fixture_nodes),
                                      units),
             gas_console.sizing_basis_md(result, total_load,
                                         len(fixture_nodes), units))
    rows = sizing_engine.sizing_rows(result, graph)
    con.emit(gas_console.sizing_tables(rows, result),
             gas_console.sizing_tables_md(rows, result))
    for text, kind in _graph_notices(graph, result):
        con.say(text, kind)

    existing_check = sizing_engine.check_existing_pipe(result, graph)
    outcome["existing_check"] = existing_check
    existing_warnings = []
    if existing_check is not None:
        con.emit(gas_console.existing_check(existing_check),
                 gas_console.existing_check_md(existing_check))
        if not existing_check["adequate"]:
            existing_warnings.append(_existing_warning(existing_check))

    # Gas Sizer: the One-Line gate (and the layout, when the diagram is
    # ticked) before any write. New pipe is taken at the size about to be
    # written (assume_written).
    prepared = None
    if oneline is not None:
        # only the pipes Gas Sizer will write are taken at their new size;
        # an audited existing appliance stub keeps its drawn size
        prepared = oneline_run.prepare(
            graph, doc, table_id, result,
            downstream_table_id=downstream_table_id,
            heat_content_btu_per_cf=heat_content_btu_per_cf,
            propane_heat_content_btu_per_cf=propane_heat_content,
            existing=existing, is_tie_in=bool(oneline.get("is_tie_in")),
            breakdown=bool(oneline.get("breakdown")),
            assume_written=written_pipe_ids(graph, result, doc),
            layout=bool(oneline.get("draw")),
            tool=oneline_gate.TOOL_GAS_SIZER)
        # read by the headless envelope (oneline_envelope); the button
        # ignores it
        outcome["oneline"] = {
            # the gate alone: a layout failure leaves prepared["ok"] False
            # with the gate passed
            "gate_ok": bool((prepared.get("gate") or {}).get("ok")),
            "layout_failed": bool(prepared["layout_failed"]),
            "laid_out": bool(oneline.get("draw")) and bool(prepared["ok"])
            and not prepared["layout_failed"]}
        con.emit(gas_console.gate(prepared["gate"]),
                 gas_console.gate_md(prepared["gate"]))
        if prepared["layout_failed"]:
            con.emit(gas_console.layout_diagnostic(prepared["sch"],
                                                   prepared["lay"]),
                     gas_console.layout_diagnostic_text(prepared["sch"],
                                                        prepared["lay"]))
        if not prepared["ok"]:
            stop = prepared["stop"]
            con.say("Stopped before any change: the piping is not "
                    "complete. See the One-Line check above.", "error")
            return _alert(stop, "Gas Sizer - Piping Not Complete")

    # STEP 6 - Pre-sizing validation warning. 0 MBH and unnamed fixtures
    # stopped the run above (fixture_stop); nothing here tests them again.
    fixture_nodes = pipe_graph.gas_fixtures(graph)
    # Table Intended Use load limits (2024 IFGC Table 402.4(13): 150 CFH),
    # on the new load plus any existing load entered (n=35/52).
    table_warnings = _table_limit_check(
        table_id, graph, heat_content_btu_per_cf, propane_heat_content)
    non_gas = list(graph.non_gas_skipped)
    bare_end = pipe_graph.non_fixture_ends(graph)
    data_errors = list(getattr(graph, "data_errors", None) or [])
    tapped = list(getattr(graph, "tapped_pipes", None) or [])

    outcome["warnings"] = {
        "existing_pipe": existing_warnings,
        "prv": prv_warnings,
        "table_limit": table_warnings,
        "data_errors": [dict(d) for d in data_errors],
        "unsized_zero_load": list(result.get("unsized_zero_load") or []),
        "non_gas": [{"id": i, "classification": c} for i, c in non_gas],
        "bare_end": [{"id": n.element_id, "family": n.family_name}
                     for n in bare_end],
        "disconnected": list(graph.disconnected),
        "tapped": tapped,
    }

    groups = gas_console.build_warning_groups(
        existing=existing_warnings, prv=prv_warnings,
        table_limit=table_warnings,
        non_gas=list(non_gas),
        bare_end=[(n.element_id, n.family_name) for n in bare_end],
        disconnected=list(graph.disconnected),
        n_fixtures=len(fixture_nodes),
        data_errors=data_errors,
        tapped=tapped)
    if groups:
        con.emit(gas_console.presize_warnings(groups),
                 gas_console.presize_warnings_md(groups))
        if write:
            proceed = prompter.confirm(
                QID_WARNINGS,
                "{} pre-sizing warning(s) found (see the output window). "
                "Proceed with sizing anyway?".format(len(groups)),
                title=tool_title + " - Warnings", suggested="stop")
            if not proceed:
                con.say("Sizing cancelled at the pre-sizing warnings. No "
                        "changes were made to the model.")
                outcome["status"] = "cancelled"
                return outcome

    if not write:
        con.say("Plan only (write=False): nothing was written.")
        return outcome

    after_writes = None
    if prepared is not None and oneline.get("draw"):
        name = oneline_run.view_name()

        def after_writes():
            # inside the sizes' group: one undo. A drawing that fails rolls
            # back its own transactions and the sizes stay.
            kept, drawn, err = revit_helpers.run_group(
                doc, "RJA Tools - Gas One-Line Diagram",
                lambda: oneline_run.draw(doc, prepared, name, con.logger))
            if kept:
                return {"name": name, "drawn": drawn}
            revit_helpers._log_entry("ERROR", "gas_sizer_draw", None,
                                     "Drawing failed: {}".format(err))
            return {"name": name, "error": err}

    outcome["writes"] = _write_sizes(doc, con, graph, result, existing_check,
                                     new_construction, run_step,
                                     after_writes=after_writes)
    if prepared is not None:
        _report_drawing(con, outcome, prepared, prv_warnings)
    if outcome["writes"].get("pipe_transaction_error"):
        return _alert(
            "The pipe sizes could not be committed and Revit rolled them "
            "back. No size was written to the model.\n\n{}".format(
                outcome["writes"]["pipe_transaction_error"]),
            tool_title + " - Transaction Error")
    return outcome


def written_pipe_ids(graph, result, doc):
    """Ids of the pipes the write step will size (new distribution pipe and
    new fixture stubs), from the same sorting the writes use. Reads only."""
    w = _classify_pipes(graph, result, doc)
    return set([i["id"] for i in w["to_write"]] +
               [s["pipe_id"] for s in w["skipped_stubs"]])


def not_resized_count(writes):
    """Pipes, fittings and stubs Gas Sizer could not resize, from the
    write counts. Pure."""
    if not writes:
        return 0
    fit = writes.get("fittings") or {}
    pipes = [r for r in (writes.get("pipe_failures") or [])]
    return (len(pipes) + len(fit.get("failure_rows") or [])
            + int(writes.get("stub_failures") or 0))


def _report_drawing(con, outcome, prepared, prv_warnings):
    """Gas Sizer: the One-Line console sections after the writes, or why
    there is no diagram."""
    writes = outcome.get("writes") or {}
    after = writes.get("after")
    if after is None:
        if writes.get("rolled_back"):
            con.say("The One-Line was not drawn: the pipe sizes were rolled "
                    "back.", "warn")
        return
    if after.get("error"):
        con.say("The One-Line could not be drawn ({0}). The sizes were "
                "kept; run Gas Sizer again for the diagram.".format(
                    after["error"]), "warn")
        return
    extra = list(prv_warnings)
    missed = not_resized_count(writes)
    if missed:
        extra.append("{0} element(s) were not resized. The diagram shows the "
                     "sizes Gas Sizer requires.".format(missed))
    oneline_run.report(con.emit, prepared, after["drawn"], after["name"],
                       extra)
    outcome["view"] = after["drawn"]["view"]
    outcome["view_name"] = after["name"]


def _existing_warning(existing_check):
    """The existing pipe shortfall text (capacity and demand in the table's
    units: CFH, or MBH on a propane table 402.4(25) to (36))."""
    if existing_check["capacity_cfh"] is None:
        return ("The entered existing pipe size {}\" is not in Table {} at "
                "{:.0f} ft, so it could not be checked.".format(
                    existing_check["size_nominal"], existing_check["table_id"],
                    float(existing_check["run_ft"])))
    units = existing_check.get("units", "CFH")
    if units == "MBH":
        load_text = "{:.0f} MBH".format(float(existing_check["total_load_mbh"]))
    else:
        load_text = "{:.0f} {} ({:.0f} MBH)".format(
            float(existing_check["demand_cfh"]), units,
            float(existing_check["total_load_mbh"]))
    return ("The existing {}\" pipe carries {:.0f} {} at {:.0f} ft "
            "developed length, but existing plus new load is {}. "
            "The existing pipe is NOT adequate and was not "
            "resized.".format(
                existing_check["size_nominal"],
                float(existing_check["capacity_cfh"]), units,
                float(existing_check["run_ft"]), load_text))


# ---------------------------------------------------------------------------
# Write steps. One TransactionGroup (GROUP_NAME, one undo); each pipe,
# fitting and stub in its own transaction through revit_helpers.run_each
# (warnings deleted, an error rolls that element back with no Revit
# dialog, the Commit status is checked, n=4).
# ---------------------------------------------------------------------------

GROUP_NAME = "RJA Tools - Gas Sizer"


def _run_group(run_step, doc, fn):
    """fn() inside one TransactionGroup (one undo, Gas Sizer plan 2.2).
    Returns (kept, error). A test that injects run_step runs fn() bare."""
    if run_step is not None:
        result = fn()
        if isinstance(result, dict) and result.get("rollback"):
            return False, result.get("reason")
        return True, None
    kept, _result, err = revit_helpers.run_group(doc, GROUP_NAME, fn)
    return kept, err


def _write_sizes(doc, con, graph, result, existing_check, new_construction,
                 run_step=None, after_writes=None):
    """STEPS 7 to 9: pipes, fittings, fixture stubs, every element in its
    own transaction inside one group (one undo; Colin, 2026-12-02). A pipe
    whose size Revit rolls back undoes the whole group and the run ends:
    nothing is kept. A fitting or stub that fails is one row; the rest
    stay. after_writes() (Gas Sizer's drawing) runs inside the same group
    once the pipes are kept; its return value is "after" in the result.
    Returns the counts for the envelope; rolled_back names the steps Revit
    rolled back and transaction_errors gives their text."""
    approaches = ("RBS_PIPE_NOMINAL_DIAMETER, RBS_PIPE_DIAMETER_PARAM, "
                  "LookupParameter(Diameter)")
    con.emit(gas_console.write_start(approaches),
             gas_console.write_start_md(approaches))
    # Transitions are identified now, before the resize: Revit may delete one
    # while the pipes change size (Colin, 2026-11-19).
    transition_ids = _transition_ids(graph)

    # Pipes are sorted (new, existing audit, fixture stubs) before anything
    # is written; the existing pipe audit is reads only.
    w = _classify_pipes(graph, result, doc)
    state = {"fit": None, "st": None, "after": None, "caps": None}
    # Every gas cap as drawn, read before any write: Revit can swap a cap
    # to the routing preference cap when its pipe changes size, and the
    # swapped family has no name or load (Colin, 2026-12-07, G17 WH-E1).
    cap_snaps = _snapshot_caps(graph, doc)

    def writes():
        _write_pipe_sizes(doc, w, run_step)
        if not w["committed"]:
            return {"rollback": True, "reason": w["error"]}
        # STEP 8 - fittings. A new fitting that joins an existing pipe is
        # never sized below it; transitions are left to Revit; the meter
        # and PRVs are never resized.
        existing_sizes = _existing_pipe_sizes(graph, w["new_sizes"], result,
                                              doc)
        state["fit"] = _resize_fittings(graph, w["new_sizes"], doc,
                                        transition_ids, existing_sizes,
                                        run_step)
        # STEP 9 - fixture stub pipes, after their caps were sized
        state["st"] = _write_stub_sizes(doc, graph, w["skipped_stubs"],
                                        run_step)
        # STEP 10 - a cap Revit swapped at commit gets its RJA Type, name
        # and load back (after the stubs: Revit swaps when they commit)
        state["caps"] = _restore_swapped_caps(doc, cap_snaps, run_step)
        if after_writes is not None:
            state["after"] = after_writes()
        return None

    kept, group_error = _run_group(run_step, doc, writes)
    rolled_back = []
    tx_errors = []
    if not kept:
        # nothing was kept: the pipe step stopped the group, or the group
        # itself raised
        error = w["error"] or group_error or "rolled back by Revit"
        _pipes_rolled_back(w, error)
        rolled_back.append(PIPE_STEP)
        tx_errors.append("{}: {}".format(PIPE_STEP, error))
        con.say("The size write was rolled back, nothing was written: "
                "{}".format(error), "error")
        state["fit"] = _not_run_fittings()
        state["st"] = _not_run_stubs(w["skipped_stubs"])
    fit, st = state["fit"], state["st"]

    # The existing pipe audit can never stop the fitting and stub steps
    # (Colin, 2026-11-02).
    try:
        # new construction: print only if the walk still met existing phase
        # pipes, so a skip is never silent
        if not new_construction or w["existing_skip_count"]:
            con.emit(gas_console.existing_audit(w["existing_skip_count"],
                                                w["existing_overloaded"],
                                                w["existing_unchecked"]),
                     gas_console.existing_audit_md(w["existing_skip_count"],
                                                   w["existing_overloaded"],
                                                   w["existing_unchecked"]))
    except Exception as e:
        con.say("Existing pipe audit could not be printed: {}".format(str(e)),
                "warn")

    try:
        failures = gas_console.failure_rows(
            w["fail_rows"], fit.get("failure_rows") or [], st["rows"])
        wr = {"pipes_sized": w["success_count"], "stubs_sized": st["success"],
              "fit": fit, "failures": failures}
        con.emit(gas_console.write_results(wr),
                 gas_console.write_results_md(wr))
    except Exception as e:
        con.say("Write results could not be printed: {}. See the summary "
                "below.".format(str(e)), "warn")
    for held in fit.get("joints_held") or []:
        con.say("Fitting {0}: {1}.".format(held["id"], held["note"]), "info")

    caps = state["caps"] if kept else None
    cap_warnings = []
    if kept:
        try:
            for row in (caps or {}).get("rows") or []:
                con.say(row["text"], row["kind"])
            cap_warnings = _cap_size_warnings(graph, cap_snaps, doc)
            for text in cap_warnings:
                con.say(text, "warn")
        except Exception as e:
            con.say("Gas cap check could not be printed: {}".format(str(e)),
                    "warn")

    try:
        _print_summary(con, result, existing_check, w, st, fit, rolled_back)
    except Exception as e:
        con.say("Summary could not be printed: {}. Check the write results "
                "above.".format(str(e)), "warn")

    return {
        "pipes_sized": w["success_count"],
        "pipe_failures": ["Pipe {}: {}".format(r["id"], r["reason"])
                          for r in w["fail_rows"]],
        "stubs_sized": st["success"], "stub_failures": st["fail"],
        "existing_skipped": w["existing_skip_count"],
        "existing_overloaded": w["existing_overloaded"],
        "existing_unchecked": w["existing_unchecked"],
        "fittings": fit,
        "approach": _confirmed_approach[0] if w["committed"] else None,
        "written_ids": (list(w["written"]) + list(st["written"])
                        if kept else []),
        "pipe_transaction_error": w["error"],
        "rolled_back": rolled_back,
        "transaction_errors": tx_errors,
        "after": state["after"] if kept else None,
        "caps_restored": (caps or {}).get("restored") or [],
        "caps_failed": (caps or {}).get("failed") or [],
        "cap_size_warnings": cap_warnings,
    }


def _new_pipe_writes():
    return {"success_count": 0, "fail_count": 0, "fail_rows": [],
            "skipped_stubs": [], "existing_skip_count": 0,
            "existing_overloaded": [], "existing_unchecked": [],
            "new_sizes": {}, "written": [], "committed": False,
            "error": None, "to_write": []}


def _classify_one_pipe(w, pipe_id, nominal_size, graph, result, doc):
    """Sort one pipe of result["sizes"] (STEP 7, reads only): queue it for
    writing, queue it as a fixture stub, or audit it as existing."""
    edge = graph.edges.get(pipe_id)
    if edge is None or edge.pipe is None:
        w["fail_rows"].append({
            "id": pipe_id, "family": "Pipe",
            "reason": "edge or pipe element not found in graph."})
        w["fail_count"] += 1
        return

    # One test for new construction, failing closed: an unreadable phase is
    # existing and is never resized (Colin, 2026-11-02).
    is_new = revit_helpers.is_new_construction(edge.pipe, doc)

    to_node = graph.nodes.get(edge.to_node_id)
    if to_node is not None and to_node.is_gas_fixture:
        # An existing phase appliance fed by new piping keeps its stub pipe
        # as drawn: it is audited, never resized (review n=26), so it is
        # not in new_sizes either (no fitting is sized from it).
        existing_appliance = to_node.element_id in (
            getattr(graph, "existing_appliances", None) or [])
        if is_new and not existing_appliance:
            w["new_sizes"][pipe_id] = nominal_size
            # New construction stub: queued for STEP 9 (cap first resize)
            w["skipped_stubs"].append({
                "pipe_id": pipe_id,
                "fixture_name": to_node.fixture_name or "UNNAMED",
                "demand_mbh": edge.cumulative_load_mbh,
                "recommended_size": nominal_size,
            })
        else:
            w["existing_skip_count"] += 1
            _audit_existing_pipe(pipe_id, edge, nominal_size, result,
                                 w["existing_overloaded"],
                                 w["existing_unchecked"])
        return

    if not is_new:
        w["existing_skip_count"] += 1
        _audit_existing_pipe(pipe_id, edge, nominal_size, result,
                             w["existing_overloaded"], w["existing_unchecked"])
        return
    w["new_sizes"][pipe_id] = nominal_size

    nominal_inches = sizing_engine.NOMINAL_TO_INCHES.get(nominal_size)
    if nominal_inches is None:
        w["fail_rows"].append({
            "id": pipe_id, "family": "Pipe",
            "reason": "unrecognised nominal size '{}'.".format(nominal_size)})
        w["fail_count"] += 1
        return
    w["to_write"].append({"id": pipe_id, "pipe": edge.pipe,
                          "inches": nominal_inches, "size": nominal_size})


def _classify_pipes(graph, result, doc):
    """The _new_pipe_writes() dict with every pipe sorted, nothing
    written."""
    w = _new_pipe_writes()
    for pipe_id, nominal_size in result["sizes"].items():
        _classify_one_pipe(w, pipe_id, nominal_size, graph, result, doc)
    return w


def _write_pipe_sizes(doc, w, run_step=None):
    """STEP 7: write the queued new construction pipe sizes, one transaction
    each. A size Revit refuses (every API approach fails) is a failure row
    and the run goes on, as before. A pipe transaction Revit rolls back
    stops the loop with w["committed"] False: the caller rolls back the
    whole group (Colin, 2026-12-02)."""

    def one(item):
        ok, _approach = _set_pipe_diameter(item["pipe"], item["inches"])
        if ok:
            w["success_count"] += 1
            w["written"].append(item["id"])
        else:
            w["fail_count"] += 1
            w["fail_rows"].append({
                "id": item["id"], "family": "Pipe",
                "reason": "all API approaches failed ({}\").".format(
                    item["size"])})

    r = revit_helpers.run_each(doc, "RJA Tools - Gas pipe", w["to_write"],
                               one, item_id=lambda i: i["id"],
                               stop_on_failure=True, runner=run_step)
    if r["stopped"]:
        failed = r["failed"][0]
        w["error"] = "pipe {}: {}".format(failed["id"], failed["reason"])
        revit_helpers._log_entry("ERROR", "_write_pipe_sizes", failed["id"],
                                 "Pipe transaction rolled back: {}".format(
                                     failed["reason"]))
        return w
    w["committed"] = True
    return w


def _pipes_rolled_back(w, error):
    """Every pipe count after the group was rolled back: nothing kept."""
    attempted = len(w["to_write"])
    w["committed"] = False
    w["error"] = error
    w["success_count"] = 0
    w["fail_count"] = attempted
    w["written"] = []
    w["fail_rows"] = [r for r in w["fail_rows"]
                      if r.get("family") != "Pipe"
                      or r.get("reason", "").startswith("edge or pipe")
                      or r.get("reason", "").startswith("unrecognised")]
    w["fail_rows"].append({
        "id": "-", "family": "All pipes",
        "reason": "rolled back, no pipe size was written: {}".format(error)})


def _not_run_fittings():
    fit = _new_fit_counts()
    fit["failures"].append(
        "Fittings not resized: the pipe sizes were rolled back.")
    fit["failure_rows"].append({
        "id": "-", "family": "All fittings",
        "reason": "not run, the pipe sizes were rolled back."})
    return fit


def _not_run_stubs(skipped_stubs):
    st = {"success": 0, "fail": 0, "rows": [], "rolled_back": False,
          "written": []}
    if skipped_stubs:
        st["fail"] = len(skipped_stubs)
        st["rows"].append({
            "id": "-", "family": "Fixture stub pipes",
            "reason": "not run, the pipe sizes were rolled back."})
    return st


def _write_stub_sizes(doc, graph, skipped_stubs, run_step=None):
    """STEP 9: size the fixture stub pipes, one transaction each, after
    their caps were sized in STEP 8. One bad stub is one row.

    Returns {"success", "fail", "rows", "rolled_back", "written"}."""
    st = {"success": 0, "fail": 0, "rows": [], "rolled_back": False,
          "written": []}
    if not skipped_stubs:
        return st

    def one(s):
        if not _size_one_stub(s, graph):
            raise revit_helpers.Rollback(
                "size {}\" not written (see log)".format(
                    s["recommended_size"]))

    r = revit_helpers.run_each(doc, "RJA Tools - Gas stub pipe",
                               skipped_stubs, one,
                               item_id=lambda s: s["pipe_id"],
                               runner=run_step)
    st["success"] = r["done"]
    st["fail"] = len(r["failed"])
    ok_ids = set(s["pipe_id"] for s in skipped_stubs) - set(
        f["id"] for f in r["failed"])
    st["written"] = [s["pipe_id"] for s in skipped_stubs
                     if s["pipe_id"] in ok_ids]
    for f in r["failed"]:
        revit_helpers._log_entry("ERROR", "size_gas_stubs", f["id"],
                                 "Stub not sized: {}".format(f["reason"]))
        st["rows"].append({"id": f["id"], "family": "Fixture stub pipe",
                           "reason": f["reason"]})
    return st


# ---------------------------------------------------------------------------
# Gas caps: swap guard and existing unit size check (Colin, 2026-12-07, G17)
# ---------------------------------------------------------------------------

CAP_PARAMS = (shared_params.PARAM_FIXTURE_NAME,
              shared_params.PARAM_GAS_LOAD_MBH)
CAP_SIZE_TOL_IN = 0.01


def _cap_connectors(element):
    """The element's piping connectors (Revit objects, logical ones
    dropped), or [] when it has none or they cannot be read."""
    cm = revit_helpers._get_connector_manager(element)
    if cm is None:
        return []
    out = []
    try:
        for c in cm.Connectors:
            if str(c.ConnectorType) == "Logical":
                continue
            try:
                if str(c.Domain) not in ("DomainPiping", "DomainUndefined"):
                    continue
            except Exception:
                pass
            out.append(c)
    except Exception as e:
        revit_helpers._log_entry(
            "WARNING", "_cap_connectors", revit_helpers.eid_int(element.Id),
            "Connectors not readable: {}".format(str(e)))
    return out


def _connector_inches(element):
    """Nominal size, inches, of the element's first piping connector, or
    None."""
    if element is None:
        return None
    conns = _cap_connectors(element)
    if not conns:
        return None
    try:
        return round(conns[0].Radius * 24.0, 4)
    except Exception:
        return None


def size_text(inches):
    """1.25 -> '1-1/4"'; a size with no plain nominal name -> '1.100 in.'.
    Pure."""
    if inches is None:
        return "unknown size"
    names = [k for k, v in sizing_engine.NOMINAL_TO_INCHES.items()
             if abs(v - inches) < CAP_SIZE_TOL_IN and " " not in k
             and not k.upper().startswith("EHD")]
    if not names:
        # copper only sizes (1/4, 3/8, 5/8 K&L): the nominal without the
        # material
        names = [k.split(" ")[0] for k, v in
                 sizing_engine.NOMINAL_TO_INCHES.items()
                 if abs(v - inches) < CAP_SIZE_TOL_IN and " " in k
                 and not k.upper().startswith("EHD")]
    if names:
        return '{0}"'.format(sorted(names, key=len)[0])
    return "{0:.3f} in.".format(float(inches))


def _param_raw(param):
    """(storage, value) of a parameter, read in Revit's own units so it can
    be written back unchanged; None when it cannot be read."""
    try:
        storage = str(param.StorageType)
        if storage == "String":
            return (storage, param.AsString())
        if storage == "Double":
            return (storage, param.AsDouble())
        if storage == "Integer":
            return (storage, param.AsInteger())
    except Exception:
        pass
    return None


def _snapshot_caps(graph, doc):
    """Every gas fixture cap as drawn, read before any write: family, Type
    id, its instance FIXTURE_NAME and GAS_LOAD_MBH (raw), connection size
    and phase. A fixture that is not a family instance is left out."""
    snaps = []
    for n in graph.nodes.values():
        if not getattr(n, "is_gas_fixture", False):
            continue
        el = getattr(n, "element", None)
        if el is None or not revit_helpers.is_valid_element(el):
            continue
        try:
            family = el.Symbol.FamilyName
            type_id = el.GetTypeId()
        except Exception:
            continue
        params = {}
        for name in CAP_PARAMS:
            p = _lookup_param(el, name)
            raw = _param_raw(p) if p is not None else None
            if raw is not None and raw[1] is not None:
                params[name] = raw
        try:
            is_new = bool(revit_helpers.is_new_construction(el, doc))
        except Exception:
            is_new = None
        snaps.append({
            "id": n.element_id, "name": n.fixture_name or "UNNAMED",
            "mbh": float(getattr(n, "gas_load_mbh", 0.0) or 0.0),
            "family": family, "type_id": type_id, "params": params,
            "size_in": _connector_inches(el), "is_new": is_new})
    return snaps


def _restore_one_cap(doc, snap, element):
    """Inside a transaction: put the drawn Type back on a swapped cap, at
    the size Revit gave it, with its name and load, joined to the same
    pipe. Raises revit_helpers.Rollback with the reason when it cannot."""
    conns = _cap_connectors(element)
    first = conns[0] if conns else None
    radius = first.Radius if first is not None else None
    partners = []
    if first is not None:
        for r in first.AllRefs:
            if (r.Owner.Id != element.Id
                    and str(r.ConnectorType) != "Logical"):
                partners.append(r)
    element.ChangeTypeId(snap["type_id"])
    doc.Regenerate()
    if radius is not None:
        p = _lookup_param(element, "Nominal Radius")
        if p is not None and not p.IsReadOnly:
            p.Set(radius)
        else:
            revit_helpers._log_entry(
                "WARNING", "_restore_one_cap", snap["id"],
                "No writable 'Nominal Radius': the cap keeps its Type size.")
    for name, raw in sorted(snap["params"].items()):
        p = _lookup_param(element, name)
        if p is None or p.IsReadOnly:
            raise revit_helpers.Rollback(
                "{0} is not on the drawn Type".format(name))
        p.Set(raw[1])
    doc.Regenerate()
    now = _cap_connectors(element)
    if not now:
        raise revit_helpers.Rollback("no piping connector after the swap")
    for r in partners:
        if not now[0].IsConnectedTo(r):
            try:
                now[0].ConnectTo(r)
            except Exception as e:
                raise revit_helpers.Rollback(
                    "could not rejoin pipe {0} ({1})".format(
                        revit_helpers.eid_int(r.Owner.Id), str(e)))


def _restore_swapped_caps(doc, snaps, run_step=None):
    """STEP 10: a gas cap whose family changed during the write (Revit swaps
    a cap to the routing preference cap when its pipe changes size, and that
    family carries no FIXTURE_NAME or GAS_LOAD_MBH) gets its drawn Type,
    name and load back, one transaction each, checked after the commit.

    Returns {"restored", "failed", "rows"}; rows are console lines
    {"text", "kind"}."""
    out = {"restored": [], "failed": [], "rows": []}
    swapped = []
    for s in snaps:
        el = revit_helpers.current_element(doc, s["id"])
        if el is None:
            out["failed"].append(s["id"])
            out["rows"].append({"kind": "error", "text": (
                "{0} (element {1}): its cap was deleted during the size "
                "write. Put the {2} cap back with FIXTURE_NAME {0} and "
                "GAS_LOAD_MBH {3:g} before the next run.").format(
                    s["name"], s["id"], s["family"], s["mbh"])})
            continue
        try:
            fam = el.Symbol.FamilyName
        except Exception:
            fam = None
        if fam != s["family"]:
            swapped.append((s, el, fam))
    if not swapped:
        return out

    def one(item):
        _restore_one_cap(doc, item[0], item[1])

    r = revit_helpers.run_each(doc, "RJA Tools - Gas cap restore", swapped,
                               one, item_id=lambda i: i[0]["id"],
                               runner=run_step)
    reasons = dict((f["id"], f["reason"]) for f in r["failed"])
    for s, _el, fam in swapped:
        el = revit_helpers.current_element(doc, s["id"])
        try:
            now = el.Symbol.FamilyName if el is not None else None
        except Exception:
            now = None
        why = reasons.get(s["id"])
        if why is None and now != s["family"]:
            why = "Revit kept {0}".format(now or "no family")
        swap_words = ("{0} (element {1}): Revit swapped its cap to {2} when "
                      "its pipe was resized, which drops FIXTURE_NAME and "
                      "GAS_LOAD_MBH.").format(s["name"], s["id"],
                                              fam or "another family")
        if why is None:
            out["restored"].append(s["id"])
            out["rows"].append({"kind": "warn", "text": (
                "{0} Its {1} Type, name and load were put back, at {2}.")
                .format(swap_words, s["family"],
                        size_text(_connector_inches(el)))})
            revit_helpers._log_entry("INFO", "_restore_swapped_caps",
                                     s["id"], "Cap Type, name, load put "
                                     "back after a swap to {}.".format(fam))
        else:
            out["failed"].append(s["id"])
            out["rows"].append({"kind": "error", "text": (
                "{0} It could not be put back ({1}). Change it back to {2} "
                "and enter FIXTURE_NAME {3} and GAS_LOAD_MBH {4:g} before "
                "the next run.").format(swap_words, str(why).rstrip("."),
                                        s["family"], s["name"], s["mbh"])})
            revit_helpers._log_entry("ERROR", "_restore_swapped_caps",
                                     s["id"], "Not put back: {}".format(why))
    return out


def cap_size_texts(name, cap_id, cap_in, into_id, into_in, smaller):
    """The warnings for one existing unit (Colin, 2026-12-07). cap_in is
    its connection as drawn before the write; into_in the pipe into it
    after; smaller is [(pipe_id, inches)] on its run, upstream to the
    nearest tee, smaller than the connection. Pure."""
    texts = []
    if into_in is not None and cap_in is not None and \
            into_in > cap_in + CAP_SIZE_TOL_IN:
        texts.append(
            "{0} (element {1}) is an existing unit with a {2} connection; "
            "pipe {3} into it is {4}. Provide a reducer at the unit.".format(
                name, cap_id, size_text(cap_in), into_id, size_text(into_in)))
    if smaller:
        texts.append(
            "{0} upstream of existing unit {1} (element {2}) {3} smaller "
            "than its {4} connection.".format(
                ", ".join("Pipe {0} ({1})".format(pid, size_text(pin))
                          for pid, pin in smaller),
                name, cap_id, "is" if len(smaller) == 1 else "are",
                size_text(cap_in)))
    return texts


def _cap_size_warnings(graph, snaps, doc):
    """Existing phase units only: the pipe into the unit larger than its
    drawn connection (a reducer at the unit), or a pipe on its run up to the
    nearest tee smaller than the connection. Sizes are read from the model
    after the write; the connection is the size drawn before it."""
    to_edge = {}
    for e in graph.edges.values():
        if e.to_node_id is not None:
            to_edge.setdefault(e.to_node_id, e)
    texts = []
    for s in snaps:
        if s.get("is_new") is not False or s.get("size_in") is None:
            continue
        edge = to_edge.get(s["id"])
        if edge is None or edge.pipe is None:
            continue
        into = revit_helpers.current_element(
            doc, revit_helpers.eid_int(edge.pipe.Id))
        smaller = []
        e = edge
        for _ in range(50):
            if e is None or e.pipe is None:
                break
            pipe = revit_helpers.current_element(
                doc, revit_helpers.eid_int(e.pipe.Id))
            pin = _connector_inches(pipe)
            if pin is not None and pin < s["size_in"] - CAP_SIZE_TOL_IN:
                smaller.append((revit_helpers.eid_int(e.pipe.Id), pin))
            node = graph.nodes.get(e.from_node_id)
            if (node is None or node.node_type not in ("fitting", "elbow")
                    or node.element_id == getattr(graph, "origin_id", None)
                    or sizing_engine.fitting_resize_exempt(node, graph)):
                break
            e = to_edge.get(e.from_node_id)
        texts.extend(cap_size_texts(
            s["name"], s["id"], s["size_in"],
            revit_helpers.eid_int(edge.pipe.Id), _connector_inches(into),
            list(reversed(smaller))))
    return texts


def _new_fit_counts():
    """The counts _resize_fittings fills. failures holds the text lines,
    failure_rows the same failures as data for the console table. prv counts
    the meter and PRVs left as drawn."""
    return {"resized": 0, "no_sized_pipe": 0, "existing": 0,
            "no_element": 0, "appliance": 0, "replaced": 0,
            "transitions": 0, "transitions_removed": 0, "prv": 0,
            "failures": [], "failure_rows": [], "joints_held": []}


def _fit_fail(counts, node, family, reason):
    """Record one fitting failure, as a text line and as a table row."""
    counts["failures"].append("Fitting {} ({}): {}".format(
        node.element_id, family, reason))
    counts["failure_rows"].append({"id": node.element_id,
                                   "family": family or "",
                                   "reason": reason})


def _transition_ids(graph):
    """Ids of the fittings that are transitions, read BEFORE the pipes are
    resized: Revit may delete a transition during the resize, after which
    its part type can no longer be read."""
    ids = set()
    for node in graph.nodes.values():
        if node.node_type not in ("tee", "fitting", "elbow", "fixture"):
            continue
        if node.is_gas_fixture:
            continue
        if node.is_transition or revit_helpers.is_transition(node.element):
            ids.add(node.element_id)
    return ids


def _set_pipe_diameter(pipe, nominal_inches):
    """revit_helpers.set_pipe_diameter, recording the approach that worked
    first (shown in the Summary). Nothing prints per pipe."""
    ok, name = revit_helpers.set_pipe_diameter(pipe, nominal_inches)
    if ok and _confirmed_approach[0] is None:
        _confirmed_approach[0] = name
    return ok, name


def _existing_pipe_sizes(graph, new_sizes, result, doc):
    """{pipe id: modeled nominal size or None} for the existing phase pipes
    in the graph, read from the drawn diameter on the table of each pipe's
    own system (sizing_engine.edge_table_id, by its run_key). A new fitting
    is never sized below these (n=3). An open ended pipe has no system table
    and is skipped (logged), never read on the meter table."""
    sizes = {}
    for pipe_id, edge in graph.edges.items():
        if pipe_id in new_sizes or edge.pipe is None:
            continue
        if not revit_helpers.is_valid_element(edge.pipe):
            continue
        if revit_helpers.is_new_construction(edge.pipe, doc):
            continue    # a new pipe with no size this run (open end)
        table_id = sizing_engine.edge_table_id(result, edge)
        if table_id is None:
            revit_helpers._log_entry(
                "INFO", "_existing_pipe_sizes", pipe_id,
                "Existing pipe with no downstream node (or no system "
                "table): its size is not read.")
            continue
        sizes[pipe_id] = _get_pipe_nominal_size(edge.pipe, table_id)
    return sizes


def _resize_fittings(graph, new_sizes, doc, transition_ids=None,
                     existing_sizes=None, run_step=None):
    """Resize the new construction fittings to the pipes sized this run.

    For each fitting the target size is the highest-load connected pipe in
    new_sizes; a new fitting that also joins existing phase pipes takes the
    largest of all its pipes, the existing ones at their modeled size from
    existing_sizes, so a new tee on an existing main never shrinks the main
    (n=3). A valve with a transition on each side reads the pipes past them.
    An existing phase fitting is never resized (Colin, 2026-11-02); the meter
    and every PRV are never resized (n=29). Transitions are never resized
    here (Colin, 2026-11-19): Revit updates or removes them with their
    pipes. transition_ids is from _transition_ids(), taken before the pipe
    resize. Only 'Nominal Radius' is written; Connector.Radius writes
    disconnect fittings (verified 2026-10-12). A "joint" node (no Revit
    element) is never in this list.

    Each fitting is its own transaction (Gas Sizer plan 2.2): one that
    raises, or whose joint came apart and could not be held, is rolled back
    alone and listed; the rest stay.
    """
    counts = _new_fit_counts()
    transition_ids = transition_ids or set()
    done_ids = set()
    nodes = [n for n in graph.nodes.values()
             if n.node_type in ("tee", "fitting", "elbow", "fixture")]
    saved = {}

    def one(node):
        # counts are kept only when the transaction commits
        saved.clear()
        saved["_done"] = set(done_ids)
        saved.update((k, counts[k]) for k in _FIT_COUNT_KEYS)
        saved.update((k, len(counts[k])) for k in _FIT_LIST_KEYS)
        _resize_one_fitting(node, graph, new_sizes, doc, counts, done_ids,
                            transition_ids, existing_sizes)

    def runner(doc_, name, action):
        err = (run_step or revit_helpers.run_in_transaction)(doc_, name,
                                                            action)
        if err is not None and saved:
            for k in _FIT_COUNT_KEYS:
                counts[k] = saved[k]
            for k in _FIT_LIST_KEYS:
                del counts[k][saved[k]:]
            done_ids.clear()
            done_ids.update(saved["_done"])
        return err

    r = revit_helpers.run_each(doc, "RJA Tools - Gas fitting", nodes, one,
                               item_id=lambda n: n.element_id,
                               runner=runner)
    by_id = dict((n.element_id, n) for n in nodes)
    for f in r["failed"]:
        node = by_id.get(f["id"])
        _fit_fail(counts, node, node.family_name if node else "Fitting",
                  f["reason"])
        revit_helpers._log_entry("ERROR", "_resize_fittings", f["id"],
                                 "Rolled back: {}".format(f["reason"]))
    return counts


_FIT_COUNT_KEYS = ("resized", "no_sized_pipe", "existing", "no_element",
                   "appliance", "replaced", "transitions",
                   "transitions_removed", "prv")
_FIT_LIST_KEYS = ("failures", "failure_rows", "joints_held")


def _hold_joints(doc, element, before, node_id, counts):
    """After a resize: every pipe joined before shall be joined now. A
    joint that came apart is held by sliding the fitting at most 6 in.
    (revit_helpers.hold_joint); otherwise this fitting's transaction is
    rolled back (revit_helpers.Rollback) and it keeps its drawn size."""
    if not revit_helpers.is_valid_element(element):
        return
    doc.Regenerate()
    lost = revit_helpers.lost_neighbours(
        before, revit_helpers.neighbour_ids(element, through_transitions=True))
    if not lost:
        return
    held, note = revit_helpers.hold_joint(doc, element, lost)
    if held:
        counts["joints_held"].append({"id": node_id, "note": note})
        return
    raise revit_helpers.Rollback(
        "a joint came apart when it was resized and could not be held "
        "({}). Left at its drawn size".format(note))


def _resize_one_fitting(node, graph, new_sizes, doc, counts, done_ids,
                        transition_ids=(), existing_sizes=None):
    """Resize one fitting node. A fitting Revit deleted when its pipes were
    resized is found again on the connected pipes and sized instead."""
    if node.element is None:
        counts["no_element"] += 1
        return

    # The meter and every PRV keep the size drawn (n=29).
    exempt = sizing_engine.fitting_resize_exempt(node, graph)
    if exempt:
        counts["prv"] += 1
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "Not resized: {}.".format(exempt))
        return

    element = node.element
    replaced = False
    if not revit_helpers.is_valid_element(element):
        element = revit_helpers.current_element(doc, node.element_id)
    if element is None:
        pipes = [e.pipe for e in graph.edges.values()
                 if node.element_id in (e.from_node_id, e.to_node_id)
                 and e.pipe is not None]
        # A transition Revit removed because its pipes became the same size
        # is the expected result, not a failure: its pipes now join.
        if (node.element_id in transition_ids
                and (revit_helpers.pipes_joined(pipes)
                     or revit_helpers.ends_connected(pipes,
                                                     node.location_xyz))):
            counts["transitions_removed"] += 1
            revit_helpers._log_entry(
                "INFO", "_resize_fittings", node.element_id,
                "Transition removed or replaced by Revit, its pipe ends "
                "are connected.")
            return
        element, _d = revit_helpers.find_replacement_fitting(
            pipes, node.location_xyz, set(graph.nodes.keys()) | done_ids)
        if element is None:
            _fit_fail(counts, node, node.family_name,
                      "deleted by Revit when its pipes were resized, and no "
                      "replacement fitting was found on its pipes.")
            return
        replaced = True
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "Deleted by Revit; replacement {} sized instead.".format(
                revit_helpers.eid_int(element.Id)))

    # Transitions are left to Revit (a replacement counts the same way).
    if revit_helpers.is_transition(element):
        counts["transitions"] += 1
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "Transition: size comes from its pipes, left to Revit.")
        return

    if not revit_helpers.is_new_construction(element, doc):
        counts["existing"] += 1
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "Existing phase (or phase unreadable): not resized.")
        return

    # The highest-load new pipe that touches it sets the size, never below
    # an existing pipe it joins; a valve with a transition on each side
    # reads the pipes past them (Horse Creek).
    target_size, via_transition = sizing_engine.fitting_target_size(
        node.element_id, graph, new_sizes, transition_ids, existing_sizes)
    if via_transition:
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "No sized pipe touches it; size {} read through a transition."
            .format(target_size))

    if target_size is None:
        counts["no_sized_pipe"] += 1
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "No new construction pipe sized this run touches it: not "
            "resized.")
        return

    # An appliance is resized only when it is a cap style family with a
    # 'Nominal Radius' (the cap first, then the stub pipe, STEP 9).
    if node.is_gas_fixture and _lookup_param(
            element, "Nominal Radius") is None:
        counts["appliance"] += 1
        revit_helpers._log_entry(
            "INFO", "_resize_fittings", node.element_id,
            "Appliance with no 'Nominal Radius': not resized.")
        return

    nominal_inches = sizing_engine.NOMINAL_TO_INCHES.get(target_size)
    if nominal_inches is None:
        _fit_fail(counts, node, node.family_name,
                  "unrecognised nominal size '{}'.".format(target_size))
        return

    # piping connectors only on a Type swap (n=30): no pipe end is moved
    # onto an electrical connector of a gas valve
    before = revit_helpers.neighbour_ids(element, through_transitions=True)
    ok, approach = revit_helpers.set_fitting_size(element, nominal_inches,
                                                  piping_only=True)
    if ok:
        _hold_joints(doc, element, before, node.element_id, counts)
        counts["resized"] += 1
        if replaced:
            counts["replaced"] += 1
            done_ids.add(revit_helpers.eid_int(element.Id))
    else:
        why = revit_helpers.last_fitting_failure() or approach
        _fit_fail(counts, node, node.family_name,
                  "could not set size to {}\" ({}).".format(
                      target_size, str(why).rstrip(".")))


def _size_one_stub(s, graph):
    """Size one fixture stub pipe (STEP 9). True when it was written."""
    edge = graph.edges.get(s["pipe_id"])
    if (edge is None or edge.pipe is None
            or not revit_helpers.is_valid_element(edge.pipe)):
        revit_helpers._log_entry(
            "ERROR", "size_gas_stubs", s["pipe_id"],
            "Stub pipe NOT FOUND in graph, or deleted.")
        return False
    nominal_inches = sizing_engine.NOMINAL_TO_INCHES.get(
        s["recommended_size"])
    if nominal_inches is None:
        revit_helpers._log_entry(
            "ERROR", "size_gas_stubs", s["pipe_id"],
            "Unrecognised nominal size '{}'.".format(s["recommended_size"]))
        return False
    ok, _approach = _set_pipe_diameter(edge.pipe, nominal_inches)
    return ok


def _lookup_param(element, name):
    """element.LookupParameter(name), or None when it raises (logged)."""
    try:
        return element.LookupParameter(name)
    except Exception as e:
        revit_helpers._log_entry(
            "WARNING", "_lookup_param", revit_helpers.eid_int(element.Id),
            "LookupParameter('{}') raised: {}".format(name, str(e)))
        return None


def _get_pipe_nominal_size(pipe, table_id):
    """The nominal size name from table_id's own size list for a pipe's drawn
    diameter, or None (logged). The table's own list keeps a copper or CSST
    pipe from reading as the steel name sharing its diameter."""
    pipe_id = revit_helpers.eid_int(pipe.Id)
    dia_in = revit_helpers.get_pipe_diameter_inches(pipe)
    if dia_in is None:
        revit_helpers._log_entry(
            "WARNING", "_get_pipe_nominal_size", pipe_id,
            "Diameter NOT READABLE, existing pipe not checked.")
        return None
    nominal = sizing_engine.nominal_for_diameter(table_id, dia_in)
    if nominal is None:
        revit_helpers._log_entry(
            "WARNING", "_get_pipe_nominal_size", pipe_id,
            "Diameter {:.3f} in. matches no size in Table {}.".format(
                float(dia_in), table_id))
    else:
        revit_helpers._log_entry(
            "INFO", "_get_pipe_nominal_size", pipe_id,
            "Diameter {:.3f} in. reads as {} in Table {}.".format(
                float(dia_in), nominal, table_id))
    return nominal


def _audit_existing_pipe(pipe_id, edge, recommended_nom, result,
                         overloaded_list, unchecked_list):
    """Check whether an existing pipe's current size handles the new load.
    Undersized (or no published capacity) goes to overloaded_list; a size
    that matches no table size goes to unchecked_list."""
    demand = edge.cumulative_load_mbh
    if demand <= 0:
        return
    ctx = result.get("edge_context", {}).get(pipe_id, {})
    table_id = ctx.get("table_id", result["table_id"])
    run_ft = ctx.get("longest_run_ft", result["longest_run_ft"])

    current_nom = _get_pipe_nominal_size(edge.pipe, table_id)
    if current_nom is None:
        unchecked_list.append({"pipe_id": pipe_id, "table_id": table_id})
        return

    # Demand in the table's units: CFH via heat content (the propane value
    # on 402.4(37)), or the MBH load itself on a propane table 402.4(25) to
    # (36) (Colin, 2026-11-04, 2026-11-20).
    demand_cfh, units = sizing_engine.demand_in_table_units(
        demand, table_id,
        result.get("heat_content_btu_per_cf",
                   shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF),
        result.get("propane_heat_content_btu_per_cf"))
    try:
        current_cap = float(gas_tables.get_capacity(
            table_id, run_ft, current_nom))
    except ValueError as e:
        revit_helpers._log_entry(
            "WARNING", "_audit_existing_pipe", pipe_id,
            "No published capacity: {}".format(str(e)))
        current_cap = None

    if current_cap is None or current_cap < demand_cfh:
        overloaded_list.append({
            "pipe_id": pipe_id,
            "current_nom": current_nom,
            "demand_mbh": float(demand),
            "current_cap": current_cap,
            "units": units,
            "recommended_nom": recommended_nom,
        })


def _summary_info(result, existing_check, w, st, fit, rolled_back):
    """The info dict gas_console.summary reads. Counts come from the
    transactions as committed: a rolled back step has zero successes and is
    named in rolled_back (n=4/49)."""
    return {
        "success": w["success_count"], "stub_success": st["success"],
        "stub_fail": st["fail"], "existing_skip": w["existing_skip_count"],
        "existing_overloaded": len(w["existing_overloaded"]),
        "existing_unchecked": len(w["existing_unchecked"]),
        "fit": fit, "fail_count": w["fail_count"],
        # no approach stands when Revit rolled the pipe sizes back
        "approach": (_confirmed_approach[0] if w.get("committed")
                     else None),
        "table_id": result["table_id"],
        # gas_console.heat_content_text prints what the table used (n=24)
        "heat_content": result["heat_content_btu_per_cf"],
        "propane_heat_content": result.get(
            "propane_heat_content_btu_per_cf"),
        "existing_check": existing_check,
        "zones": result.get("zones") or [],
        "downstream": bool(result.get("downstream_table_id")),
        "longest_run": result["longest_run_ft"],
        "table_row": result["table_length_used_ft"],
        "rolled_back": list(rolled_back),
        "stub_rolled_back": bool(st.get("rolled_back")),
    }


def _print_summary(con, result, existing_check, w, st, fit, rolled_back):
    """The run summary table (themed console, or its markdown twin)."""
    info = _summary_info(result, existing_check, w, st, fit, rolled_back)
    con.emit(gas_console.summary(info), gas_console.summary_md(info))


# ---------------------------------------------------------------------------
# Headless entry (pyRevit agent runtime: no dialog, no pick, no alert)
# ---------------------------------------------------------------------------

def run_headless(doc, start_id, settings=None, decisions=None, write=True,
                 detail="flagged", include_log=False, output=None,
                 oneline=None):
    """Size Gas (oneline None) or Gas Sizer (oneline given) with no UI.
    Returns the headless.result envelope.

    oneline (2026-12-08): None sizes only, as Size Gas did. True, False or
    {"draw": bool, "breakdown": bool} runs the Gas Sizer path: the One-Line
    gate before any write (incomplete piping stops the run with nothing
    changed, drawn or not), and with draw the diagram laid out before the
    writes and drawn after them in the same undo, by the same
    oneline_run code the Gas Sizer button uses. is_tie_in follows the
    start, as on the button. write=False with draw lays the diagram out
    and reports whether it fits, drawing nothing. data["oneline"] reports
    the gate, the layout and the drawing; the drafting view goes under
    created (oneline_view_id, oneline_view_name).

    start_id: the gas meter, or the first new gas pipe at the connection to
    existing. settings["existing"] is the dialog's Scope: None (or
    {"new_construction": True}) is New Construction, a pipe start being the
    start of the system; {size_nominal, length_ft, load_mbh} is Connect into
    Existing, which takes the first new pipe only (a meter is refused).
    settings: table_id (required, see table_options()), pipe_material
    (optional, picks the material when a table id is shared),
    heat_content_btu_per_cf (840), propane_heat_content_btu_per_cf (2500,
    used on the propane CFH Table 402.4(37) only), downstream_table_id (None
    = no mid-stream PRV), existing. Heat contents shall be 500 to 3,000
    BTU/CF. decisions: {"presizing_warnings": "continue" | "stop"}, asked
    only when writing. write=False sizes and reports only (run_query);
    write=True writes pipes, fittings and stubs in one TransactionGroup,
    each element its own transaction through revit_helpers.run_each
    (warnings deleted, Commit status checked; a pipe rolled back undoes the
    whole run, a fitting or stub rolls back alone; run_modify). detail "flagged" lists pipes whose drawn size differs from
    the sized one, existing pipes and zero load pipes; "all" lists every
    pipe.
    """
    import headless
    recorder = headless.RecordingOutput(forward=output)
    state = {"prompter": None}

    def done(status, data=None, errors=None, decision_exc=None,
             created=None):
        log = recorder.log if include_log else None
        prompter = state["prompter"]
        warnings = list(prompter.warnings) if prompter else []
        if decision_exc is not None:
            return headless.needs_decision(TOOL, decision_exc, warnings, log)
        return headless.result(TOOL, status, data=data, warnings=warnings,
                               errors=errors, created=created, log=log)

    try:
        state["prompter"] = headless.HeadlessPrompter(decisions)
        settings = merge_settings(settings)
        one = headless_oneline(oneline)
    except ValueError as exc:
        return done("refused", errors=[str(exc)])
    problems = validate_settings(settings)
    if detail not in DETAILS:
        problems.append("detail shall be 'flagged' or 'all'")
    if problems:
        return done("refused", errors=problems)

    recorder.print_md("# Gas Sizer (headless)" if one is not None
                      else "# Size Gas (headless)")
    try:
        revit_helpers.clear_log()
        element = revit_helpers.get_element_by_id(doc, start_id)
        start = resolve_start(doc, element, settings)
        if start["stop"]:
            return done("refused", errors=[start["stop"]])
        if one is not None:
            one["is_tie_in"] = start["upstream"] is not None
        outcome = size_core(doc, settings, element, start["upstream"],
                            start["existing"], recorder, state["prompter"],
                            write=write, oneline=one)
    except headless.NeedsDecision as exc:
        return done("needs_decision", decision_exc=exc)
    except Exception as exc:
        return done("error", errors=[revit_helpers.exc_text(exc)])

    errors = []
    writes = outcome.get("writes") or {}
    if outcome["stop"]:
        errors.append(outcome["stop"])
    for text in writes.get("transaction_errors") or []:
        if not (outcome["stop"] and text.startswith(PIPE_STEP + ":")):
            errors.append(text)
    data = envelope_data(outcome, start_id, start["kind"], settings, write,
                         detail, doc)
    created = None
    if one is not None:
        data["oneline"], created = oneline_envelope(outcome, one, write)
        # the raw draw result (the Revit view, its stamped name, symbol
        # rows) stays out of data; data["oneline"] summarises it
        if isinstance(data.get("writes"), dict) and "after" in data["writes"]:
            data["writes"] = dict(data["writes"])
            data["writes"].pop("after")
        view = outcome.get("view")
        if view is not None:
            created["oneline_view_id"] = revit_helpers.eid_int(view.Id)
        if data["oneline"].get("error"):
            errors.append("One-Line not drawn: {0}".format(
                data["oneline"]["error"]))
    return done(outcome["status"], data=data, errors=errors,
                created=created)


ONELINE_KEYS = ("draw", "breakdown")


def headless_oneline(oneline):
    """The headless oneline argument as size_core's dict, or None (size
    only). True / False are {"draw": True / False}. Raises ValueError on
    anything else. Pure."""
    if oneline is None:
        return None
    if oneline is True or oneline is False:
        return {"draw": oneline, "breakdown": False}
    if not isinstance(oneline, dict):
        raise ValueError("oneline shall be None, true, false or "
                         "{\"draw\": bool, \"breakdown\": bool}")
    unknown = sorted(k for k in oneline if k not in ONELINE_KEYS)
    if unknown:
        raise ValueError("oneline has unknown key(s) {0}; use draw and "
                         "breakdown".format(", ".join(unknown)))
    out = {}
    for key in ONELINE_KEYS:
        value = oneline.get(key, False)
        if value is not True and value is not False:
            raise ValueError("oneline {0} shall be true or false".format(key))
        out[key] = value
    if out["breakdown"] and not out["draw"]:
        raise ValueError("oneline breakdown needs draw (the Developed "
                         "Length Breakdown is drawn on the diagram)")
    return out


def oneline_envelope(outcome, one, write):
    """data["oneline"] and the created block for a Gas Sizer headless run.
    Pure over the outcome (the view id is added by the caller).

    gate_ok None means the run stopped before the gate (a fixture, sizing
    or start stop). drawn is True only when the drafting view was made.
    The view name is stamped to the second, so it goes in created only:
    two runs compare on data alone (headless.result)."""
    state = outcome.get("oneline") or {}
    writes = outcome.get("writes") or {}
    after = writes.get("after") or {}
    block = {"draw": bool(one.get("draw")),
             "breakdown": bool(one.get("breakdown")),
             "is_tie_in": bool(one.get("is_tie_in")),
             "gate_ok": state.get("gate_ok"),
             "layout_failed": bool(state.get("layout_failed")),
             "laid_out": bool(state.get("laid_out")),
             "drawn": False, "error": None,
             "draw_errors": [], "note": None}
    created = {}
    if after.get("error"):
        block["error"] = str(after["error"])
    elif after.get("drawn"):
        drawn = after["drawn"]
        block["drawn"] = drawn.get("view") is not None
        block["draw_errors"] = list(drawn.get("draw_errors") or [])
        if block["drawn"]:
            created["oneline_view_name"] = after.get("name")
    if not block["draw"]:
        block["note"] = "draw is off: the gate ran, no diagram was laid out"
    elif not write and block["laid_out"]:
        block["note"] = ("plan only: the diagram lays out; run with "
                         "write=True to size and draw it")
    elif writes.get("rolled_back") and not block["drawn"]:
        block["note"] = "the pipe sizes were rolled back, so no diagram"
    elif (write and block["laid_out"] and outcome.get("status") != "ok"
          and not block["drawn"] and not block["error"]):
        block["note"] = ("the run stopped before the write ({0}), so no "
                         "diagram".format(outcome.get("status")))
    return block, created


def envelope_data(outcome, start_id, kind, settings, write, detail, doc=None):
    """The JSON data block of the headless result. Pure over the outcome
    (doc only for the phase of each listed pipe)."""
    graph = outcome["graph"]
    result = outcome["result"] or {}
    detail_by_id = dict((d["pipe_id"], d)
                        for d in (result.get("segment_detail") or []))
    pipes = []
    if graph is not None:
        for pipe_id, size in sorted((result.get("sizes") or {}).items()):
            edge = graph.edges.get(pipe_id)
            seg = detail_by_id.get(pipe_id, {})
            drawn = None
            drawn_in = getattr(edge, "diameter_inches", None) if edge else None
            ctx = (result.get("edge_context") or {}).get(pipe_id, {})
            table_id = ctx.get("table_id", result.get("table_id"))
            if drawn_in:
                drawn = sizing_engine.nominal_for_diameter(table_id, drawn_in)
            is_new = None
            if doc is not None and edge is not None and edge.pipe is not None:
                try:
                    is_new = bool(revit_helpers.is_new_construction(
                        edge.pipe, doc))
                except Exception:
                    is_new = None
            to_node = graph.nodes.get(edge.to_node_id) if edge else None
            changed = drawn != size
            mbh = float(seg.get("demand_mbh", getattr(
                edge, "cumulative_load_mbh", 0.0) or 0.0))
            listed = (detail == "all" or changed or is_new is False
                      or mbh <= 0)
            if not listed:
                continue
            pipes.append({
                "id": pipe_id, "size": size, "drawn": drawn,
                "drawn_in": drawn_in, "changed": changed,
                "mbh": mbh, "demand": seg.get("demand_cfh"),
                "units": seg.get("units"), "capacity": seg.get("capacity_mbh"),
                "table_id": table_id,
                "length_ft": getattr(edge, "length_feet", None),
                "is_new": is_new,
                "stub_to": (to_node.fixture_name or "UNNAMED")
                if (to_node is not None and to_node.is_gas_fixture) else None,
                "note": seg.get("note"),
            })

    fixtures = []
    if graph is not None:
        for n in graph.nodes.values():
            if n.is_gas_fixture:
                fixtures.append({"id": n.element_id, "name": n.fixture_name,
                                 "mbh": float(n.gas_load_mbh or 0.0)})
    lr = (graph.longest_run if graph is not None else None) or {}
    data = {
        "origin": {"id": int(start_id), "start": kind},
        "write": bool(write),
        "table_id": settings.get("table_id"),
        "downstream_table_id": settings.get("downstream_table_id"),
        "heat_content_btu_per_cf": float(settings["heat_content_btu_per_cf"]),
        "propane_heat_content_btu_per_cf": float(
            settings.get("propane_heat_content_btu_per_cf")
            or shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF),
        "existing": settings.get("existing"),
        "nodes": len(graph.nodes) if graph is not None else 0,
        "pipe_segments": len(graph.edges) if graph is not None else 0,
        "fixtures": sorted(fixtures, key=lambda f: f["id"]),
        "total_load_mbh": float(sum([f["mbh"] for f in fixtures], 0.0)),
        "longest_run_ft": result.get("longest_run_ft"),
        "farthest_fixture": lr.get("farthest_fixture_name"),
        "table_row_ft": result.get("table_length_used_ft"),
        "zones": result.get("zones"),
        "existing_check": outcome["existing_check"],
        "presizing_warnings": outcome["warnings"],
        "pipes_listed": detail,
        "pipes": pipes,
        "writes": outcome["writes"],
    }
    if graph is not None:
        data["existing_connections"] = list(graph.existing_connections or [])
        data["existing_appliances"] = list(
            getattr(graph, "existing_appliances", None) or [])
    return data
