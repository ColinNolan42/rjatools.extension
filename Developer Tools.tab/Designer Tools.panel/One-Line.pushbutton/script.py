# -*- coding: ascii -*-
# One-Line.pushbutton/script.py
# Gas piping one-line diagram (rebuilt 2026-11-18, plan:
# FOR CLAUDE\Staging\Gas Test Benches\ONELINE_REBUILD_PLAN.md).
#
# A pyRevit button only, no LLM or MCP at runtime (Colin). Thin on purpose:
#   pick -> walk (pipe_graph) -> One-Line dialog -> Size Gas rerun in memory
#   -> snapshot -> gate (complete and sized, else "Run Size Gas first")
#   -> schematic -> layout -> draw (one undo) -> themed console.
# Every decision lives in lib: oneline_snapshot, oneline_gate,
# oneline_schematic, oneline_layout, oneline_draw, gas_labels, gas_console.
#
# IronPython 2.7 / pyRevit

import os
import sys
import traceback

from pyrevit import script
from Autodesk.Revit.DB import TransactionGroup

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument
output = script.get_output()
logger = script.get_logger()

_lib_dir = os.path.normpath(
    os.path.join(os.path.dirname(__file__), '..', '..', '..', 'lib'))
if _lib_dir not in sys.path:
    sys.path.insert(0, _lib_dir)

import console_report as cr        # noqa: E402
import gas_console                 # noqa: E402
import gas_tables                  # noqa: E402
import oneline_run                 # noqa: E402
import pipe_graph                  # noqa: E402
import revit_helpers               # noqa: E402
import shared_params               # noqa: E402
import sizing_engine               # noqa: E402
import tie_in                      # noqa: E402
import ui_helpers                  # noqa: E402

TITLE = "Gas One-Line"


def _alert(text, kind="error"):
    ui_helpers.rja_alert(TITLE, text, kind)


def _emit(html, md):
    cr.emit(output, html, lambda: output.print_md(md), logger, TITLE)


def _pick(connect_existing):
    """The meter, or the first new gas pipe at an existing building. With
    Connect into Existing (connect_existing true) only the pipe is taken.
    Returns (element, upstream or None) or (None, None)."""
    el = ui_helpers.pick_element(
        uidoc, doc, TITLE,
        ui_helpers.PICK_GAS_EXISTING if connect_existing
        else ui_helpers.PICK_GAS)
    if el is None:
        err = ui_helpers.last_pick_error()
        if err:
            _alert("The pick failed: {0}\n\nNothing was drawn.".format(err))
            return None, None
        output.print_md("Selection cancelled. Nothing drawn.")
        return None, None
    # the one gas start check, same words as Size Gas and Diagnose
    start = tie_in.check_gas_start(el, doc, pipe_only=bool(connect_existing))
    if not start["ok"]:
        _alert(start["message"] + "\n\nNothing was drawn.")
        return None, None
    return el, start["upstream"]


def _table(material, label):
    if not label:
        return None
    return gas_tables.get_table_option_by_material_and_short_label(
        material, label)


def main():
    revit_helpers.clear_log()

    # dialog first, then the pick: the same order as Size Gas, Size Water
    # and Duct Performance (Colin, 2026-11-18)
    choice = ui_helpers.show_oneline_picker("Gas One-Line - Select IFGC Table")
    if not choice:
        output.print_md("Cancelled. Nothing drawn.")
        return
    opt = _table(choice["pipe_material"], choice["table_label"])
    table_id = opt["table_id"]
    down = None
    if choice.get("mid_stream_prv"):
        down = _table(choice["pipe_material"],
                      choice.get("downstream_table_label"))
    down_id = down["table_id"] if down else None
    heat = choice["heat_content"]
    propane = choice.get(
        "propane_heat_content_btu_per_cf",
        shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF)
    # Scope, chosen before the pick (Colin, 2026-11-20): None is New
    # Construction, else the existing gas piping entered in the dialog.
    connect_existing = choice.get("existing")

    el, upstream = _pick(connect_existing)
    if el is None:
        return
    is_tie_in = upstream is not None
    el_id = revit_helpers.eid_int(el.Id)

    # walk
    try:
        graph = pipe_graph.build_network(el, doc, upstream)
    except Exception as ex:
        _alert("The piping walk failed:\n\n{0}".format(ex))
        logger.error(traceback.format_exc())
        return

    # Mid Stream PRV box vs the walk: ticked with no mid stream regulator
    # stops, with the Size Gas message (pipe_graph, one home)
    prv_stop = pipe_graph.midstream_prv_stop_message(
        graph, bool(choice.get("mid_stream_prv")))
    if prv_stop is not None:
        _alert(prv_stop + "\n\nNothing was drawn.", "warn")
        return
    prv_notes = []
    if graph.midstream_prv_ids and not down_id:
        prv_notes.append(
            "{0} mid stream PRV(s) found but Mid Stream PRV was not ticked: "
            "the whole system is checked on {1}, as Size Gas sizes it with "
            "the box off.".format(len(graph.midstream_prv_ids), table_id))

    existing = None
    if is_tie_in:
        # New Construction from a pipe: full new construction, new meter.
        existing = tie_in.existing_from_scope(connect_existing)
        if (graph.longest_run is not None
                and tie_in.existing_for_sizing(existing) is not None):
            pipe_graph.apply_existing_conditions(
                graph, existing["size_nominal"], existing["length_ft"],
                existing["load_mbh"])

    info = {"meter": "{0} ({1})".format(
                "New pipe at existing" if is_tie_in else "Gas meter", el_id),
            "table": opt["label"].split("  [")[0], "table_id": table_id,
            # gas_console prints the heat content the table used
            "heat_content": heat, "propane_heat_content": propane,
            "downstream_table": down["label"].split("  [")[0] if down else None,
            "origin_kind": "tie_in" if is_tie_in else "meter"}
    if existing is not None:
        info["existing"] = tie_in.existing_inputs_text(existing)
    _emit(gas_console.oneline_inputs(info), gas_console.oneline_inputs_md(info))

    # Size Gas rerun in memory (writes nothing): the gate compares sizes
    result, sizing_error = None, None
    if graph.longest_run is not None:
        try:
            result = sizing_engine.size_system(
                graph, choice["pipe_material"], opt["inlet_pressure_psi"],
                table_id, heat_content_btu_per_cf=heat,
                downstream_table_id=down_id,
                propane_heat_content_btu_per_cf=propane)
        except ValueError as ex:
            sizing_error = str(ex)
    else:
        sizing_error = "no longest run (no gas fixture reached)"

    # snapshot, gate, schematic, notes, layout (lib/oneline_run, shared
    # with Gas Sizer)
    prepared = oneline_run.prepare(
        graph, doc, table_id, result, sizing_error=sizing_error,
        downstream_table_id=down_id, heat_content_btu_per_cf=heat,
        propane_heat_content_btu_per_cf=propane, existing=existing,
        is_tie_in=is_tie_in,
        breakdown=bool(choice.get("developed_length_breakdown")))
    _emit(gas_console.gate(prepared["gate"]),
          gas_console.gate_md(prepared["gate"]))
    if prepared["layout_failed"]:
        _emit(gas_console.layout_diagnostic(prepared["sch"], prepared["lay"]),
              gas_console.layout_diagnostic_text(prepared["sch"],
                                                 prepared["lay"]))
    if not prepared["ok"]:
        _alert(prepared["stop"])
        return

    # draw: one undo
    view_name = oneline_run.view_name()
    tg = TransactionGroup(doc, "RJA Tools - Gas One-Line Diagram")
    tg.Start()
    try:
        drawn = oneline_run.draw(doc, prepared, view_name, logger)
        tg.Assimilate()
    except Exception as ex:
        try:
            tg.RollBack()
        except Exception as rb:
            logger.error("TransactionGroup rollback failed: {0}".format(rb))
        logger.error(traceback.format_exc())
        _alert("Drawing failed, nothing was kept:\n\n{0}".format(ex))
        return

    oneline_run.report(_emit, prepared, drawn, view_name, prv_notes)

    # Open the new view only AFTER the command returns. Setting
    # uidoc.ActiveView inside the command left Revit 2024 (Grantham 4) and
    # Revit 2025 (Horse Creek) stuck: the journal showed the view open and
    # the command never ending, Revit taking no input (2026-11-19).
    # RequestViewChange queues the switch for when Revit regains control.
    try:
        uidoc.RequestViewChange(drawn["view"])
    except Exception as ex:
        logger.warning("Could not open the new view: {0}".format(ex))
        output.print_md("Open **{0}** from the Project Browser, Drafting "
                        "Views.".format(view_name))


main()
