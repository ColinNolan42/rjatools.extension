# -*- coding: ascii -*-
"""oneline_run.py  --  the gas One-Line pipeline, shared by the One-Line
button and Gas Sizer (Gas Sizer plan step 8, 2026-12-02).

prepare() is reads and pure work only: snapshot, gate, schematic, notes,
layout and the Developed Length Breakdown. Nothing is written, so a gate
or layout failure stops a run before any change (Colin, 2026-12-02).
draw() places the symbols and the drafting view in two transactions; the
caller owns the TransactionGroup (the One-Line button its own, Gas Sizer
the one around the sizes, one undo). report() prints the console
sections.

IronPython 2.7 and CPython (prepare and report run under the stubs).
"""

import datetime

import gas_console
import gas_labels
import oneline_gate
import oneline_layout
import oneline_schematic
import oneline_snapshot
import sizing_engine
import tie_in


def view_name():
    """The drafting view name, stamped to the second."""
    return "Gas Piping One-Line - {0}".format(
        datetime.datetime.now().strftime("%Y-%m-%d-%H%M%S"))


def prepare(graph, doc, table_id, result, sizing_error=None,
            downstream_table_id=None, heat_content_btu_per_cf=None,
            propane_heat_content_btu_per_cf=None, existing=None,
            is_tie_in=False, breakdown=False, assume_written=False,
            layout=True, tool=None):
    """Everything up to the drawing, no writes.

    result is sizing_engine.size_system's result (or None with
    sizing_error). assume_written: Gas Sizer prepares before it writes,
    so new pipe is taken at the size about to be written. layout False
    stops after the gate (Gas Sizer with the diagram unticked still stops
    on an incomplete model). tool (oneline_gate.TOOL_GAS_SIZER) sets the
    words of a refusal: nothing was sized or drawn, run Gas Sizer again.

    Returns {"ok", "stop" (alert text or None), "stop_kind", "gate",
    "snap", "sch", "notes", "lay", "breakdown", "layout_failed"}."""
    out = {"ok": False, "stop": None, "stop_kind": "error", "gate": None,
           "snap": None, "sch": None, "notes": None, "lay": None,
           "breakdown": None, "layout_failed": False}
    snap = oneline_snapshot.snapshot(
        graph, doc, table_id, sizing_result=result,
        downstream_table_id=downstream_table_id,
        assume_written=assume_written)
    snap["sizing_error"] = sizing_error
    if result is not None and is_tie_in:
        snap["existing_check"] = sizing_engine.check_existing_pipe(result,
                                                                    graph)
    out["snap"] = snap
    res = oneline_gate.check(snap, tool=tool)
    out["gate"] = res
    if not res["ok"]:
        out["stop"] = "\n".join(oneline_gate.summary_lines(res, limit=12))
        return out
    if not layout:
        out["ok"] = True
        return out

    sch = oneline_schematic.build(snap)
    terms = oneline_schematic.terminals_in_order(sch)
    new_mbh = sum(float(t["mbh"] or 0.0) for t in terms)
    notes = gas_labels.notes_lines(
        table_id, new_mbh, snap["longest_run_ft"],
        downstream_table_id=downstream_table_id,
        existing_mbh=(existing["load_mbh"]
                      if tie_in.existing_for_sizing(existing) else None),
        zones=(snap.get("sizing") or {}).get("zones"),
        heat_content_btu_per_cf=heat_content_btu_per_cf,
        propane_heat_content_btu_per_cf=propane_heat_content_btu_per_cf)
    lay = oneline_layout.layout(sch, notes=notes)
    out.update(sch=sch, notes=notes, lay=lay)
    if any(l.startswith("LAYOUT FAILED") for l in lay["log"]):
        out["layout_failed"] = True
        out["stop"] = oneline_layout.failure_message(
            lay["log"], not_done=res["not_done"])
        return out
    if breakdown:
        out["breakdown"] = oneline_schematic.developed_breakdown(
            sch, longest_run_ft=snap["longest_run_ft"],
            elbow_ft=snap.get("elbow_equiv_ft"),
            tee_ft=snap.get("tee_equiv_ft"))
    out["ok"] = True
    return out


def draw(doc, prepared, name, logger=None):
    """Symbols, then the drafting view with the diagram (and the breakdown
    table, which fails soft). Two transactions; an open one is rolled back
    and the error raised, so the caller's group rolls back the drawing.
    Returns {"view", "sym_rows", "counts", "draw_errors"}."""
    import traceback
    import oneline_draw
    import revit_helpers
    box = {}

    def symbols():
        box["syms"], box["sym_rows"] = oneline_draw.ensure_symbols(doc)

    def view_and_diagram():
        box["view"] = oneline_draw.create_view(doc, name)
        box["counts"], box["draw_errors"] = oneline_draw.draw(
            doc, box["view"], prepared["lay"]["prims"], box["syms"])
        if prepared.get("breakdown") is not None:
            # a table that cannot be drawn never costs the diagram
            try:
                oneline_draw.draw_breakdown(doc, box["view"],
                                            prepared["breakdown"],
                                            prepared["lay"]["bounds"])
            except Exception as ex:
                if logger is not None:
                    logger.error(traceback.format_exc())
                box["draw_errors"].append(
                    "Developed Length Breakdown table not drawn: {0}".format(
                        ex))

    # each step through run_in_transaction: an open transaction is rolled
    # back on error (review n61), warnings never open a Revit dialog and
    # the Commit status is checked; the caller's group then rolls back
    for label, step in (("One-Line symbols", symbols),
                        ("One-Line drafting view", view_and_diagram)):
        err = revit_helpers.run_in_transaction(doc, label, step)
        if err is not None:
            raise RuntimeError("{0}: {1}".format(label, err))
    return {"view": box["view"], "sym_rows": box["sym_rows"],
            "counts": box["counts"], "draw_errors": box["draw_errors"]}


def report(emit, prepared, drawn, name, extra_warnings=()):
    """The One-Line console sections after a drawing. emit(html, md)."""
    sch, snap, lay = prepared["sch"], prepared["snap"], prepared["lay"]
    emit(gas_console.symbols_table(drawn["sym_rows"]),
         gas_console.symbols_table_md(drawn["sym_rows"]))
    emit(gas_console.oneline_summary(sch, snap, name),
         gas_console.oneline_summary_md(sch, snap, name))
    emit(gas_console.length_check(sch, snap), "")
    if prepared.get("breakdown") is not None:
        emit(gas_console.developed_breakdown(prepared["breakdown"]),
             gas_console.developed_breakdown_md(prepared["breakdown"]))
    warns = list(extra_warnings) + list(sch["warnings"])
    warns += [w["text"] for w in prepared["gate"]["warnings"]]
    warns += drawn["draw_errors"]
    if drawn["counts"].get("failed"):
        warns.append("{0} item(s) could not be drawn.".format(
            drawn["counts"]["failed"]))
    if warns:
        emit(gas_console.oneline_warnings(warns),
             gas_console.oneline_warnings_md(warns))
    emit(gas_console.layout_diagnostic(sch, lay),
         gas_console.layout_diagnostic_text(sch, lay))
