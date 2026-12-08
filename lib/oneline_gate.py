# -*- coding: ascii -*-
"""
oneline_gate.py

One-Line rebuild step 2b (Colin, 2026-11-18): One-Line runs only after
Gas Sizer, on a complete system whose drawn sizes equal what Gas Sizer
requires. check(snap) returns every reason the diagram shall not be drawn;
the button stops with "Run Gas Sizer first" (only sizing reasons) or "Fix
the piping model, then run Gas Sizer again" (any model reason) and lists
them, model reasons first.

    res = check(snap)
    res["ok"]        True when nothing rejects
    res["errors"]    [{"code", "id", "text"}]  each one rejects
    res["warnings"]  [{"code", "id", "text"}]  printed, do not reject

Input is an oneline_snapshot dict (with the in memory size_system result
already folded into each edge's "required_size", and "sizing_error" set
when size_system raised). Pure Python, no Revit import. ASCII source.
"""

import gas_labels
import sizing_engine


RUN_SIZE_GAS = "Run Gas Sizer first"
# G3 2026-11-19: an open stub, a 0 MBH fixture or a missing name is not
# fixed by running Gas Sizer again; the headline says to fix the model.
FIX_MODEL = "Fix the piping model, then run Gas Sizer again"
# reasons Gas Sizer itself clears; every other code is a model problem
SIZING_CODES = ("sizing_error", "unsized", "size_unreadable", "size_mismatch")
# a drawn pipe matches Gas Sizer when its diameter is within this of the
# required size's diameter (Colin, 2026-11-20). Names are not compared: the
# CSST pairs EHD-23 / EHD-25 and the like share one diameter, so a pipe Size
# Gas sized EHD-25 reads back as EHD-23. Half the smallest step between two
# sizes in any table (1/4 to 3/8 K&L, 0.125 in.) is 0.0625.
DIAMETER_TOL_IN = 0.05
# Categories of piping parts (fittings, valves, regulators). A node of any
# other category typed "fitting" or "tee" by its connector count is
# equipment piped straight to gas (an RTU with a condensate connector).
PIPING_CATEGORY_WORDS = ("Fitting", "Accessor")
CAP_HINT = ("Use a gas fixture cap (RJA- Gas Equipment Cap) with a "
            "FIXTURE_NAME and GAS_LOAD_MBH at the equipment")


def is_piping_part(node):
    """True for a pipe fitting or accessory, and when the category was not
    read (older snapshots keep the fitting wording)."""
    category = node.get("category") or ""
    if not category:
        return True
    return any(w in category for w in PIPING_CATEGORY_WORDS)


def _no_cap_text(nid, family):
    return ("{0} {1} is piped straight to the gas line. {2}.".format(
        family or "Element", nid, CAP_HINT))

# The words around the reasons, by the tool that runs the gate (Gas Sizer,
# 2026-12-02): Gas Sizer runs the gate BEFORE it writes, so a refusal means
# nothing was sized or drawn, and the fix is to rerun Gas Sizer.
TOOL_ONE_LINE = "one_line"
TOOL_GAS_SIZER = "gas_sizer"
GAS_SIZER_FIX = "Fix the piping model, then run Gas Sizer again"
WORDING = {
    TOOL_ONE_LINE: {
        "fix": FIX_MODEL, "run": RUN_SIZE_GAS,
        "not_done": "The One-Line was not drawn",
        "ok": "Complete system, every pipe at its Gas Sizer size. Drawing "
              "the One-Line.",
        "ok_md": "complete system, sized to Gas Sizer."},
    TOOL_GAS_SIZER: {
        "fix": GAS_SIZER_FIX, "run": GAS_SIZER_FIX,
        "not_done": "Nothing was sized or drawn",
        "ok": "Complete system. Sizing the piping.",
        "ok_md": "complete system."},
}


def wording(tool=None):
    """The gate's words for tool (default the One-Line button)."""
    return WORDING.get(tool or TOOL_ONE_LINE, WORDING[TOOL_ONE_LINE])


def headline(errors, tool=None):
    """The fix-the-model headline when any reason is a model problem, else
    the run-the-sizer one (the same for Gas Sizer)."""
    if not errors:
        return None
    words = wording(tool)
    if any(e["code"] not in SIZING_CODES for e in errors):
        return words["fix"]
    return words["run"]


def _joined_to(nodes, edges, xid):
    """Id of the walked node or pipe joined to element xid, or None."""
    sx = str(xid)
    for n in nodes.values():
        for c in n.get("connectors") or []:
            if str(c.get("to")) == sx:
                return n["id"]
    for e in edges.values():
        if str(e.get("to")) == sx or str(e.get("from")) == sx:
            return e["id"]
    return None


def _err(out, code, eid, text):
    out.append({"code": code, "id": eid, "text": text})


# An open end is the one fault behind the "could not be reached" and "not
# sized" lines the same element also gets; only the open end is listed
# (Colin, 2026-12-02, G7 S19).
OPEN_END_CODES = ("open_pipe", "open_fitting")
FOLLOW_ON_CODES = ("disconnected", "unsized")


def _drop_follow_on(errors):
    open_ids = set(str(e["id"]) for e in errors
                   if e["code"] in OPEN_END_CODES)
    return [e for e in errors
            if not (e["code"] in FOLLOW_ON_CODES and str(e["id"]) in open_ids)]


def _system_words(classification):
    """DomesticColdWater -> Domestic Cold Water; a System Type name as is."""
    text = str(classification or "a system that is not gas")
    if " " in text:
        return text
    out = ""
    for i, ch in enumerate(text):
        if i and ch.isupper() and not text[i - 1].isupper():
            out += " "
        out += ch
    return out


def _non_gas_is_piping(nodes, from_id):
    """True when the gas side of a non gas stop is piping (a pipe, fitting
    or accessory), or not known. Equipment walked as a fitting (no cap) is
    refused with the cap message; its condensate or water pipe stays a
    note."""
    if from_id is None:
        return True
    node = nodes.get(str(from_id))
    if node is None:
        return True
    if node.get("is_gas_fixture"):
        return False
    return is_piping_part(node)


def _as_int(value):
    """value as an int when it reads as one (snapshot ids are ints in the
    dicts and strings as JSON keys), else value itself."""
    try:
        return int(value)
    except (TypeError, ValueError):
        return value


def required_inches(size_name):
    """Diameter Gas Sizer writes for a required size name, or None."""
    if size_name is None:
        return None
    return sizing_engine.NOMINAL_TO_INCHES.get(size_name)


def diameter_matches(edge):
    """True when the drawn diameter equals the required size's diameter."""
    need_in = required_inches(edge.get("required_size"))
    drawn_in = edge.get("diameter_in")
    if need_in is None or drawn_in is None:
        return False
    return abs(float(drawn_in) - float(need_in)) <= DIAMETER_TOL_IN


def is_existing_edge(edge):
    """Existing phase pipe: not created in the project's last phase (the
    snapshot's is_new, from revit_helpers.is_new_construction)."""
    return edge.get("is_new") is False


def origin_legs(snap):
    """Pipes and fittings leaving the origin (the schematic builds one)."""
    origin = snap.get("origin_id")
    legs = [e["id"] for e in (snap.get("edges") or {}).values()
            if e.get("from") == origin and e.get("to") is not None]
    legs += list((snap.get("children") or {}).get(str(origin)) or [])
    return legs


def check(snap, tool=None):
    """Every reason the system is refused. tool (TOOL_GAS_SIZER) sets the
    words around them: res["headline"], res["not_done"], res["ok_text"]."""
    errors = []
    warnings = []
    nodes = snap.get("nodes") or {}
    edges = snap.get("edges") or {}
    origin = snap.get("origin_id")

    # --- complete system -------------------------------------------------
    if not edges:
        _err(errors, "no_piping", origin,
             "No gas piping was found from the picked start.")
    for eid in snap.get("disconnected") or []:
        _err(errors, "disconnected", eid,
             "Element {0} could not be reached from the meter.".format(eid))
    for e in edges.values():
        if e.get("to") is None:
            _err(errors, "open_pipe", e["id"],
                 "Pipe {0} has an open end.".format(e["id"]))
        elif str(e["to"]) not in nodes:
            # a tie in pipe into an existing phase fitting or appliance the
            # walk did not keep: the schematic cannot follow it (review n17)
            _err(errors, "edge_to_missing", e["id"],
                 "Pipe {0} connects to element {1}, which is not part of the "
                 "walked gas system (an existing phase or non gas element). "
                 "Fix the connection in the model.".format(e["id"], e["to"]))
    legs = origin_legs(snap)
    if edges and len(legs) > 1:
        # only one leg can be drawn from the meter; never draw part of the
        # system (Colin, 2026-11-20, review n60)
        _err(errors, "origin_legs", origin,
             "The start element {0} has {1} connected outlets ({2}); the "
             "One-Line draws one. Fix the model so one pipe leaves the "
             "meter.".format(origin, len(legs),
                             ", ".join(str(i) for i in legs)))
    for n in nodes.values():
        nid = n["id"]
        kind = n.get("kind")
        if nid == origin:
            continue
        if kind in ("tee", "fitting"):
            for c in n.get("connectors") or []:
                if c.get("to") is None:
                    if (is_piping_part(n) or n.get("is_gas_fixture")
                            or n.get("is_prv")):
                        _err(errors, "open_fitting", nid,
                             "Fitting {0} ({1}) has an open connector.".format(
                                 nid, n.get("family") or "fitting"))
                    else:
                        # equipment piped straight to gas, no cap (Colin,
                        # 2026-12-02, G12-MB)
                        _err(errors, "end_not_fixture", nid,
                             _no_cap_text(nid, n.get("family")))
                    break
        if kind == "fixture" and not n.get("is_gas_fixture"):
            if is_piping_part(n):
                _err(errors, "end_not_fixture", nid,
                     "Element {0} ({1}) ends the run but is not a gas "
                     "fixture (no GAS_LOAD_MBH).".format(
                         nid, n.get("family") or "?"))
            else:
                _err(errors, "end_not_fixture", nid,
                     _no_cap_text(nid, n.get("family")))

    # A tie in run connects to existing piping at one point only. New piping
    # that runs into existing piping anywhere else (an abandoned outlet, a
    # second tie) is not walked, carries no load and would be drawn to a "?"
    # end: refused like an open end (Colin, 2026-12-02, G6 S15).
    if snap.get("origin_kind") == "tie_in":
        for xid in snap.get("existing_connections") or []:
            via = _joined_to(nodes, edges, xid)
            _err(errors, "existing_off_tie_in", via if via is not None else xid,
                 "New piping{0} connects to existing piping at element {1}, "
                 "away from the tie in. Cap or remove it.".format(
                     "" if via is None else " at element {0}".format(via),
                     xid))

    fixtures = [n for n in nodes.values() if n.get("is_gas_fixture")]
    if not fixtures:
        _err(errors, "no_fixtures", origin, "No gas fixtures were reached.")
    # The walk's data errors (pipe_graph.data_errors, carried by the
    # snapshot) are the one record of a 0, unreadable or negative
    # GAS_LOAD_MBH; the load is not tested again here (2026-11-20). A FUTURE
    # cap shall carry its planned MBH: at 0 it is a data error like any
    # other 0 MBH fixture (Colin, 2026-11-20).
    seen_load = set()
    for d in snap.get("data_errors") or []:
        did = d.get("element_id")
        if did in seen_load:
            continue
        seen_load.add(did)
        _err(errors, d.get("kind") or "zero_load", did,
             "{0} (element {1}): {2}.".format(
                 (d.get("name") or "").strip() or gas_labels.UNNAMED, did,
                 str(d.get("message") or "GAS_LOAD_MBH cannot be used")
                 .rstrip(".")))
    for n in fixtures:
        if n["id"] in seen_load or _as_int(n["id"]) in seen_load:
            continue
        load = float(n.get("load_mbh") or 0.0)
        name = (n.get("name") or "").strip()
        if not name or name.upper() == gas_labels.UNNAMED:
            _err(errors, "no_name", n["id"],
                 "Gas fixture {0} carries {1} but has no FIXTURE_NAME.".format(
                     n["id"], gas_labels.mbh_text(load)))

    # --- regulators --------------------------------------------------------
    nested = snap.get("nested_prv_ids") or []
    if nested:
        _err(errors, "nested_prv", nested[0],
             "More than one mid stream PRV on a path ({0}). One mid stream "
             "PRV at most.".format(", ".join(str(i) for i in nested)))
    # A mid stream PRV with Mid Stream PRV unticked is not refused: Size
    # Gas sizes that case on the meter table and warns, and so does the
    # One-Line (Colin, 2026-11-20, review n15). The warning text is the
    # button's prv_notes, printed with the other warnings after drawing.

    # --- sizes match Gas Sizer ----------------------------------------------
    if snap.get("sizing_error"):
        _err(errors, "sizing_error", origin,
             "Gas Sizer could not size this system: {0}".format(
                 snap["sizing_error"]))
    else:
        zero_pipes = dict((z.get("pipe_id"), z.get("fixture_ids") or [])
                          for z in snap.get("unsized_zero_load") or [])
        for e in sorted(edges.values(), key=lambda x: x["id"]):
            drawn = e.get("size")
            need = e.get("required_size")
            if is_existing_edge(e):
                # existing pipe is drawn at its modeled size, never refused;
                # Gas Sizer only audits it (Colin, 2026-11-20, n18)
                _existing_size_warning(warnings, e)
                continue
            if need is not None and diameter_matches(e):
                continue
            if need is None and e["id"] in zero_pipes:
                _err(errors, "zero_load_pipe", e["id"],
                     "Pipe {0} leads only to 0 MBH fixture(s) ({1}); Gas Sizer "
                     "leaves it unsized. Enter each fixture's "
                     "GAS_LOAD_MBH.".format(e["id"], ", ".join(
                         str(i) for i in zero_pipes[e["id"]]) or "?"))
                continue
            if need is None:
                _err(errors, "unsized", e["id"],
                     "Pipe {0} has no required size from Gas Sizer.".format(
                         e["id"]))
            elif drawn is None:
                _err(errors, "size_unreadable", e["id"],
                     "Pipe {0} ({1:.3f} in.) is not a size on table {2}; "
                     "required {3}.".format(e["id"],
                                            float(e.get("diameter_in") or 0.0),
                                            e.get("table_id"), need))
            elif drawn != need:
                _err(errors, "size_mismatch", e["id"],
                     "Pipe {0} is {1}, Gas Sizer requires {2}.".format(
                         e["id"], drawn, need))

    # --- warnings ----------------------------------------------------------
    for text in snap.get("read_warnings") or []:
        warnings.append({"code": "model_read", "id": None, "text": text})
    ex = snap.get("existing_check")
    if ex and not ex.get("adequate"):
        warnings.append({"code": "existing_pipe", "id": origin,
                         "text": "Existing {0} pipe is not adequate for the "
                                 "existing plus new load on table {1}.".format(
                                     ex.get("size_nominal"), ex.get("table_id"))})
    # gas piping run into a pipe on another system: everything past it is
    # left out of the sizing, so the run is refused (Colin, 2026-12-02, G7
    # S20). Equipment piped with no cap keeps a note (refused by the cap
    # check already).
    from_map = snap.get("non_gas_from") or {}
    for item in snap.get("non_gas_skipped") or []:
        if _non_gas_is_piping(nodes, from_map.get(str(item[0]))):
            _err(errors, "non_gas", item[0],
                 "Element {0} is on {1}, not gas. The gas piping runs into "
                 "it, so everything past it is left out of the sizing. Put "
                 "it on the gas system.".format(item[0],
                                                _system_words(item[1])))
        else:
            warnings.append({"code": "non_gas", "id": item[0],
                             "text": "Walk stopped at element {0} on a non "
                                     "gas system ({1}).".format(item[0],
                                                                item[1])})

    errors = _drop_follow_on(errors)
    # model problems first: they are what the engineer fixes
    errors = ([e for e in errors if e["code"] not in SIZING_CODES]
              + [e for e in errors if e["code"] in SIZING_CODES])
    words = wording(tool)
    return {"ok": not errors, "errors": errors, "warnings": warnings,
            "headline": headline(errors, tool),
            "not_done": words["not_done"], "ok_text": words["ok"],
            "ok_md": words["ok_md"]}


def _existing_size_warning(warnings, e):
    need_in = required_inches(e.get("required_size"))
    drawn_in = e.get("diameter_in")
    if drawn_in is None or not float(drawn_in):
        warnings.append({"code": "existing_unreadable", "id": e["id"],
                         "text": "Existing pipe {0}: size not readable; the "
                                 "diagram shows it as modeled.".format(e["id"])})
    elif need_in is not None and             float(drawn_in) < float(need_in) - DIAMETER_TOL_IN:
        warnings.append({"code": "existing_small", "id": e["id"],
                         "text": "Existing pipe {0} is {1}, smaller than the "
                                 "{2} Gas Sizer requires. Existing pipe is not "
                                 "resized; the diagram shows its modeled "
                                 "size.".format(e["id"],
                                                e.get("size") or "{0:.3f} in.".format(float(drawn_in)),
                                                e.get("required_size"))})


def _not_done(res):
    return res.get("not_done") or WORDING[TOOL_ONE_LINE]["not_done"]


def summary_lines(res, limit=20):
    """Short text for the themed alert: headline plus the first reasons."""
    if res["ok"]:
        return []
    lines = ["{0}. {1}:".format(res["headline"], _not_done(res))]
    for e in res["errors"][:limit]:
        lines.append("- " + e["text"])
    extra = len(res["errors"]) - limit
    if extra > 0:
        lines.append("- and {0} more (see the console).".format(extra))
    return lines
