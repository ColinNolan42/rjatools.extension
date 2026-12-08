# -*- coding: ascii -*-
"""Tests for the Size Gas headless entry (gas_run.run_headless, its settings,
the start point checks and the result envelope), and the Gas Sizer
oneline option (headless_oneline, oneline_envelope, and run_headless with
oneline_run.prepare and size_core stood in, 2026-12-08).

Plain CPython with the Revit assemblies stubbed. The traversal and the IFGC
sizing are covered by _test_gas_traversal, _test_prv_zones, _test_gas_tie_in
and the live bench runs (G1, G4, G6, G6C, G7 on 2026-11-16, Revit 2027).

Run:  python _test_gas_run_headless.py
"""

import json
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def _install_stubs():
    autodesk = types.ModuleType("Autodesk")
    revit = types.ModuleType("Autodesk.Revit")
    db = types.ModuleType("Autodesk.Revit.DB")
    ui = types.ModuleType("Autodesk.Revit.UI")
    selection = types.ModuleType("Autodesk.Revit.UI.Selection")
    for name in ("BuiltInParameter", "ElementId", "FilteredElementCollector",
                 "BuiltInCategory", "FlowDirectionType", "MEPSystem",
                 "SpecTypeId", "Transaction", "Domain", "XYZ",
                 "PartType", "UnitTypeId", "UnitUtils", "MEPCurve"):
        setattr(db, name, type(name, (object,), {}))
    selection.ObjectType = type("ObjectType", (object,), {"Element": 1})
    autodesk.Revit = revit
    revit.DB = db
    revit.UI = ui
    ui.Selection = selection
    sys.modules.update({
        "Autodesk": autodesk, "Autodesk.Revit": revit,
        "Autodesk.Revit.DB": db, "Autodesk.Revit.UI": ui,
        "Autodesk.Revit.UI.Selection": selection,
        "ui_helpers": types.ModuleType("ui_helpers"),
    })
    pyrevit = types.ModuleType("pyrevit")
    pyrevit.HOST_APP = type("HostApp", (object,), {"version": "2024"})()
    sys.modules["pyrevit"] = pyrevit


_install_stubs()

import headless        # noqa: E402
import shared_params   # noqa: E402
import gas_run         # noqa: E402

# the envelope section below replaces nominal_for_diameter for its fake
# graph; the Gas Sizer end to end runs put the real one back
_REAL_NOMINAL = gas_run.sizing_engine.nominal_for_diameter

FAILS = []
COUNT = [0]


def check(name, cond):
    COUNT[0] += 1
    if not cond:
        FAILS.append(name)
        print("FAIL " + name)


# --- settings ----------------------------------------------------------------
d = gas_run.default_settings()
check("default keys", sorted(d) == ["downstream_table_id", "existing",
                                    "heat_content_btu_per_cf",
                                    "pipe_material",
                                    "propane_heat_content_btu_per_cf",
                                    "table_id"])
check("default propane heat", d["propane_heat_content_btu_per_cf"]
      == float(shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF))
check("no default table", d["table_id"] is None)
check("default heat", d["heat_content_btu_per_cf"]
      == float(shared_params.DEFAULT_HEAT_CONTENT_BTU_PER_CF))
check("no table refused", any("table_id is required" in p
                              for p in gas_run.validate_settings(d)))
ok = gas_run.merge_settings({"table_id": "402.4(10)"})
check("copper 1.0 valid", gas_run.validate_settings(ok) == [])
try:
    gas_run.merge_settings({"table": "402.4(10)"})
    check("unknown key raises", False)
except ValueError as exc:
    check("unknown key raises", "table" in str(exc))
check("unknown table", "not an offered" in gas_run.validate_settings(
    dict(ok, table_id="402.4(99)"))[0])
check("material mismatch", "for Schedule 40 Steel" in gas_run.validate_settings(
    dict(ok, pipe_material="Schedule 40 Steel"))[0])
# gas_tables.read_heat_content: a number from 500 to 3,000 BTU/CF (n=34/39)
check("heat zero", gas_run.validate_settings(
    dict(ok, heat_content_btu_per_cf=0)) == [
        "heat_content_btu_per_cf shall be between 500 and 3000 BTU/CF."])
check("heat slipped digit", gas_run.validate_settings(
    dict(ok, heat_content_btu_per_cf=8400)) == [
        "heat_content_btu_per_cf shall be between 500 and 3000 BTU/CF."])
check("heat text", gas_run.validate_settings(
    dict(ok, heat_content_btu_per_cf="x")) == [
        "heat_content_btu_per_cf shall be a number."])
check("heat nan", gas_run.validate_settings(
    dict(ok, heat_content_btu_per_cf=float("nan"))) == [
        "heat_content_btu_per_cf shall be a number."])
check("propane heat checked", gas_run.validate_settings(
    dict(ok, propane_heat_content_btu_per_cf=25000)) == [
        "propane_heat_content_btu_per_cf shall be between 500 and 3000 "
        "BTU/CF."])
check("propane heat valid", gas_run.validate_settings(
    dict(ok, propane_heat_content_btu_per_cf=2516)) == [])

# Mid stream PRV: same material and gas, never a higher pressure (S11).
zoned = gas_run.merge_settings({"table_id": "402.4(12)",
                                "downstream_table_id": "402.4(10)"})
check("MP to LP valid", gas_run.validate_settings(zoned) == [])
s11 = gas_run.validate_settings(dict(zoned, table_id="402.4(10)",
                                     downstream_table_id="402.4(12)"))
check("S11 higher pressure", len(s11) == 1 and "higher pressure" in s11[0])
steel = gas_run.validate_settings(dict(zoned, downstream_table_id="402.4(2)"))
check("downstream other material", len(steel) == 1
      and "shall be a" in steel[0] and "Natural table" in steel[0])

# Existing conditions for a pipe start.
ex = {"size_nominal": "1-1/2 K&L", "length_ft": 60, "load_mbh": 270}
check("existing valid", gas_run.validate_settings(
    dict(ok, table_id="402.4(9)", existing=ex)) == [])
check("existing missing key", gas_run.validate_settings(
    dict(ok, existing={"size_nominal": "1 K&L"})) == [
        "existing is missing length_ft, load_mbh"])
bad_size = gas_run.validate_settings(
    dict(ok, existing=dict(ex, size_nominal="1-1/2")))
check("existing size not in table", len(bad_size) == 1
      and "not in Table 402.4(10)" in bad_size[0])
check("existing negative", gas_run.validate_settings(
    dict(ok, existing=dict(ex, length_ft=-1))) == [
        "existing length_ft shall be 0 or more"])
check("existing not a dict", gas_run.validate_settings(
    dict(ok, existing=5)) == [
        "existing shall be {size_nominal, length_ft, load_mbh}"])
check("existing new construction", gas_run.validate_settings(
    dict(ok, existing={"new_construction": True})) == [])

opts = gas_run.table_options()
check("table options", len(opts) == len(gas_run.gas_tables.TABLE_OPTIONS)
      and set(opts[0]) == set(["table_id", "material", "gas",
                               "inlet_pressure_psi", "label"]))

# Dialog answer to settings (the button path).
choice = {"pipe_material": opts[0]["material"],
          "table_label": gas_run.gas_tables._short_label(
              gas_run.gas_tables.TABLE_OPTIONS[0]),
          "heat_content": 1000, "mid_stream_prv": False,
          "downstream_table_label": None}
sd = gas_run.settings_from_dialog(choice)
check("dialog to settings", sd["table_id"] == opts[0]["table_id"]
      and sd["heat_content_btu_per_cf"] == 1000.0
      and sd["downstream_table_id"] is None
      and sd["existing"] is None
      and sorted(sd) == sorted(gas_run.default_settings()))
check("dialog without propane box gives the default",
      sd["propane_heat_content_btu_per_cf"]
      == shared_params.DEFAULT_PROPANE_HEAT_CONTENT_BTU_PER_CF)
scope = {"size_nominal": "1-1/2", "length_ft": 40.0, "load_mbh": 200.0}
sd = gas_run.settings_from_dialog(dict(
    choice, propane_heat_content_btu_per_cf=2400, existing=scope))
check("dialog propane and scope carried",
      sd["propane_heat_content_btu_per_cf"] == 2400.0
      and sd["existing"] == scope)

# --- refusals before any Revit call -------------------------------------------
r = gas_run.run_headless(None, 1, settings={})
check("refused no table", r["status"] == "refused"
      and "table_id is required" in r["errors"][0])
r = gas_run.run_headless(None, 1, settings={"table_id": "402.4(10)"},
                         detail="some")
check("refused detail", r["status"] == "refused")
r = gas_run.run_headless(None, 1, settings={"typo": 1})
check("refused unknown", r["status"] == "refused" and "typo" in r["errors"][0])
r = gas_run.run_headless(None, 1, settings={"table_id": "402.4(10)"},
                         decisions={"presizing_warnings": "yes"})
check("refused bad decision", r["status"] == "refused")


# --- resolve_start --------------------------------------------------------------
class Elem(object):
    def __init__(self, n, pipe=False):
        self.Id = n
        self.pipe = pipe


gas_run.revit_helpers.is_pipe = lambda e: e.pipe
gas_run.revit_helpers.eid_int = lambda i: int(i)
gas_run.revit_helpers.validate_selected_element = lambda e: (
    {"is_valid": e.Id != 13, "reason": "no Out connector"})
gas_run.pipe_graph.check_gas_pipe = lambda e: (
    {"ok": e.Id != 21, "reason": "system is Domestic Cold Water"})
gas_run.tie_in.resolve_new_pipe_upstream = lambda e, doc: (
    {"status": "ok", "reason": "one end is open"} if e.Id != 22
    else {"status": "error", "reason": "both ends new"})

s = gas_run.resolve_start(None, None, ok)
check("no element", s["stop"] == "Could not retrieve selected element.")
s = gas_run.resolve_start(None, Elem(12), ok)
check("meter ok", s["stop"] is None and s["kind"] == "meter"
      and s["upstream"] is None)
s = gas_run.resolve_start(None, Elem(13), ok)
check("bad meter", "no Out connector" in s["stop"])
s = gas_run.resolve_start(None, Elem(21, pipe=True), ok)
check("not a gas pipe", "not a gas pipe" in s["stop"] and s["kind"] == "pipe")
s = gas_run.resolve_start(None, Elem(22, pipe=True), ok)
check("no upstream end", "both ends new" in s["stop"])
s = gas_run.resolve_start(None, Elem(23, pipe=True), ok)
# Colin 2026-11-20: no existing given = full new construction
check("pipe with no existing is new construction",
      s["stop"] is None and s["existing"] == {"new_construction": True}
      and "New construction" in s["existing_text"])
s = gas_run.resolve_start(None, Elem(23, pipe=True), dict(ok, existing=ex))
check("pipe with existing", s["stop"] is None
      and dict(s["existing"], new_construction=None)
      == dict(ex, new_construction=None)
      and s["existing"]["new_construction"] is False
      and s["upstream"]["reason"] == "one end is open")
nc = {"new_construction": True}
s = gas_run.resolve_start(None, Elem(23, pipe=True), dict(ok, existing=nc))
check("pipe new construction", s["stop"] is None and s["existing"] == nc
      and "New construction" in s["existing_text"]
      and s["check"].startswith("New gas piping connection"))
# Connect into Existing takes the first new pipe only (tie_in.check_gas_start
# pipe_only, main's Scope, 2026-11-20): a meter start is refused.
s = gas_run.resolve_start(None, Elem(12), dict(ok, existing=ex))
check("connect into existing refuses a meter",
      "first new gas pipe" in (s["stop"] or "")
      and "Nothing was changed" in s["stop"])
s = gas_run.resolve_start(None, Elem(12), dict(ok, existing=nc))
check("new construction scope still takes the meter", s["stop"] is None
      and s["kind"] == "meter" and s["existing"] is None)
check("stop says nothing was changed", "Nothing was changed" in
      gas_run.resolve_start(None, Elem(13), ok)["stop"])


# --- envelope_data over a fake outcome -------------------------------------------
class Node(object):
    def __init__(self, n, fixture=False, name="", mbh=0.0):
        self.element_id = n
        self.is_gas_fixture = fixture
        self.fixture_name = name
        self.gas_load_mbh = mbh


class Edge(object):
    def __init__(self, n, to, mbh, dia):
        self.element_id = n
        self.to_node_id = to
        self.cumulative_load_mbh = mbh
        self.diameter_inches = dia
        self.length_feet = 10.0
        self.pipe = None


class Graph(object):
    pass


g = Graph()
g.nodes = {1: Node(1), 2: Node(2, True, "RTU-1", 100.0),
           3: Node(3, True, "WH-1", 76.0)}
g.edges = {10: Edge(10, 1, 176.0, 1.0), 11: Edge(11, 2, 100.0, 1.0),
           12: Edge(12, 3, 76.0, 0.75)}
g.longest_run = {"farthest_fixture_name": "RTU-1"}
g.existing_connections = []
gas_run.sizing_engine.nominal_for_diameter = lambda t, d: (
    "1 K&L" if d == 1.0 else "3/4 K&L")
outcome = {"status": "ok", "stop": None, "graph": g,
           "result": {"sizes": {10: "1-1/4 K&L", 11: "1 K&L", 12: "3/4 K&L"},
                      "table_id": "402.4(10)", "longest_run_ft": 99.45,
                      "table_length_used_ft": 100, "zones": [],
                      "segment_detail": [
                          {"pipe_id": 10, "demand_mbh": 176.0,
                           "demand_cfh": 209.5, "units": "CFH",
                           "capacity_mbh": 445, "note": ""}]},
           "existing_check": None, "warnings": {"prv": []}, "writes": None}
data = gas_run.envelope_data(outcome, 7, "meter", ok, False, "flagged")
check("flagged lists changed only", [p["id"] for p in data["pipes"]] == [10])
check("changed row", data["pipes"][0]["size"] == "1-1/4 K&L"
      and data["pipes"][0]["drawn"] == "1 K&L"
      and data["pipes"][0]["demand"] == 209.5)
check("totals", data["total_load_mbh"] == 176.0
      and data["farthest_fixture"] == "RTU-1"
      and data["table_row_ft"] == 100)
all_data = gas_run.envelope_data(outcome, 7, "meter", ok, False, "all")
check("all lists every pipe", [p["id"] for p in all_data["pipes"]]
      == [10, 11, 12])
check("stub named", all_data["pipes"][1]["stub_to"] == "RTU-1")
env = headless.result("size_gas", "ok", data=data)
check("envelope dumps", isinstance(json.dumps(env), str))


# --- Gas Sizer headless: the oneline argument (2026-12-08) ---------------------
hol = gas_run.headless_oneline
check("oneline None sizes only", hol(None) is None)
check("oneline True draws", hol(True) == {"draw": True, "breakdown": False})
check("oneline False gate only", hol(False) == {"draw": False,
                                                "breakdown": False})
check("oneline dict both", hol({"draw": True, "breakdown": True})
      == {"draw": True, "breakdown": True})
check("oneline dict draw only", hol({"draw": True})
      == {"draw": True, "breakdown": False})
check("oneline empty dict is gate only", hol({}) == {"draw": False,
                                                     "breakdown": False})
check("oneline returns a fresh dict", hol(True) is not hol(True))


def _raises(arg, words):
    try:
        hol(arg)
    except ValueError as exc:
        return words in str(exc)
    return False


check("oneline unknown key raises", _raises({"draw": True, "layout": True},
                                            "unknown key(s) layout"))
check("oneline non bool draw raises", _raises({"draw": 1},
                                              "oneline draw shall be true"))
check("oneline non bool breakdown raises",
      _raises({"draw": True, "breakdown": "yes"},
              "oneline breakdown shall be true"))
check("oneline None value raises", _raises({"draw": None},
                                           "oneline draw shall be true"))
check("oneline breakdown without draw raises",
      _raises({"breakdown": True}, "breakdown needs draw"))
check("oneline breakdown with draw False raises",
      _raises({"draw": False, "breakdown": True}, "breakdown needs draw"))
check("oneline string raises", _raises("true", "shall be None, true"))
check("oneline int raises", _raises(1, "shall be None, true"))

r = gas_run.run_headless(None, 1, settings={"table_id": "402.4(10)"},
                         oneline={"draw": True, "breakdown": "x"})
check("run_headless refuses a bad oneline before Revit",
      r["status"] == "refused"
      and r["errors"] == ["oneline breakdown shall be true or false"]
      and r["created"] == {})
r = gas_run.run_headless(None, 1, settings={"table_id": "402.4(10)"},
                         oneline={"draw": True, "size": 2})
check("run_headless refuses an unknown oneline key",
      r["status"] == "refused" and "size" in r["errors"][0])


# --- oneline_envelope over hand made outcomes --------------------------------------
class _View(object):
    Id = 4401


def _oc(state=None, writes=None, **extra):
    o = {"oneline": state, "writes": writes}
    o.update(extra)
    return o


DRAW = {"draw": True, "breakdown": False, "is_tie_in": False}
GATE = {"draw": False, "breakdown": False, "is_tie_in": False}
LAID = {"gate_ok": True, "layout_failed": False, "laid_out": True}

blk, cr_ = gas_run.oneline_envelope(
    _oc({"gate_ok": False, "layout_failed": False, "laid_out": False}),
    DRAW, True)
check("env gate stop", blk["gate_ok"] is False and blk["laid_out"] is False
      and blk["drawn"] is False and blk["error"] is None
      and blk["note"] is None and cr_ == {})
check("env keys", sorted(blk) == sorted(
    ["draw", "breakdown", "is_tie_in", "gate_ok", "layout_failed",
     "laid_out", "drawn", "error", "draw_errors", "note"]))

_stopped = _oc(LAID)
_stopped["status"] = "cancelled"
blk, cr_ = gas_run.oneline_envelope(_stopped, DRAW, True)
check("env laid out but stopped before the write says so",
      blk["drawn"] is False and blk["note"] is not None
      and "cancelled" in blk["note"] and cr_ == {})

blk, cr_ = gas_run.oneline_envelope(_oc(LAID), DRAW, False)
check("env plan only laid out", blk["laid_out"] is True
      and blk["drawn"] is False and cr_ == {}
      and blk["note"].startswith("plan only")
      and "write=True" in blk["note"])

blk, cr_ = gas_run.oneline_envelope(
    _oc({"gate_ok": True, "layout_failed": True, "laid_out": False}),
    DRAW, False)
check("env plan only layout failed", blk["layout_failed"] is True
      and blk["laid_out"] is False and blk["note"] is None)

drawn_writes = {"rolled_back": [], "after": {
    "name": "Gas Piping One-Line - 1", "drawn": {
        "view": _View(), "draw_errors": ["label 7 overlaps"]}}}
blk, cr_ = gas_run.oneline_envelope(
    _oc(LAID, drawn_writes),
    {"draw": True, "breakdown": True, "is_tie_in": True}, True)
check("env drawn", blk["drawn"] is True
      and "view_name" not in blk
      and blk["draw_errors"] == ["label 7 overlaps"]
      and blk["breakdown"] is True and blk["is_tie_in"] is True
      and blk["error"] is None and blk["note"] is None
      and cr_ == {"oneline_view_name": "Gas Piping One-Line - 1"})
check("env draw_errors copied", blk["draw_errors"]
      is not drawn_writes["after"]["drawn"]["draw_errors"])

blk, cr_ = gas_run.oneline_envelope(
    _oc(LAID, {"after": {"name": "N", "drawn": {"view": None}}}), DRAW, True)
check("env drawn without a view is not drawn", blk["drawn"] is False
      and cr_ == {} and blk["draw_errors"] == [])

blk, cr_ = gas_run.oneline_envelope(
    _oc(LAID, {"rolled_back": [], "after": {
        "name": "Gas Piping One-Line - 2",
        "error": RuntimeError("symbol family not loaded")}}), DRAW, True)
check("env drawing error", blk["error"] == "symbol family not loaded"
      and blk["drawn"] is False
      and "view_name" not in blk and cr_ == {})

blk, cr_ = gas_run.oneline_envelope(
    _oc(LAID, {"rolled_back": ["Gas pipe 101"]}), DRAW, True)
check("env rolled back", blk["drawn"] is False and blk["error"] is None
      and "rolled back" in blk["note"] and cr_ == {})

blk, cr_ = gas_run.oneline_envelope(
    _oc({"gate_ok": True, "layout_failed": False, "laid_out": False},
        {"rolled_back": []}), GATE, True)
check("env draw off", blk["draw"] is False
      and blk["note"].startswith("draw is off") and blk["drawn"] is False)
blk, cr_ = gas_run.oneline_envelope(
    _oc({"gate_ok": True, "layout_failed": False, "laid_out": False}),
    GATE, False)
check("env draw off plan only says draw off",
      blk["note"].startswith("draw is off"))

blk, cr_ = gas_run.oneline_envelope({"status": "refused"}, DRAW, True)
check("env no oneline key", blk["gate_ok"] is None
      and blk["laid_out"] is False and blk["layout_failed"] is False
      and blk["drawn"] is False and cr_ == {})
blk, cr_ = gas_run.oneline_envelope(_oc(None, None), {}, True)
check("env empty one", blk["draw"] is False and blk["gate_ok"] is None
      and blk["is_tie_in"] is False)
check("env dumps", isinstance(json.dumps(headless.result(
    "size_gas", "ok", data={"oneline": blk}, created=cr_)), str))


# --- run_headless end to end with oneline (write=False) ------------------------------
# The walk and oneline_run.prepare are stand-ins; resolve_start, size_core's
# sizing and the envelope are the real code. Revit behaviour (the gate on a
# real model, the drawn view) is a live check.
_saved = sys.modules.copy()
from _test_prv_zones import _build, DOWN   # noqa: E402
# _test_prv_zones re-installs its own Revit stubs; keep this file's
for _k in ("Autodesk", "Autodesk.Revit", "Autodesk.Revit.DB", "pyrevit"):
    sys.modules[_k] = _saved[_k]

import oneline_gate   # noqa: E402

PREP_CALLS = []
PREP = {}


def _prep_result(ok=True, stop=None, layout_failed=False):
    return {"ok": ok, "stop": stop, "stop_kind": "error",
            "gate": {"ok": ok, "errors": [] if ok else [
                {"code": "open_pipe", "id": 102, "text": "Pipe 102 ends open."}],
                "warnings": [], "headline": "Fix the piping model"},
            "snap": {}, "sch": {"warnings": []}, "notes": [],
            "lay": {"prims": [], "log": []}, "breakdown": None,
            "layout_failed": layout_failed}


def _fake_prepare(graph, doc, table_id, result, **kw):
    PREP_CALLS.append(dict(kw, table_id=table_id))
    return PREP["result"]


class _GDoc(object):
    def GetElement(self, eid):
        return None


_orig = {
    "prepare": gas_run.oneline_run.prepare,
    "build": gas_run.pipe_graph.build_network,
    "get": gas_run.revit_helpers.get_element_by_id,
    "isnew": gas_run.revit_helpers.is_new_construction,
    "nominal": gas_run.sizing_engine.nominal_for_diameter,
}
# the resolve_start section replaced eid_int with int(); _build's stand-in
# elements carry an _Id
_orig["eid"] = gas_run.revit_helpers.eid_int
gas_run.revit_helpers.eid_int = lambda i: int(getattr(i, "Value", i))
gas_run.oneline_run.prepare = _fake_prepare
gas_run.sizing_engine.nominal_for_diameter = _REAL_NOMINAL
gas_run.revit_helpers.is_new_construction = lambda el, doc: True
START = {12: Elem(12), 23: Elem(23, pipe=True)}
gas_run.revit_helpers.get_element_by_id = lambda doc, i: START.get(i)
SET_G = {"table_id": DOWN, "pipe_material": None}


def _e2e(oneline, start_id=12, write=False, prep=None):
    del PREP_CALLS[:]
    PREP["result"] = prep or _prep_result()
    g = _build(with_prv=False)
    for e in g.edges.values():
        e.pipe = object()       # new construction pipe (is_new stubbed True)
    gas_run.pipe_graph.build_network = lambda el, doc, up=None: g
    return gas_run.run_headless(_GDoc(), start_id, settings=dict(SET_G),
                                write=write, oneline=oneline)


try:
    r = _e2e(None)
    check("e2e size only ok", r["status"] == "ok")
    check("e2e size only never calls prepare", PREP_CALLS == [])
    check("e2e size only has no oneline block", "oneline" not in r["data"]
          and r["created"] == {})

    r = _e2e(True)
    check("e2e oneline True ok", r["status"] == "ok" and r["errors"] == [])
    check("e2e prepare called once", len(PREP_CALLS) == 1)
    kw = PREP_CALLS[0] if PREP_CALLS else {}
    check("e2e prepare layout True", kw.get("layout") is True)
    check("e2e prepare tool is Gas Sizer",
          kw.get("tool") == oneline_gate.TOOL_GAS_SIZER)
    check("e2e prepare meter is not a tie in", kw.get("is_tie_in") is False
          and kw.get("breakdown") is False and kw.get("table_id") == DOWN)
    # mains 101, 102 and stubs 103, 104 are all new: all taken as written
    check("e2e prepare assume_written new pipes",
          kw.get("assume_written") == set([101, 102, 103, 104]))
    ol = r["data"].get("oneline") or {}
    check("e2e data oneline plan only", ol.get("gate_ok") is True
          and ol.get("laid_out") is True and ol.get("drawn") is False
          and (ol.get("note") or "").startswith("plan only"))
    check("e2e plan only wrote nothing", r["data"]["writes"] is None
          and r["created"] == {})
    check("e2e envelope dumps", isinstance(json.dumps(r), str))

    r = _e2e(False)
    kw = PREP_CALLS[0] if PREP_CALLS else {}
    check("e2e oneline False gate only", kw.get("layout") is False
          and kw.get("tool") == oneline_gate.TOOL_GAS_SIZER
          and r["data"]["oneline"]["laid_out"] is False
          and r["data"]["oneline"]["note"].startswith("draw is off"))

    r = _e2e({"draw": True, "breakdown": True})
    check("e2e breakdown forwarded", PREP_CALLS[0].get("breakdown") is True
          and r["data"]["oneline"]["breakdown"] is True)

    r = _e2e(True, start_id=23)
    check("e2e pipe start is a tie in", r["status"] == "ok"
          and PREP_CALLS[0].get("is_tie_in") is True
          and r["data"]["oneline"]["is_tie_in"] is True)

    stop = ("Fix the piping model, then run Gas Sizer again. Nothing was "
            "sized or drawn:\n- Pipe 102 ends open.")
    r = _e2e(True, write=True, prep=_prep_result(ok=False, stop=stop))
    check("e2e gate stop refused before any write",
          r["status"] == "refused" and r["errors"] == [stop]
          and r["data"]["writes"] is None)
    check("e2e gate stop block", r["data"]["oneline"]["gate_ok"] is False
          and r["data"]["oneline"]["drawn"] is False
          and r["created"] == {})

    # the layout diagnostic dump reads a real schematic; stood in here
    _orig["diag"] = (gas_run.gas_console.layout_diagnostic,
                     gas_run.gas_console.layout_diagnostic_text)
    gas_run.gas_console.layout_diagnostic = lambda sch, lay: "DIAG"
    gas_run.gas_console.layout_diagnostic_text = lambda sch, lay: "DIAG"
    r = _e2e(True, prep=_prep_result(layout_failed=True))
    check("e2e layout failed reported", r["status"] == "ok"
          and r["data"]["oneline"]["layout_failed"] is True
          and r["data"]["oneline"]["laid_out"] is False)
finally:
    gas_run.oneline_run.prepare = _orig["prepare"]
    gas_run.pipe_graph.build_network = _orig["build"]
    gas_run.revit_helpers.get_element_by_id = _orig["get"]
    gas_run.revit_helpers.is_new_construction = _orig["isnew"]
    gas_run.sizing_engine.nominal_for_diameter = _orig["nominal"]
    gas_run.revit_helpers.eid_int = _orig["eid"]
    if "diag" in _orig:
        (gas_run.gas_console.layout_diagnostic,
         gas_run.gas_console.layout_diagnostic_text) = _orig["diag"]


# --- run_headless wiring of a drawn or failed One-Line (size_core stood in) ------
# The write and draw themselves are covered by _test_gas_sizer_flow; this
# checks what run_headless makes of size_core's outcome.
CORE = {}


def _fake_core(doc, settings, element, upstream, existing, output, prompter,
               write=True, oneline=None, **kw):
    CORE["oneline"] = oneline
    CORE["write"] = write
    return CORE["outcome"]


def _core_outcome(after, view=None):
    return {"status": "ok", "stop": None, "graph": None, "result": None,
            "existing_check": None, "warnings": {}, "view": view,
            "view_name": after.get("name") if view is not None else None,
            "oneline": dict(LAID),
            "writes": {"rolled_back": [], "transaction_errors": [],
                       "after": after}}


_orig_core = gas_run.size_core
_orig_get = gas_run.revit_helpers.get_element_by_id
gas_run.size_core = _fake_core
gas_run.revit_helpers.get_element_by_id = lambda doc, i: START.get(i)
try:
    view = _View()
    CORE["outcome"] = _core_outcome(
        {"name": "Gas Piping One-Line - 3",
         "drawn": {"view": view, "draw_errors": []}}, view)
    r = gas_run.run_headless(None, 23, settings=dict(SET_G), write=True,
                             oneline=True)
    check("wired oneline passed to size_core with is_tie_in",
          CORE["oneline"] == {"draw": True, "breakdown": False,
                              "is_tie_in": True} and CORE["write"] is True)
    check("wired drawn created block", r["status"] == "ok"
          and r["created"] == {"oneline_view_name": "Gas Piping One-Line - 3",
                               "oneline_view_id": 4401}
          and r["data"]["oneline"]["drawn"] is True and r["errors"] == [])
    check("wired drawn keeps the raw draw result out of data",
          "after" not in (r["data"]["writes"] or {})
          and "view_name" not in r["data"]["oneline"]
          and CORE["outcome"]["writes"]["after"] is not None)

    CORE["outcome"] = _core_outcome(
        {"name": "Gas Piping One-Line - 4", "error": "symbol family missing"})
    r = gas_run.run_headless(None, 12, settings=dict(SET_G), write=True,
                             oneline={"draw": True})
    check("wired meter start is not a tie in",
          CORE["oneline"]["is_tie_in"] is False)
    check("wired drawing error in errors", r["status"] == "ok"
          and r["errors"] == ["One-Line not drawn: symbol family missing"]
          and r["created"] == {} and r["data"]["oneline"]["drawn"] is False)

    CORE["outcome"] = _core_outcome({})
    r = gas_run.run_headless(None, 12, settings=dict(SET_G), write=True)
    check("wired size only passes oneline None", CORE["oneline"] is None
          and "oneline" not in r["data"] and r["created"] == {})
finally:
    gas_run.size_core = _orig_core
    gas_run.revit_helpers.get_element_by_id = _orig_get

print("{} checks, {} failed".format(COUNT[0], len(FAILS)))
sys.exit(1 if FAILS else 0)
