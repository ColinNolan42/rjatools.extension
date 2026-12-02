"""oneline_run (Gas Sizer plan step 8, 2026-12-02), plain CPython.

prepare() on the captured G3C snapshot (the snapshot read is replaced by
the fixture), the gate stop, layout=False, the TOTAL FLOW line, and
oneline_snapshot.assume_sizes_written (Gas Sizer prepares the diagram
before it writes the sizes). draw() needs Revit and is a live check.

Run: python _test_oneline_run.py
"""
import copy
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import _test_prv_zones     # noqa: E402,F401  (installs the Revit stubs)
import oneline_run         # noqa: E402
import oneline_snapshot    # noqa: E402


def _load(name):
    f = open(os.path.join(HERE, "_fixtures", name))
    try:
        return json.load(f)
    finally:
        f.close()


G3C = _load("oneline_g3c.json")


class _Patched(object):
    """oneline_snapshot.snapshot returns a copy of the given snap."""

    def __init__(self, snap):
        self.snap = snap
        self.calls = []

    def __enter__(self):
        self.saved = oneline_snapshot.snapshot

        def fake(graph, doc, table_id, sizing_result=None,
                 downstream_table_id=None, assume_written=False):
            self.calls.append(assume_written)
            return copy.deepcopy(self.snap)

        oneline_snapshot.snapshot = fake
        return self

    def __exit__(self, *a):
        oneline_snapshot.snapshot = self.saved


class TestPrepare(unittest.TestCase):

    def _prepare(self, snap=G3C, **kw):
        with _Patched(snap) as p:
            out = oneline_run.prepare(None, None, snap["table_id"], None,
                                      heat_content_btu_per_cf=840.0, **kw)
        return out, p

    def test_g3c_is_ready_to_draw(self):
        out, _p = self._prepare()
        self.assertTrue(out["ok"], out["stop"])
        self.assertIsNone(out["stop"])
        self.assertFalse(out["layout_failed"])
        self.assertTrue(out["lay"]["prims"])

    def test_total_flow_in_the_notes(self):
        out, _p = self._prepare()
        flow = [n for n in out["notes"] if n.startswith("TOTAL FLOW")]
        self.assertEqual(flow, ["TOTAL FLOW: 2160 CFH (1814 MBH x 1000 / "
                                "840 BTU/CF HEAT CONTENT)"])

    def test_assume_written_is_passed_to_the_snapshot(self):
        _out, p = self._prepare(assume_written=True)
        self.assertEqual(p.calls, [True])

    def test_layout_false_stops_after_the_gate(self):
        out, _p = self._prepare(layout=False)
        self.assertTrue(out["ok"])
        self.assertIsNone(out["lay"])
        self.assertIsNotNone(out["gate"])

    def test_breakdown_only_when_asked(self):
        out, _p = self._prepare()
        self.assertIsNone(out["breakdown"])
        out, _p = self._prepare(breakdown=True)
        self.assertIsNotNone(out["breakdown"])

    def test_gate_failure_stops_with_nothing_laid_out(self):
        snap = copy.deepcopy(G3C)
        e = sorted(snap["edges"].values(), key=lambda x: x["id"])[0]
        e["size"] = "2"
        e["diameter_in"] = 2.0          # drawn smaller than required "3"
        out, _p = self._prepare(snap)
        self.assertFalse(out["ok"])
        self.assertIsNone(out["lay"])
        self.assertIn("The One-Line was not drawn", out["stop"])
        self.assertIn("requires 3", out["stop"])

    def test_gas_sizer_words(self):
        # Gas Sizer runs the gate before it writes: the refusal says nothing
        # was sized or drawn and to rerun Gas Sizer, never Size Gas
        import gas_console
        import oneline_gate
        snap = copy.deepcopy(G3C)
        e = sorted(snap["edges"].values(), key=lambda x: x["id"])[0]
        e["to"] = None                   # an open end: a model problem
        out, _p = self._prepare(snap, tool=oneline_gate.TOOL_GAS_SIZER)
        self.assertFalse(out["ok"])
        self.assertTrue(out["stop"].startswith(
            "Fix the piping model, then run Gas Sizer again. Nothing was "
            "sized or drawn:"), out["stop"])
        for text in (out["stop"], gas_console.gate_md(out["gate"])):
            self.assertNotIn("Size Gas", text)
            self.assertNotIn("The One-Line was not drawn", text)
        ok, _p = self._prepare(tool=oneline_gate.TOOL_GAS_SIZER, layout=False)
        self.assertEqual(gas_console.gate_md(ok["gate"]),
                         "**System Check:** complete system.")

    def test_layout_failure_words(self):
        import oneline_layout
        self.assertIn("Nothing was sized or drawn.",
                      oneline_layout.failure_message(
                          [], not_done="Nothing was sized or drawn"))
        self.assertIn("Nothing was drawn.",
                      oneline_layout.failure_message([]))


class TestAssumeWritten(unittest.TestCase):

    def test_new_pipe_takes_the_required_size(self):
        edges = {"1": {"required_size": "3", "size": "2",
                       "diameter_in": 2.0, "is_new": True},
                 "2": {"required_size": "1", "size": "2",
                       "diameter_in": 2.0, "is_new": False},
                 "3": {"required_size": None, "size": "2",
                       "diameter_in": 2.0, "is_new": True}}
        oneline_snapshot.assume_sizes_written(edges)
        self.assertEqual((edges["1"]["size"], edges["1"]["diameter_in"]),
                         ("3", 3.0))
        # existing keeps its modeled size; unsized is left as drawn
        self.assertEqual(edges["2"]["size"], "2")
        self.assertEqual(edges["3"]["size"], "2")

    def test_ids_limit_it_to_the_pipes_written(self):
        # a new stub to an existing appliance is audited, never written
        edges = {"1": {"id": 1, "required_size": "3", "size": "2",
                       "diameter_in": 2.0, "is_new": True},
                 "4": {"id": 4, "required_size": "1", "size": "3/4",
                       "diameter_in": 0.75, "is_new": True}}
        oneline_snapshot.assume_sizes_written(edges, {1})
        self.assertEqual(edges["1"]["size"], "3")
        self.assertEqual((edges["4"]["size"], edges["4"]["diameter_in"]),
                         ("3/4", 0.75))


if __name__ == "__main__":
    unittest.main()
