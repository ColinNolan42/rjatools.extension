"""Gas Sizer run (gas_run.size_core with oneline=..., 2026-12-02), plain
CPython. The walk and the One-Line pieces are replaced by stand-ins; the
sizing and the write steps are the real ones under the Transaction stubs.

Covers: the gate stops an incomplete system before any write (ticked or
not); the diagram is laid out before the writes and drawn inside the same
group (one undo); a pipe Revit rolls back means no diagram; a drawing that
fails keeps the sizes; Size Gas (oneline=None) never calls the One-Line.
Revit behaviour (the group, the drafting view) is a live check.

Run: python _test_gas_sizer_flow.py
"""
import os
import sys
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import _test_gas_sizing_review as R    # noqa: E402  (stubs, _Tx, _Group)
import _test_prv_zones as Z            # noqa: E402

import gas_run         # noqa: E402
import oneline_gate    # noqa: E402
import oneline_run     # noqa: E402
import pipe_graph      # noqa: E402
import revit_helpers   # noqa: E402


class _Out(object):
    def __init__(self):
        self.md = []

    def print_md(self, text):
        self.md.append(text)

    def print_html(self, html):
        pass


class _Yes(object):
    def confirm(self, qid, text, title="", suggested="continue"):
        return True

    def notify(self, text, title="", **kw):
        pass


SETTINGS = {"table_id": Z.DOWN, "pipe_material": None,
            "heat_content_btu_per_cf": 840.0,
            "propane_heat_content_btu_per_cf": None,
            "downstream_table_id": None, "existing": None}


def _prepared(ok=True, stop=None, layout_failed=False):
    return {"ok": ok, "stop": stop, "stop_kind": "error",
            "gate": {"ok": ok, "errors": [], "warnings": [],
                     "headline": "Fix the piping model"},
            "snap": {}, "sch": {"warnings": []}, "notes": [],
            "lay": {"prims": [], "log": []}, "breakdown": None,
            "layout_failed": layout_failed}


class FlowBase(unittest.TestCase):

    def setUp(self):
        self.tx = R._TransactionStubs().__enter__()
        self.graph = R._with_pipes(Z._build(with_prv=False))
        self.calls = {"prepare": [], "draw": [], "report": []}
        self.prepare_result = _prepared()
        self.draw_error = None
        self.patches = [
            mock.patch.object(pipe_graph, "build_network",
                              lambda el, doc, up=None: self.graph),
            mock.patch.object(revit_helpers, "is_new_construction",
                              lambda el, doc: True),
            mock.patch.object(revit_helpers, "set_pipe_diameter",
                              lambda pipe, inches: (True, "RBS")),
            mock.patch.object(revit_helpers, "set_fitting_size",
                              lambda el, inches, piping_only=False:
                              (True, "Nominal Radius")),
            mock.patch.object(revit_helpers, "is_transition",
                              lambda el: False),
            mock.patch.object(oneline_run, "prepare", self._prepare),
            mock.patch.object(oneline_run, "draw", self._draw),
            mock.patch.object(oneline_run, "report", self._report),
            mock.patch.object(oneline_run, "view_name",
                              lambda: "Gas Piping One-Line - test"),
        ]
        for p in self.patches:
            p.start()

    def tearDown(self):
        for p in self.patches:
            p.stop()
        self.tx.__exit__(None, None, None)

    def _prepare(self, graph, doc, table_id, result, **kw):
        self.calls["prepare"].append(kw)
        return self.prepare_result

    def _draw(self, doc, prepared, name, logger=None):
        # drawn inside the sizes' group: the group is open now
        self.calls["draw"].append(list(R._Group.log))
        if self.draw_error:
            raise RuntimeError(self.draw_error)
        return {"view": "VIEW", "sym_rows": [], "counts": {},
                "draw_errors": []}

    def _report(self, emit, prepared, drawn, name, extra=()):
        self.calls["report"].append(list(extra))

    def _run(self, oneline):
        return gas_run.size_core(R._Doc(), dict(SETTINGS), object(), None,
                                 None, _Out(), _Yes(), write=True,
                                 oneline=oneline)


class TestGasSizerFlow(FlowBase):

    def test_incomplete_piping_stops_before_any_write(self):
        self.prepare_result = _prepared(
            ok=False, stop="Fix the piping model, then run Gas Sizer again. "
                           "Nothing was sized or drawn:\n- Pipe 102 ends "
                           "open.")
        for draw in (True, False):
            R._Tx.made = []
            out = self._run({"draw": draw, "breakdown": False,
                             "is_tie_in": False})
            self.assertEqual(out["status"], "refused")
            # the gate's own Gas Sizer words, passed through unchanged
            self.assertEqual(out["stop"], self.prepare_result["stop"])
            self.assertEqual(self.calls["prepare"][-1]["tool"],
                             oneline_gate.TOOL_GAS_SIZER)
            self.assertEqual(out["stop_title"],
                             "Gas Sizer - Piping Not Complete")
            self.assertIsNone(out["writes"])
            self.assertEqual(R._Tx.made, [])        # nothing written
        # unticked: the gate runs without the layout
        self.assertFalse(self.calls["prepare"][-1]["layout"])
        self.assertTrue(self.calls["prepare"][-1]["assume_written"])

    def test_diagram_drawn_inside_the_same_undo(self):
        out = self._run({"draw": True, "breakdown": True,
                         "is_tie_in": False})
        self.assertEqual(out["status"], "ok")
        self.assertEqual(len(self.calls["draw"]), 1)
        # the group was started and not yet closed when the diagram drew
        self.assertEqual(self.calls["draw"][0],
                         [("start", "RJA Tools - Gas Sizer"),
                          ("start", "RJA Tools - Gas One-Line Diagram")])
        self.assertEqual(R._Group.log[-1],
                         ("assimilate", "RJA Tools - Gas Sizer"))
        self.assertEqual(out["view"], "VIEW")
        self.assertEqual(out["view_name"], "Gas Piping One-Line - test")
        self.assertEqual(self.calls["report"], [[]])
        self.assertTrue(self.calls["prepare"][0]["breakdown"])
        self.assertTrue(self.calls["prepare"][0]["layout"])

    def test_unticked_draws_nothing(self):
        out = self._run({"draw": False, "breakdown": False,
                         "is_tie_in": False})
        self.assertEqual(out["status"], "ok")
        self.assertEqual(self.calls["draw"], [])
        self.assertIsNone(out["view"])

    def test_pipe_rolled_back_no_diagram(self):
        R._Tx.statuses = {"Gas pipe 101": R._TxStatus.RolledBack}
        out = self._run({"draw": True, "breakdown": False,
                         "is_tie_in": False})
        self.assertEqual(self.calls["draw"], [])
        self.assertEqual(R._Group.log[-1],
                         ("rollback", "RJA Tools - Gas Sizer"))
        self.assertIsNone(out["view"])

    def test_failed_drawing_keeps_the_sizes(self):
        self.draw_error = "symbol family not loaded"
        out = self._run({"draw": True, "breakdown": False,
                         "is_tie_in": False})
        self.assertEqual(R._Group.log[-1],
                         ("assimilate", "RJA Tools - Gas Sizer"))
        # only the drawing's own group is rolled back; the sizes stay
        self.assertIn(("rollback", "RJA Tools - Gas One-Line Diagram"),
                      R._Group.log)
        self.assertEqual(out["writes"]["pipes_sized"], 2)
        self.assertIsNone(out["view"])
        self.assertEqual(self.calls["report"], [])

    def test_not_resized_note(self):
        R._Tx.statuses = {"Gas fitting 2": R._TxStatus.RolledBack}
        self._run({"draw": True, "breakdown": False, "is_tie_in": False})
        self.assertEqual(self.calls["report"],
                         [["1 element(s) were not resized. The diagram "
                           "shows the sizes Gas Sizer requires."]])

    def test_size_gas_never_calls_the_one_line(self):
        out = self._run(None)
        self.assertEqual(out["status"], "ok")
        self.assertEqual(self.calls["prepare"], [])
        self.assertEqual(self.calls["draw"], [])


class TestNotResizedCount(unittest.TestCase):

    def test_count(self):
        w = {"pipe_failures": ["Pipe 1: x"], "stub_failures": 2,
             "fittings": {"failure_rows": [{"id": 3}]}}
        self.assertEqual(gas_run.not_resized_count(w), 4)
        self.assertEqual(gas_run.not_resized_count(None), 0)


if __name__ == "__main__":
    unittest.main()
