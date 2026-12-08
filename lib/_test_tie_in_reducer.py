# -*- coding: ascii -*-
"""Regression tests for a tie in resized twice (Colin, 2026-12-07, G17-B).

The first Gas Sizer run took the first new pipe from 1 in. to 3/4 in. and
Revit swapped the Existing coupling at the existing stub for a New
Construction transition. The rerun found new construction on both ends of
the pick and refused it. A new reducer whose other side is existing phase
piping is now the existing side (tie_in._is_reducer_on_existing), like a new
tee on the existing main (n=27).

Plain CPython with the Revit assemblies stubbed and the revit_helpers model
reads replaced by fakes. Nothing here proves behavior inside Revit; the live
check is the G17-B pick 3644473 after the first run.

Run:  python _test_tie_in_reducer.py
"""

import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from _test_prv_zones import _install_revit_stubs   # noqa: E402,F401

import revit_helpers       # noqa: E402
import tie_in              # noqa: E402

NEW, EXISTING = 2, 1


class _Id(object):
    def __init__(self, v):
        self.Value = v


class _El(object):
    def __init__(self, eid, phase, pipe=False, transition=False, conns=None):
        self.Id = _Id(eid)
        self.phase = phase
        self.pipe = pipe
        self.transition = transition
        self.conns = conns or []


def _conn(other):
    return {"connected_element_id": other, "is_connected": other is not None}


class ReducerOnExisting(unittest.TestCase):
    NAMES = ("is_pipe", "is_transition", "eid_int", "piping_connectors",
             "get_connectors", "get_element_by_id", "get_created_phase_id",
             "_log_entry")

    def setUp(self):
        self._saved = dict((n, getattr(revit_helpers, n)) for n in self.NAMES)
        self.model = {}
        m = self.model
        revit_helpers.is_pipe = lambda e: e.pipe
        revit_helpers.is_transition = lambda e: e.transition
        revit_helpers.eid_int = lambda i: i.Value
        revit_helpers.get_connectors = lambda e: e.conns
        revit_helpers.piping_connectors = lambda conns, nid: conns
        revit_helpers.get_element_by_id = lambda doc, i: m.get(i)
        revit_helpers.get_created_phase_id = lambda e: e.phase
        revit_helpers._log_entry = lambda *a: None

    def tearDown(self):
        for n, f in self._saved.items():
            setattr(revit_helpers, n, f)

    def _add(self, el):
        self.model[el.Id.Value] = el
        return el

    def _case(self, other_phase=EXISTING, other_open=False, reducer_phase=NEW,
              transition=True, n_conns=2):
        pipe = self._add(_El(10, NEW, pipe=True))
        if not other_open:
            self._add(_El(30, other_phase, pipe=True))
        conns = [_conn(10), _conn(None if other_open else 30)]
        if n_conns == 3:
            conns.append(_conn(None))
        red = self._add(_El(20, reducer_phase, transition=transition,
                            conns=conns))
        return tie_in._is_reducer_on_existing(red, pipe, NEW, None)

    def test_new_reducer_on_existing_pipe_is_the_existing_side(self):
        self.assertTrue(self._case())

    def test_reducer_between_new_pipes_is_not(self):
        self.assertFalse(self._case(other_phase=NEW))

    def test_reducer_with_open_other_side_is_not(self):
        self.assertFalse(self._case(other_open=True))

    def test_a_fitting_that_is_not_a_transition_is_not(self):
        self.assertFalse(self._case(transition=False))

    def test_three_connector_fitting_is_not(self):
        self.assertFalse(self._case(n_conns=3))

    def test_unreadable_pipe_phase_is_not(self):
        pipe = self._add(_El(10, NEW, pipe=True))
        red = self._add(_El(20, NEW, transition=True,
                            conns=[_conn(10), _conn(30)]))
        self._add(_El(30, EXISTING, pipe=True))
        self.assertFalse(tie_in._is_reducer_on_existing(red, pipe, None, None))

    def test_pick_upstream_end_accepts_it_with_its_reason(self):
        res = tie_in.pick_upstream_end(
            [{"connector_index": 0, "kind": tie_in.END_REDUCER_ON_EXISTING},
             {"connector_index": 1, "kind": tie_in.END_NEW}])
        self.assertEqual(res["status"], "ok")
        self.assertEqual(res["connector_index"], 0)
        self.assertIn("new reducer whose other side is existing",
                      res["reason"])


if __name__ == "__main__":
    unittest.main()
