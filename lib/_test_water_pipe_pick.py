# -*- coding: ascii -*-
"""A pipe picked near the connection to existing is followed to the
connection (tie_in.find_connection, check_water_start; Colin, 2026-12-23).

Plain CPython with the revit_helpers model reads replaced by fakes. Laid out
like water test bench 5: existing main with tee T0, new main, reconnected
existing fixture branches.

Run:  python _test_water_pipe_pick.py
"""

import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from _test_prv_zones import _install_revit_stubs   # noqa: E402,F401

import revit_helpers       # noqa: E402
import shared_params       # noqa: E402
import tie_in              # noqa: E402

NEW, OLD = 2, 1
COLD = shared_params.SYSTEM_DOMESTIC_COLD_WATER
OPEN = None


class _Id(object):
    def __init__(self, v):
        self.Value = v


class _Named(object):
    def __init__(self, name):
        self.Name = name


class _El(object):
    def __init__(self, eid, phase, kind):
        self.Id = _Id(eid)
        self.phase, self.kind, self.conns = phase, kind, []
        self.Category = _Named("Pipe Fittings")


class PipePick(unittest.TestCase):
    NAMES = ("is_pipe", "is_transition", "eid_int", "piping_connectors",
             "get_connectors", "get_element_by_id", "get_created_phase_id",
             "get_last_phase_id", "get_parameter_value",
             "get_element_family_name",
             "has_instance_or_type_parameter", "_log_entry")

    def setUp(self):
        rh = revit_helpers
        self._saved = dict((n, getattr(rh, n)) for n in self.NAMES)
        m = self.m = {}
        rh.is_pipe = lambda e: e.kind == "pipe"
        rh.is_transition = lambda e: e.kind == "reducer"
        rh.eid_int = lambda i: i.Value
        rh.get_connectors = lambda e: e.conns
        rh.piping_connectors = lambda conns, nid=None: conns
        rh.get_element_by_id = lambda doc, i: m.get(i)
        rh.get_created_phase_id = lambda e: e.phase
        rh.get_last_phase_id = lambda doc: NEW
        rh.get_parameter_value = lambda e, n: (
            e.kind == "fixture" and n == shared_params.PARAM_IS_WATER_FIXTURE)
        rh.has_instance_or_type_parameter = lambda e, n: False
        rh.get_element_family_name = lambda e: e.kind
        rh._log_entry = lambda *a: None

    def tearDown(self):
        for n, f in self._saved.items():
            setattr(revit_helpers, n, f)

    def build(self, parts, joints, system=COLD):
        """parts {id: (phase, kind)}, joints [(a, b or OPEN)]."""
        for eid, (phase, kind) in parts.items():
            self.m[eid] = _El(eid, phase, kind)
        for a, b in joints:
            for x, y in ((a, b), (b, a)):
                if x is not OPEN:
                    conns = self.m[x].conns
                    conns.append({"connector_index": len(conns),
                                  "connector_id": len(conns),
                                  "is_connected": y is not OPEN,
                                  "connected_element_id": y,
                                  "system_type": system, "origin_xyz": None})

    def bench5(self):
        self.build(
            {1: (OLD, "cap"), 2: (OLD, "pipe"), 3: (OLD, "tee"),    # T0 is 3
             4: (OLD, "pipe"), 5: (OLD, "cap"),
             10: (NEW, "pipe"), 11: (OLD, "valve"), 12: (NEW, "pipe"),
             13: (NEW, "tee"), 14: (NEW, "pipe"), 15: (NEW, "fixture"),
             20: (OLD, "pipe"), 21: (OLD, "elbow"), 22: (OLD, "pipe"),
             23: (OLD, "fixture"),
             # an existing restroom on its own existing tee
             30: (OLD, "tee"), 31: (OLD, "pipe"), 32: (OLD, "fixture"),
             33: (OLD, "pipe")},
            [(1, 2), (2, 3), (3, 4), (4, 30), (30, 33), (33, 5), (30, 31),
             (31, 32), (3, 10), (10, 11), (11, 12), (12, 13), (13, 14),
             (14, 15), (13, 20), (20, 21), (21, 22), (22, 23)])

    def start(self, eid):
        r = tie_in.check_water_start(self.m[eid], None)
        return r["element"].Id.Value if r["ok"] else r["message"]

    def test_every_pipe_on_the_bench_leads_to_the_tee(self):
        self.bench5()
        for eid in (2, 4, 33, 31, 10, 12, 14, 20, 22):
            self.assertEqual(self.start(eid), 3, eid)

    def test_a_pipe_pick_starts_exactly_as_the_tee_pick(self):
        self.bench5()
        tee = tie_in.check_water_start(self.m[3], None)["upstream"]
        self.assertEqual(
            tie_in.check_water_start(self.m[14], None)["upstream"], tee)
        self.assertTrue(tee["tee"])

    def test_new_tee_revit_put_on_the_existing_main(self):
        self.bench5()
        self.m[3].phase = NEW
        for eid in (2, 14, 22):
            self.assertEqual(self.start(eid), 3, eid)

    def test_new_piping_joined_end_to_end(self):
        self.build({1: (OLD, "pipe"), 2: (NEW, "reducer"), 3: (NEW, "pipe"),
                    4: (NEW, "elbow"), 5: (NEW, "pipe"), 6: (OLD, "pipe"),
                    7: (OLD, "fixture")},
                   [(OPEN, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, 6), (6, 7)])
        for eid in (1, 3, 5, 6):
            self.assertEqual(self.start(eid), 3, eid)

    def test_new_tee_that_only_feeds_existing_fixtures_is_not_it(self):
        self.bench5()
        # 14 now ends at a tee with two reconnected existing fixtures
        self.m[14].conns[1]["connected_element_id"] = 40
        self.build({40: (NEW, "tee"), 41: (OLD, "pipe"), 42: (OLD, "fixture"),
                    43: (OLD, "pipe"), 44: (OLD, "fixture")},
                   [(40, 41), (41, 42), (40, 43), (43, 44)])
        self.m[40].conns.append(dict(self.m[40].conns[0], connector_index=2,
                                     connected_element_id=14))
        self.assertEqual(self.start(14), 3)
        self.assertEqual(self.start(41), 3)

    def test_new_reducer_revit_put_between_existing_piping(self):
        # Bench 5 tee 4229327: the restroom branch is all existing, but its
        # reducer came in as New Construction.
        self.bench5()
        self.m[31].conns[0]["connected_element_id"] = 34
        self.m[30].conns[2]["connected_element_id"] = 34
        self.build({34: (NEW, "reducer")}, [])
        self.m[34].conns = [dict(self.m[31].conns[0], connector_index=i,
                                 connected_element_id=n)
                            for i, n in enumerate((30, 31))]
        for eid in (2, 4, 33, 31, 14):
            self.assertEqual(self.start(eid), 3, eid)

    def test_return_tied_into_a_heater_feed_is_not_it(self):
        # Bench 6 tee 4266228: the one new thing on it is the hot return.
        self.bench5()
        self.m[31].conns[1]["connected_element_id"] = 50
        self.build({50: (OLD, "tee"), 51: (NEW, "pipe"), 52: (OLD, "pipe"),
                    53: (OLD, "cap")}, [(50, 52), (52, 53)])
        for other in (31, 51):
            self.m[50].conns.append(
                dict(self.m[50].conns[0], connector_index=other,
                     connected_element_id=other))
        self.build({}, [(51, OPEN)],
                   system=shared_params.SYSTEM_DOMESTIC_HOT_WATER)
        for eid in (2, 31, 52, 14):
            self.assertEqual(self.start(eid), 3, eid)

    def new_main(self, device):
        # Bench 6C: service stub, RPZ, Revit's new reducer, new main.
        self.build({1: (OLD, "pipe"), 2: (OLD, device), 3: (NEW, "reducer"),
                    4: (NEW, "pipe"), 5: (NEW, "elbow"), 6: (NEW, "pipe"),
                    7: (NEW, "fixture")},
                   [(OPEN, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, 6), (6, 7)])

    def test_new_main_on_a_modeled_rpz_asks_for_the_rpz(self):
        self.new_main("RPZ 1-INCH")
        for eid in (1, 4, 6):
            self.assertIn("choose RPZ", self.start(eid), eid)

    def test_new_main_on_an_existing_valve_through_a_reducer(self):
        self.new_main("valve")
        for eid in (1, 4, 6):
            self.assertEqual(self.start(eid), 4, eid)

    def test_existing_run_fed_by_the_new_main_is_walked_through(self):
        # Bench 6C: a new branch off an existing run off the new main.
        self.bench5()
        self.m[21].conns.append(dict(self.m[21].conns[0], connector_index=2,
                                     connected_element_id=60))
        self.build({60: (NEW, "pipe"), 61: (NEW, "fixture")},
                   [(21, 60), (60, 61)])
        self.m[21].conns.pop()
        self.assertEqual(self.start(60), 3)

    def two_branches(self):
        self.build({1: (OLD, "pipe"), 2: (OLD, "tee"), 3: (OLD, "pipe"),
                    4: (OLD, "tee"), 5: (OLD, "pipe"), 6: (NEW, "pipe"),
                    7: (NEW, "fixture"), 8: (NEW, "pipe"),
                    9: (NEW, "fixture")},
                   [(OPEN, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, OPEN),
                    (2, 6), (6, 7), (4, 8), (8, 9)])

    def test_two_new_branches_on_one_main(self):
        self.two_branches()
        self.assertEqual((self.start(6), self.start(8)), (2, 4))
        self.assertIn("2, 4", self.start(3))         # between them: refused

    def test_unmodeled_main_starts_at_the_open_end(self):
        self.build({1: (NEW, "pipe"), 2: (NEW, "elbow"), 3: (NEW, "pipe"),
                    4: (NEW, "fixture")},
                   [(OPEN, 1), (1, 2), (2, 3), (3, 4)])
        self.assertEqual(self.start(1), 1)
        self.assertIn("No connection", self.start(3))

    def test_all_existing_is_refused(self):
        self.build({1: (OLD, "pipe"), 2: (OLD, "fixture")},
                   [(OPEN, 1), (1, 2)])
        self.assertIn("No connection", self.start(1))

    def test_hot_pipe_is_refused(self):
        self.build({1: (NEW, "pipe")}, [(OPEN, 1), (1, OPEN)],
                   system=shared_params.SYSTEM_DOMESTIC_HOT_WATER)
        self.assertIn("not on Domestic Cold Water", self.start(1))

    def test_other_fittings_are_refused(self):
        self.bench5()
        self.assertIn("not a cold water pipe or tee", self.start(21))


if __name__ == "__main__":
    unittest.main()
