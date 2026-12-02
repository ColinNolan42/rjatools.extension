"""Gas fixture rule (Colin, 2026-12-02), plain CPython.

An element carrying GAS_LOAD_MBH is a gas fixture, cap or appliance alike;
IS_GAS_FIXTURE is retired. A fixture at 0 MBH, with an unreadable or blank
load, or with no FIXTURE_NAME is a data error, and Size Gas stops before
sizing with every one listed by id (pipe_graph.fixture_stop_message). An
existing appliance (existing phase or the (E) name prefix) at 0 MBH reads
"Existing gas fixture has no load".

Run: python _test_gas_fixture_rule.py
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _test_gas_traversal import _Elem, _c, _Model   # installs the stubs

import pipe_graph      # noqa: E402


class TestGasEndKind(unittest.TestCase):

    def k(self, *a, **kw):
        return pipe_graph.gas_end_kind(*a, **kw)

    def test_load_and_name_is_a_fixture(self):
        self.assertEqual(self.k(64.8, True, "RTU-1"),
                         ("fixture", None, None, 64.8))

    def test_text_load_parses(self):
        self.assertEqual(self.k("120 MBH", None, "FRY-1")[0], "fixture")

    def test_no_parameter_is_not_a_fixture(self):
        self.assertEqual(self.k(None, None, None)[0], "none")
        self.assertEqual(self.k(None, None, "RTU-1")[0], "none")

    def test_blank_load_with_the_parameter_stops(self):
        kind, err, msg, load = self.k(None, None, "RTU-1",
                                      has_load_param=True)
        self.assertEqual((kind, err), ("bad", "zero_load"))
        self.assertIn("blank", msg)

    def test_zero_load_stops(self):
        kind, err, msg, load = self.k(0.0, True, "FRY-0")
        self.assertEqual((kind, err, load), ("bad", "zero_load", 0.0))
        self.assertEqual(msg, "GAS_LOAD_MBH is 0")

    def test_future_at_zero_stops(self):
        self.assertEqual(self.k(0.0, True, "FUTURE")[0], "bad")

    def test_future_with_load_is_a_fixture(self):
        self.assertEqual(self.k(120.0, True, "FUTURE")[0], "fixture")

    def test_no_name_stops_and_keeps_its_load(self):
        for name in (None, "", "  ", "UNNAMED", "unnamed"):
            kind, err, msg, load = self.k(90.0, True, name)
            self.assertEqual((kind, err, load), ("bad", "no_name", 90.0))
            self.assertIn("No FIXTURE_NAME", msg)

    def test_bad_loads(self):
        for raw in (True, "lots", -5.0):
            kind, err, _, load = self.k(raw, None, "X")
            self.assertEqual((kind, err, load), ("bad", "bad_load", 0.0))

    def test_units_double_is_bad(self):
        kind, err, msg, _ = self.k(645.8, False, "RTU-1")
        self.assertEqual((kind, err), ("bad", "bad_load"))
        self.assertIn("plain Number", msg)

    def test_existing_zero_load_wording(self):
        self.assertEqual(self.k(0.0, True, "WH-1", existing=True)[2],
                         pipe_graph.EXISTING_NO_LOAD)
        self.assertEqual(self.k(0.0, True, "(E) WH-1")[2],
                         "Existing gas fixture has no load")
        self.assertEqual(self.k(None, None, "(e)RTU-2",
                                has_load_param=True)[2],
                         pipe_graph.EXISTING_NO_LOAD)

    def test_existing_name(self):
        self.assertTrue(pipe_graph.is_existing_name("(E) RTU-1"))
        self.assertTrue(pipe_graph.is_existing_name(" (e)WH-1"))
        self.assertFalse(pipe_graph.is_existing_name("RTU-1 (E)"))
        self.assertFalse(pipe_graph.is_existing_name(None))


def _cap_model(caps):
    """meter 1 -> pipe 10 -> tee 2; one branch pipe (11, 12...) per cap,
    caps 3, 4, ... with the given params."""
    meter = _Elem(1, "FamilyInstance", [_c(0, 10, direction="Out")],
                  {"family": "Gas Meter"})
    branch_ids = [11 + i for i in range(len(caps))]
    tee_conns = [_c(0, 10)] + [_c(i + 1, b) for i, b in enumerate(branch_ids)]
    tee = _Elem(2, "FamilyInstance", tee_conns, {"family": "Tee"})
    els = [meter, _Elem(10, "Pipe", [_c(0, 1), _c(1, 2)]), tee]
    for i, params in enumerate(caps):
        cap_id = 3 + i
        els.append(_Elem(branch_ids[i], "Pipe", [_c(0, 2), _c(1, cap_id)]))
        els.append(_Elem(cap_id, "FamilyInstance", [_c(0, branch_ids[i])],
                         params))
    return els


class TestWalkUsesTheRule(unittest.TestCase):

    def _build(self, caps):
        with _Model(_cap_model(caps)) as m:
            return pipe_graph.build_network(m.elements[1], None)

    def test_cap_with_load_and_no_flag_is_a_fixture(self):
        g = self._build([{"GAS_LOAD_MBH": 120.0, "FIXTURE_NAME": "FRY-1"}])
        self.assertTrue(g.nodes[3].is_gas_fixture)
        self.assertEqual(g.data_errors, [])
        self.assertIsNone(pipe_graph.fixture_stop_message(g))

    def test_flag_without_load_is_not_a_fixture(self):
        g = self._build([{"IS_GAS_FIXTURE": True, "FIXTURE_NAME": "OLD"}])
        self.assertFalse(g.nodes[3].is_gas_fixture)
        self.assertEqual([n.element_id for n in
                          pipe_graph.non_fixture_ends(g)], [3])

    def test_every_bad_cap_is_listed(self):
        g = self._build([
            {"GAS_LOAD_MBH": 0.0, "FIXTURE_NAME": "FRY-0"},
            {"GAS_LOAD_MBH": 0.0, "FIXTURE_NAME": "FUTURE"},
            {"GAS_LOAD_MBH": 90.0},
            {"GAS_LOAD_MBH": 100.0, "FIXTURE_NAME": "RTU-1"},
        ])
        kinds = sorted((d["element_id"], d["kind"]) for d in g.data_errors)
        self.assertEqual(kinds, [(3, "zero_load"), (4, "zero_load"),
                                 (5, "no_name")])
        msg = pipe_graph.fixture_stop_message(g)
        self.assertIn("Gas sizing stopped", msg)
        self.assertIn("Nothing was sized or drawn", msg)
        for eid in ("3", "4", "5"):
            self.assertIn("  {}  ".format(eid), msg)
        self.assertNotIn("  6  ", msg)
        self.assertIn("UNNAMED: No FIXTURE_NAME (load 90 MBH)", msg)

    def test_unnamed_zero_load_says_both(self):
        # G8-5 (Colin, 2026-12-02): an unnamed 0 MBH cap names both faults
        g = self._build([{"GAS_LOAD_MBH": 0.0}])
        self.assertIn("  3  UNNAMED: no FIXTURE_NAME, GAS_LOAD_MBH is 0.",
                      pipe_graph.fixture_stop_message(g))

    def test_existing_prefix_zero_load(self):
        g = self._build([{"GAS_LOAD_MBH": 0.0, "FIXTURE_NAME": "(E) WH-1"}])
        self.assertEqual(g.data_errors[0]["message"],
                         "Existing gas fixture has no load")
        self.assertIn("(E) WH-1: Existing gas fixture has no load.",
                      pipe_graph.fixture_stop_message(g))


class _Declared(_Elem):
    """A stub that answers LookupParameter for the parameters it declares,
    with or without a value (a blank GAS_LOAD_MBH)."""

    def __init__(self, eid, kind, connectors, params=None, declared=()):
        _Elem.__init__(self, eid, kind, connectors, params)
        self.declared = set(declared) | set(self.params)

    def LookupParameter(self, name):
        return object() if name in self.declared else None


class TestReviewFixes(unittest.TestCase):
    """Code review of 416f016 (2026-12-02)."""

    def _walk(self, elements):
        with _Model(elements) as m:
            return pipe_graph.build_network(m.elements[1], None)

    def _meter_pipe(self, to_id):
        return [_Elem(1, "FamilyInstance", [_c(0, 10, direction="Out")],
                      {"family": "Gas Meter"}),
                _Elem(10, "Pipe", [_c(0, 1), _c(1, to_id)])]

    def test_blank_load_on_a_cap_stops(self):
        cap = _Declared(3, "FamilyInstance", [_c(0, 10)],
                        {"FIXTURE_NAME": "RTU-1"}, declared=["GAS_LOAD_MBH"])
        g = self._walk(self._meter_pipe(3) + [cap])
        self.assertTrue(g.nodes[3].is_gas_fixture)
        self.assertEqual(g.data_errors[0]["message"], "GAS_LOAD_MBH is blank")

    def test_blank_load_on_an_elbow_is_not_a_fixture(self):
        # a project parameter bound to pipe fittings: elbows stay fittings
        elbow = _Declared(3, "FamilyInstance", [_c(0, 10), _c(1, 11)],
                          {"family": "Elbow"}, declared=["GAS_LOAD_MBH"])
        pipe2 = _Elem(11, "Pipe", [_c(0, 3), _c(1, 4)])
        cap = _Elem(4, "FamilyInstance", [_c(0, 11)],
                    {"GAS_LOAD_MBH": 80.0, "FIXTURE_NAME": "RTU-1"})
        g = self._walk(self._meter_pipe(3) + [elbow, pipe2, cap])
        self.assertFalse(g.nodes[3].is_gas_fixture)
        self.assertTrue(g.nodes[4].is_gas_fixture)
        self.assertEqual(g.data_errors, [])

    def test_two_connector_appliance_with_load_is_a_terminal(self):
        # bench n20: an RTU with a gas and a condensate connector
        rtu = _Elem(3, "FamilyInstance",
                    [_c(0, 10), _c(1, 20, "Sanitary")],
                    {"GAS_LOAD_MBH": 80.0, "FIXTURE_NAME": "UH-X1"})
        drain = _Elem(20, "Pipe", [_c(0, 3, "Sanitary"), _c(1, None)])
        g = self._walk(self._meter_pipe(3) + [rtu, drain])
        self.assertTrue(g.nodes[3].is_gas_fixture)
        self.assertNotIn(20, g.edges)
        self.assertIsNone(pipe_graph.fixture_stop_message(g))

    def test_existing_phase_wording_on_a_meter_run(self):
        cap = _Elem(3, "FamilyInstance", [_c(0, 10)],
                    {"GAS_LOAD_MBH": 0.0, "FIXTURE_NAME": "WH-1",
                     "_existing": True})
        g = self._walk(self._meter_pipe(3) + [cap])
        self.assertEqual(g.data_errors[0]["message"],
                         pipe_graph.EXISTING_NO_LOAD)

    def test_new_construction_zero_load_wording(self):
        cap = _Elem(3, "FamilyInstance", [_c(0, 10)],
                    {"GAS_LOAD_MBH": 0.0, "FIXTURE_NAME": "WH-1"})
        g = self._walk(self._meter_pipe(3) + [cap])
        self.assertEqual(g.data_errors[0]["message"], "GAS_LOAD_MBH is 0")

    def test_name_that_is_not_text(self):
        self.assertEqual(pipe_graph.gas_end_kind(50.0, True, 101)[0],
                         "fixture")
        self.assertEqual(pipe_graph.gas_end_kind(0.0, True, 7)[2],
                         "GAS_LOAD_MBH is 0")
        self.assertFalse(pipe_graph.is_existing_name(True))

    def test_popup_is_capped(self):
        class G(object):
            data_errors = [{"element_id": i, "name": "C-{}".format(i),
                            "kind": "zero_load",
                            "message": "GAS_LOAD_MBH is 0"}
                           for i in range(30)]
        short = pipe_graph.fixture_stop_message(
            G(), limit=pipe_graph.STOP_ALERT_LINES)
        full = pipe_graph.fixture_stop_message(G())
        self.assertIn("... and 18 more, listed in the console.", short)
        self.assertIn("  29  C-29", full)
        self.assertNotIn("  29  C-29", short)


class TestTieInCap(unittest.TestCase):

    def test_gas_cap_with_load_is_not_a_plain_cap(self):
        import tie_in

        class _Cat(object):
            Name = "Pipe Fittings"

        class _Cap(object):
            Category = _Cat()

            def __init__(self, declared):
                self.declared = declared

            def LookupParameter(self, name):
                return object() if name in self.declared else None

        saved = (tie_in.revit_helpers.is_pipe,
                 tie_in.revit_helpers.get_connectors,
                 tie_in.revit_helpers.get_parameter_value)
        try:
            tie_in.revit_helpers.is_pipe = lambda e: False
            tie_in.revit_helpers.get_connectors = lambda e: [
                {"connector_index": 0, "domain": "DomainPiping",
                 "is_connected": True, "connected_element_id": 9}]
            tie_in.revit_helpers.get_parameter_value = lambda e, n: None
            self.assertFalse(tie_in._is_cap(_Cap(["GAS_LOAD_MBH"])))
            self.assertTrue(tie_in._is_cap(_Cap([])))
        finally:
            (tie_in.revit_helpers.is_pipe,
             tie_in.revit_helpers.get_connectors,
             tie_in.revit_helpers.get_parameter_value) = saved


if __name__ == "__main__":
    unittest.main()
