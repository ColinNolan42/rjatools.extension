# -*- coding: ascii -*-
"""Regression tests for the Gas Sizer cap swap guard (Colin, 2026-12-07, G17).

Bench G17-A: the stub pipe into an EXISTING gas appliance cap (WH-E1) was
resized 1" to 1-1/4". At commit Revit swapped the "RJA- Gas Equipment Cap"
family for the routing preference cap ("Cap - Generic"), which carries no
FIXTURE_NAME or GAS_LOAD_MBH, so WH-E1's 120 MBH vanished from the model.

Covers, in lib/gas_run.py:
  - size_text            nominal size names for the console text
  - cap_size_texts       the reducer and smaller upstream warning texts
  - _restore_swapped_caps the swapped cap is put back (Type, name, load,
                         size, joint), or an error row names what to
                         re-enter; a deleted cap is an error row
  - _cap_size_warnings   existing units only, walked up through fittings
                         and elbows, stopped at a tee, the meter or a PRV

Plain CPython with the Revit assemblies stubbed (_test_prv_zones). Caps,
pipes, connectors, parameters and the document are stand-ins; the
transaction runner is a stand-in for revit_helpers.run_in_transaction (runs
the action, returns the error text when it raises). Only
revit_helpers.make_element_id is patched (the stubbed ElementId cannot be
built), so current_element / is_valid_element / run_each run as written.
Nothing here proves behavior inside Revit: whether Revit keeps the cap's
element id when it swaps the family needs a live run.

Run:  python -I _test_gas_cap_guard.py
"""

import os
import sys
import unittest

try:
    from unittest import mock
except ImportError:     # pragma: no cover
    import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import _test_prv_zones as Z    # noqa: E402,F401  (installs the Revit stubs)
from _test_prv_zones import _node, _edge, _Id   # noqa: E402

import pipe_graph      # noqa: E402
import revit_helpers   # noqa: E402
import gas_run         # noqa: E402


RJA_CAP = "RJA- Gas Equipment Cap"
GENERIC_CAP = "Cap - Generic"
RJA_TYPE = 9001
GENERIC_TYPE = 9002
CAP_ID = 3644464
PIPE_ID = 3644433


def _r(inches):
    """Connector radius, feet, for a nominal size in inches."""
    return inches / 24.0


# ---------------------------------------------------------------------------
# Revit stand-ins
# ---------------------------------------------------------------------------
class _Conn(object):
    def __init__(self, owner, radius, ctype="End", domain="DomainPiping"):
        self.Owner = owner
        self.Radius = radius
        self.ConnectorType = ctype
        self.Domain = domain
        self.refs = []

    @property
    def AllRefs(self):
        return list(self.refs)

    def IsConnectedTo(self, other):
        return other in self.refs

    def ConnectTo(self, other):
        self.refs.append(other)
        other.refs.append(self)

    def DisconnectFrom(self, other):
        self.refs.remove(other)
        other.refs.remove(self)


class _Manager(object):
    def __init__(self, connectors):
        self.Connectors = connectors


class _Param(object):
    def __init__(self, name, storage, value=None, read_only=False,
                 on_set=None):
        self.name = name
        self.StorageType = storage
        self.value = value
        self.IsReadOnly = read_only
        self.on_set = on_set
        self.sets = []

    def AsString(self):
        return self.value

    def AsDouble(self):
        return self.value

    def AsInteger(self):
        return self.value

    def Set(self, value):
        self.sets.append(value)
        self.value = value
        if self.on_set is not None:
            self.on_set(value)


class _Symbol(object):
    def __init__(self, family):
        self.FamilyName = family


# The family each Type id belongs to and the instance parameters it carries.
TYPES = {
    RJA_TYPE: (RJA_CAP, ("FIXTURE_NAME", "GAS_LOAD_MBH")),
    GENERIC_TYPE: (GENERIC_CAP, ()),
}


class _Cap(object):
    """A gas cap FamilyInstance. ChangeTypeId swaps the family, replaces the
    connector (unjoined, like a new family's connector) and rebuilds the
    instance parameters from TYPES. 'Nominal Radius' drives the connector."""

    def __init__(self, eid, type_id, radius, types=None,
                 change_raises=None):
        self.Id = _Id(eid)
        self.IsValidObject = True
        self.types = types or TYPES
        self.change_raises = change_raises
        self.change_calls = []
        self._apply_type(type_id, radius)

    def _apply_type(self, type_id, radius):
        self.type_id = type_id
        family, names = self.types[revit_helpers.eid_int(type_id)]
        self.Symbol = _Symbol(family)
        self.conn = _Conn(self, radius)
        self.params = {}
        for name in names:
            storage = "String" if name == "FIXTURE_NAME" else "Double"
            self.params[name] = _Param(name, storage)
        self.params["Nominal Radius"] = _Param(
            "Nominal Radius", "Double", radius, on_set=self._set_radius)

    def _set_radius(self, value):
        self.conn.Radius = value

    @property
    def ConnectorManager(self):
        return _Manager([self.conn])

    def GetTypeId(self):
        return self.type_id

    def LookupParameter(self, name):
        return self.params.get(name)

    def ChangeTypeId(self, type_id):
        self.change_calls.append(type_id)
        if self.change_raises is not None:
            raise self.change_raises
        self._apply_type(type_id, self.conn.Radius)

    def swap_to(self, type_id, radius):
        """What Revit did at commit: a new family, same id, new connector at
        the pipe's size, rejoined to the pipe (when there was one)."""
        partners = [r for r in self.conn.refs]
        for p in partners:
            self.conn.DisconnectFrom(p)
        self._apply_type(type_id, radius)
        for p in partners:
            self.conn.ConnectTo(p)


class _Pipe(object):
    def __init__(self, eid, inches):
        self.Id = _Id(eid)
        self.IsValidObject = True
        self.conns = [_Conn(self, _r(inches)), _Conn(self, _r(inches))]

    @property
    def ConnectorManager(self):
        return _Manager(self.conns)


class _Doc(object):
    def __init__(self, elements=()):
        self.elements = dict((revit_helpers.eid_int(e.Id), e)
                             for e in elements)
        self.regenerations = 0

    def GetElement(self, element_id):
        return self.elements.get(int(element_id))

    def Regenerate(self):
        self.regenerations += 1


def _runner(calls, after_commit=None):
    """run_step(doc, name, action) as run_in_transaction behaves: the
    action's error text when it raises, else None. after_commit(doc) runs
    after a clean action (what Revit does at commit)."""
    def run_step(doc, name, action):
        calls.append(name)
        try:
            action()
        except Exception as exc:
            return revit_helpers.exc_text(exc)
        if after_commit is not None:
            after_commit(doc)
        return None
    return run_step


def _snap(eid=CAP_ID, name="WH-E1", mbh=120.0, size_in=1.0, is_new=False):
    """A _snapshot_caps entry for the cap as drawn before the write."""
    return {"id": eid, "name": name, "mbh": mbh, "family": RJA_CAP,
            "type_id": _Id(RJA_TYPE),
            "params": {"FIXTURE_NAME": ("String", name),
                       "GAS_LOAD_MBH": ("Double", mbh)},
            "size_in": size_in, "is_new": is_new}


def _swapped_cap(types=None, change_raises=None):
    """WH-E1 after the write: swapped to Cap - Generic at 1-1/4", joined to
    the 1-1/4" stub pipe."""
    cap = _Cap(CAP_ID, _Id(RJA_TYPE), _r(1.0), types=types,
               change_raises=change_raises)
    pipe = _Pipe(PIPE_ID, 1.25)
    cap.conn.ConnectTo(pipe.conns[1])
    cap.swap_to(_Id(GENERIC_TYPE), _r(1.25))
    return cap, pipe


class _CapTestCase(unittest.TestCase):
    def setUp(self):
        patcher = mock.patch.object(revit_helpers, "make_element_id",
                                    lambda value: int(value))
        patcher.start()
        self.addCleanup(patcher.stop)


# ---------------------------------------------------------------------------
# size_text
# ---------------------------------------------------------------------------
class SizeTextTests(unittest.TestCase):
    def test_nominal_names(self):
        self.assertEqual(gas_run.size_text(1.25), '1-1/4"')
        self.assertEqual(gas_run.size_text(1.0), '1"')
        self.assertEqual(gas_run.size_text(0.75), '3/4"')
        self.assertEqual(gas_run.size_text(0.5), '1/2"')
        self.assertEqual(gas_run.size_text(2.0), '2"')

    def test_none_is_unknown(self):
        self.assertEqual(gas_run.size_text(None), "unknown size")

    def test_odd_size_in_decimal_inches(self):
        self.assertEqual(gas_run.size_text(1.1), "1.100 in.")

    def test_read_radius_rounding_within_tolerance(self):
        # radius * 24 off by a hair still names the nominal size
        self.assertEqual(gas_run.size_text(1.2549), '1-1/4"')
        self.assertEqual(gas_run.size_text(0.9951), '1"')

    def test_never_names_copper_cts_or_csst(self):
        for inches in (0.5, 0.75, 1.0, 1.25, 1.5, 2.0):
            text = gas_run.size_text(inches)
            self.assertNotIn("K&L", text)
            self.assertNotIn("CTS", text)
            self.assertNotIn("EHD", text)


# ---------------------------------------------------------------------------
# cap_size_texts
# ---------------------------------------------------------------------------
class CapSizeTextsTests(unittest.TestCase):
    def test_reducer_text_wh_e1(self):
        texts = gas_run.cap_size_texts("WH-E1", CAP_ID, 1.0, PIPE_ID, 1.25,
                                       [])
        self.assertEqual(texts, [
            'WH-E1 (element 3644464) is an existing unit with a 1" '
            'connection; pipe 3644433 into it is 1-1/4". Provide a reducer '
            'at the unit.'])

    def test_smaller_upstream_singular(self):
        texts = gas_run.cap_size_texts("WH-E1", CAP_ID, 1.0, PIPE_ID, 1.0,
                                       [(111, 0.75)])
        self.assertEqual(texts, [
            'Pipe 111 (3/4") upstream of existing unit WH-E1 (element '
            '3644464) is smaller than its 1" connection.'])

    def test_smaller_upstream_plural(self):
        texts = gas_run.cap_size_texts("WH-E1", CAP_ID, 1.0, PIPE_ID, 1.0,
                                       [(111, 0.75), (112, 0.5)])
        self.assertEqual(texts, [
            'Pipe 111 (3/4"), Pipe 112 (1/2") upstream of existing unit '
            'WH-E1 (element 3644464) are smaller than its 1" connection.'])

    def test_both_reducer_first(self):
        texts = gas_run.cap_size_texts("WH-E1", CAP_ID, 1.0, PIPE_ID, 1.25,
                                       [(111, 0.75)])
        self.assertEqual(len(texts), 2)
        self.assertIn("Provide a reducer at the unit.", texts[0])
        self.assertIn("is smaller than its 1\" connection.", texts[1])

    def test_matching_sizes_no_text(self):
        self.assertEqual(gas_run.cap_size_texts(
            "WH-E1", CAP_ID, 1.0, PIPE_ID, 1.0, []), [])

    def test_within_tolerance_no_text(self):
        self.assertEqual(gas_run.cap_size_texts(
            "WH-E1", CAP_ID, 1.0, PIPE_ID, 1.009, []), [])
        self.assertEqual(len(gas_run.cap_size_texts(
            "WH-E1", CAP_ID, 1.0, PIPE_ID, 1.02, [])), 1)

    def test_smaller_pipe_into_unit_is_not_a_reducer_text(self):
        # into smaller than the connection is reported only through
        # 'smaller', never as "Provide a reducer"
        self.assertEqual(gas_run.cap_size_texts(
            "WH-E1", CAP_ID, 1.0, PIPE_ID, 0.75, []), [])

    def test_unknown_sizes_no_reducer_text(self):
        self.assertEqual(gas_run.cap_size_texts(
            "WH-E1", CAP_ID, None, PIPE_ID, 1.25, []), [])
        self.assertEqual(gas_run.cap_size_texts(
            "WH-E1", CAP_ID, 1.0, PIPE_ID, None, []), [])


# ---------------------------------------------------------------------------
# _restore_swapped_caps
# ---------------------------------------------------------------------------
class RestoreSwappedCapsTests(_CapTestCase):
    def test_a_no_swap_nothing_run(self):
        cap = _Cap(CAP_ID, _Id(RJA_TYPE), _r(1.0))
        doc = _Doc([cap])
        calls = []
        out = gas_run._restore_swapped_caps(doc, [_snap()], _runner(calls))
        self.assertEqual(out, {"restored": [], "failed": [], "rows": []})
        self.assertEqual(calls, [])
        self.assertEqual(cap.change_calls, [])

    def test_a_no_snapshots(self):
        calls = []
        out = gas_run._restore_swapped_caps(_Doc(), [], _runner(calls))
        self.assertEqual(out, {"restored": [], "failed": [], "rows": []})
        self.assertEqual(calls, [])

    def test_b_swapped_cap_restored(self):
        cap, pipe = _swapped_cap()
        doc = _Doc([cap, pipe])
        snap = _snap()
        calls = []
        out = gas_run._restore_swapped_caps(doc, [snap], _runner(calls))

        # one transaction, named for the cap
        self.assertEqual(calls, ["RJA Tools - Gas cap restore 3644464"])
        # the drawn Type back
        self.assertEqual(cap.change_calls, [snap["type_id"]])
        self.assertIs(cap.change_calls[0], snap["type_id"])
        self.assertEqual(cap.Symbol.FamilyName, RJA_CAP)
        # name and load from the raw snapshot values
        self.assertEqual(cap.params["FIXTURE_NAME"].sets, ["WH-E1"])
        self.assertEqual(cap.params["GAS_LOAD_MBH"].sets, [120.0])
        # at the size Revit gave the swapped cap
        self.assertEqual(cap.params["Nominal Radius"].sets, [_r(1.25)])
        self.assertAlmostEqual(cap.conn.Radius * 24.0, 1.25)
        # joined to the same pipe
        self.assertTrue(cap.conn.IsConnectedTo(pipe.conns[1]))
        self.assertTrue(pipe.conns[1].IsConnectedTo(cap.conn))

        self.assertEqual(out["restored"], [CAP_ID])
        self.assertEqual(out["failed"], [])
        self.assertEqual(len(out["rows"]), 1)
        row = out["rows"][0]
        self.assertEqual(row["kind"], "warn")
        self.assertIn("WH-E1 (element 3644464)", row["text"])
        self.assertIn("swapped its cap to Cap - Generic", row["text"])
        self.assertIn(RJA_CAP, row["text"])
        self.assertIn('at 1-1/4"', row["text"])

    def test_b_connector_already_joined_not_rejoined(self):
        # a cap whose ChangeTypeId keeps the joint: no second ConnectTo
        cap, pipe = _swapped_cap()
        doc = _Doc([cap, pipe])
        real_apply = cap._apply_type

        def keep_joint(type_id, radius):
            partners = list(cap.conn.refs)
            real_apply(type_id, radius)
            for p in partners:
                p.refs = [r for r in p.refs if r.Owner is not cap]
                cap.conn.ConnectTo(p)
        cap._apply_type = keep_joint
        out = gas_run._restore_swapped_caps(doc, [_snap()], _runner([]))
        self.assertEqual(out["restored"], [CAP_ID])
        self.assertEqual(pipe.conns[1].refs.count(cap.conn), 1)

    def test_c_param_missing_error_row(self):
        types = dict(TYPES)
        types[RJA_TYPE] = (RJA_CAP, ("FIXTURE_NAME",))   # no GAS_LOAD_MBH
        cap, pipe = _swapped_cap(types=types)
        doc = _Doc([cap, pipe])
        out = gas_run._restore_swapped_caps(doc, [_snap()], _runner([]))

        self.assertEqual(out["restored"], [])
        self.assertEqual(out["failed"], [CAP_ID])
        self.assertEqual(len(out["rows"]), 1)
        row = out["rows"][0]
        self.assertEqual(row["kind"], "error")
        self.assertIn("swapped its cap to Cap - Generic", row["text"])
        self.assertIn("GAS_LOAD_MBH is not on the drawn Type", row["text"])
        self.assertIn("Change it back to {}".format(RJA_CAP), row["text"])
        self.assertIn("enter FIXTURE_NAME WH-E1 and GAS_LOAD_MBH 120 "
                      "before the next run", row["text"])

    def test_c_change_type_raises_error_row(self):
        cap, pipe = _swapped_cap(
            change_raises=Exception("type not loaded"))
        doc = _Doc([cap, pipe])
        out = gas_run._restore_swapped_caps(doc, [_snap()], _runner([]))
        self.assertEqual(out["failed"], [CAP_ID])
        self.assertEqual(out["restored"], [])
        self.assertEqual([r["kind"] for r in out["rows"]], ["error"])
        self.assertIn("(type not loaded)", out["rows"][0]["text"])
        self.assertIn("FIXTURE_NAME WH-E1 and GAS_LOAD_MBH 120",
                      out["rows"][0]["text"])

    def test_c_revit_swaps_again_at_commit(self):
        # the action runs clean, but Revit puts Cap - Generic back at commit
        cap, pipe = _swapped_cap()
        doc = _Doc([cap, pipe])

        def reswap(_doc):
            cap.swap_to(_Id(GENERIC_TYPE), _r(1.25))
        out = gas_run._restore_swapped_caps(doc, [_snap()],
                                            _runner([], after_commit=reswap))
        self.assertEqual(out["failed"], [CAP_ID])
        self.assertEqual(out["restored"], [])
        self.assertEqual(out["rows"][0]["kind"], "error")
        self.assertIn("(Revit kept Cap - Generic)", out["rows"][0]["text"])

    def test_d_cap_deleted(self):
        doc = _Doc()   # the cap id no longer resolves
        calls = []
        out = gas_run._restore_swapped_caps(doc, [_snap()], _runner(calls))
        self.assertEqual(out["failed"], [CAP_ID])
        self.assertEqual(out["restored"], [])
        self.assertEqual(calls, [])
        self.assertEqual(len(out["rows"]), 1)
        row = out["rows"][0]
        self.assertEqual(row["kind"], "error")
        self.assertIn("WH-E1 (element 3644464): its cap was deleted",
                      row["text"])
        self.assertIn("Put the {} cap back with FIXTURE_NAME WH-E1 and "
                      "GAS_LOAD_MBH 120 before the next run.".format(RJA_CAP),
                      row["text"])

    def test_d_cap_invalid_object(self):
        cap = _Cap(CAP_ID, _Id(RJA_TYPE), _r(1.0))
        cap.IsValidObject = False
        out = gas_run._restore_swapped_caps(_Doc([cap]), [_snap()],
                                            _runner([]))
        self.assertEqual(out["failed"], [CAP_ID])
        self.assertEqual([r["kind"] for r in out["rows"]], ["error"])

    def test_mixed_caps_each_handled_alone(self):
        # WH-E1 swapped, RTU-1 untouched, GUH-1 deleted, OVEN-1 cannot be
        # restored: one failure never stops another cap
        wh, pipe = _swapped_cap()
        rtu = _Cap(501, _Id(RJA_TYPE), _r(0.75))
        types = dict(TYPES)
        types[RJA_TYPE] = (RJA_CAP, ())
        oven = _Cap(503, _Id(RJA_TYPE), _r(0.75), types=types)
        oven.swap_to(_Id(GENERIC_TYPE), _r(1.0))
        doc = _Doc([wh, pipe, rtu, oven])
        snaps = [_snap(), _snap(501, "RTU-1", 64.8, 0.75, True),
                 _snap(502, "GUH-1", 40.0, 0.5, True),
                 _snap(503, "OVEN-1", 80.0, 0.75, True)]
        calls = []
        out = gas_run._restore_swapped_caps(doc, snaps, _runner(calls))
        self.assertEqual(out["restored"], [CAP_ID])
        self.assertEqual(sorted(out["failed"]), [502, 503])
        self.assertEqual(len(calls), 2)
        self.assertEqual(rtu.change_calls, [])
        self.assertEqual(sorted(r["kind"] for r in out["rows"]),
                         ["error", "error", "warn"])


# ---------------------------------------------------------------------------
# _cap_size_warnings
# ---------------------------------------------------------------------------
def _warning_graph(sizes, wh_snap_size=1.0, wh_is_new=False,
                   prv_at=None):
    """meter 1 -(101)- tee 2 -(102)- elbow 3 -(103)- reducer 4 -(104)- WH-E1
    and tee 2 -(105)- RTU-1 6. sizes {pipe id: inches} after the write.
    prv_at: a node id made a PRV fitting.

    Returns (graph, doc, snaps)."""
    g = pipe_graph.NetworkGraph()
    g.origin_id = 1
    _node(g, 1, "meter")
    _node(g, 2, "tee")
    _node(g, 3, "elbow", elbow=True)
    _node(g, 4, "fitting", prv=(prv_at == 4))
    _node(g, CAP_ID, "fixture", 120.0, "WH-E1")
    _node(g, 6, "fixture", 64.8, "RTU-1")
    pipes = []
    for pid, frm, to in ((101, 1, 2), (102, 2, 3), (103, 3, 4),
                         (104, 4, CAP_ID), (105, 2, 6)):
        e = _edge(g, pid, frm, to, 10.0)
        pipe = _Pipe(pid, sizes.get(pid, 1.0))
        e.pipe = pipe
        pipes.append(pipe)
    doc = _Doc(pipes)
    snaps = [_snap(size_in=wh_snap_size, is_new=wh_is_new),
             _snap(6, "RTU-1", 64.8, 0.75, True)]
    return g, doc, snaps


class CapSizeWarningsTests(_CapTestCase):
    def test_existing_unit_reducer_wh_e1(self):
        g, doc, snaps = _warning_graph({104: 1.25, 103: 1.25, 102: 1.25,
                                        101: 1.5, 105: 1.0})
        texts = gas_run._cap_size_warnings(g, snaps, doc)
        self.assertEqual(texts, [
            'WH-E1 (element 3644464) is an existing unit with a 1" '
            'connection; pipe 104 into it is 1-1/4". Provide a reducer at '
            'the unit.'])

    def test_new_units_never_checked(self):
        # RTU-1 (new, 0.75 in. drawn) sits on a 1" pipe: no text for it
        g, doc, snaps = _warning_graph({104: 1.0, 103: 1.0, 102: 1.0,
                                        101: 1.0, 105: 1.0})
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])

    def test_new_wh_not_checked(self):
        g, doc, snaps = _warning_graph({104: 1.25}, wh_is_new=True)
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])

    def test_unknown_phase_not_checked(self):
        g, doc, snaps = _warning_graph({104: 1.25})
        snaps[0]["is_new"] = None
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])

    def test_unknown_drawn_size_not_checked(self):
        g, doc, snaps = _warning_graph({104: 1.25}, wh_snap_size=None)
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])

    def test_smaller_pipes_through_elbow_and_fitting_listed(self):
        # 104 and 103 smaller (past the reducer 4 and up to the elbow 3);
        # 102 smaller too (up to the tee); 101 beyond the tee is not walked
        g, doc, snaps = _warning_graph({104: 1.0, 103: 0.75, 102: 0.5,
                                        101: 0.5})
        texts = gas_run._cap_size_warnings(g, snaps, doc)
        self.assertEqual(texts, [
            'Pipe 102 (1/2"), Pipe 103 (3/4") upstream of existing unit '
            'WH-E1 (element 3644464) are smaller than its 1" connection.'])

    def test_walk_stops_at_tee(self):
        g, doc, snaps = _warning_graph({104: 1.0, 103: 1.0, 102: 1.0,
                                        101: 0.5, 105: 0.5})
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])

    def test_walk_stops_at_prv(self):
        # fitting 4 is a PRV: 103 and 102 upstream of it are not walked
        g, doc, snaps = _warning_graph({104: 1.0, 103: 0.5, 102: 0.5},
                                       prv_at=4)
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])

    def test_walk_stops_at_meter(self):
        # WH-E1 joined to the meter by one pipe: the walk ends there
        g = pipe_graph.NetworkGraph()
        g.origin_id = 1
        _node(g, 1, "meter")
        _node(g, CAP_ID, "fixture", 120.0, "WH-E1")
        e = _edge(g, 104, 1, CAP_ID, 10.0)
        e.pipe = _Pipe(104, 0.75)
        doc = _Doc([e.pipe])
        texts = gas_run._cap_size_warnings(g, [_snap()], doc)
        self.assertEqual(texts, [
            'Pipe 104 (3/4") upstream of existing unit WH-E1 (element '
            '3644464) is smaller than its 1" connection.'])

    def test_reducer_and_smaller_both(self):
        g, doc, snaps = _warning_graph({104: 1.25, 103: 1.25, 102: 0.75})
        texts = gas_run._cap_size_warnings(g, snaps, doc)
        self.assertEqual(len(texts), 2)
        self.assertIn("pipe 104 into it is 1-1/4\"", texts[0])
        self.assertIn('Pipe 102 (3/4") upstream of existing unit WH-E1',
                      texts[1])
        self.assertIn(" is smaller ", texts[1])

    def test_no_edge_or_pipe_into_cap_skipped(self):
        g, doc, snaps = _warning_graph({104: 1.25})
        g.edges[104].pipe = None
        self.assertEqual(gas_run._cap_size_warnings(g, snaps, doc), [])


if __name__ == "__main__":
    unittest.main(verbosity=1)
