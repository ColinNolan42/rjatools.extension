"""Shared write layer (revit_helpers FITTINGS section, Gas Sizer plan
section 2, 2026-12-02), plain CPython with stubbed Revit classes.

Covers slide_vector, lost_neighbours, neighbour_ids, hold_joint on a fake
coupling (the joined pipe dragged by the move, and not dragged), run_each
(one item rolls back alone, stop on failure, notes) and run_group (one
undo, rollback on raise or on request). It does NOT prove Revit's own
behaviour: whether MoveElement drags joined pipe ends and whether a
transaction group works inside a pyRevit MCP run are live checks.

Run: python _test_fittings_shared.py
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _test_prv_zones import _Id      # installs the Revit stubs

import revit_helpers as rh           # noqa: E402

_DB = sys.modules["Autodesk.Revit.DB"]


# ---------------------------------------------------------------------------
# Geometry and model fakes
# ---------------------------------------------------------------------------
class P(object):
    def __init__(self, x, y=0.0, z=0.0):
        self.X, self.Y, self.Z = float(x), float(y), float(z)

    def __sub__(self, o):
        return P(self.X - o.X, self.Y - o.Y, self.Z - o.Z)

    def DistanceTo(self, o):
        return ((self.X - o.X) ** 2 + (self.Y - o.Y) ** 2 +
                (self.Z - o.Z) ** 2) ** 0.5


class Conn(object):
    Domain = "DomainPiping"
    ConnectorType = "End"

    def __init__(self, owner, origin):
        self.Owner = owner
        self.Origin = origin
        self.refs = []

    @property
    def IsConnected(self):
        return bool(self.refs)

    @property
    def AllRefs(self):
        return list(self.refs)

    def ConnectTo(self, other):
        link(self, other)


def link(a, b):
    if b not in a.refs:
        a.refs.append(b)
    if a not in b.refs:
        b.refs.append(a)


def unlink(a, b):
    if b in a.refs:
        a.refs.remove(b)
    if a in b.refs:
        b.refs.remove(a)


class _Mgr(object):
    def __init__(self):
        self.Connectors = []


class _TypeName(object):
    def __init__(self, name):
        self.Name = name


class Line(object):
    def __init__(self, a, b):
        self.a, self.b = a, b

    @staticmethod
    def CreateBound(a, b):
        return Line(a, b)

    def GetEndPoint(self, i):
        return self.a if i == 0 else self.b


class _Loc(object):
    def __init__(self, pipe):
        self._pipe = pipe

    @property
    def Curve(self):
        return self._pipe.line

    @Curve.setter
    def Curve(self, line):
        self._pipe.set_line(line.a, line.b)


class Pipe(object):
    Pinned = False
    IsValidObject = True

    def __init__(self, eid, a, b):
        self.Id = _Id(eid)
        self.ConnectorManager = _Mgr()
        self.c0, self.c1 = Conn(self, a), Conn(self, b)
        self.ConnectorManager.Connectors = [self.c0, self.c1]
        self.line = Line(a, b)
        self.Location = _Loc(self)

    def set_line(self, a, b):
        self.line = Line(a, b)
        self.c0.Origin, self.c1.Origin = a, b

    def GetType(self):
        return _TypeName("Pipe")


class Fitting(object):
    IsValidObject = True

    def __init__(self, eid, origins):
        self.Id = _Id(eid)
        self.ConnectorManager = _Mgr()
        self.ConnectorManager.Connectors = [Conn(self, o) for o in origins]

    def GetType(self):
        return _TypeName("FamilyInstance")


class _Doc(object):
    def Regenerate(self):
        pass


class _Model(object):
    """Patches the element lookup, phase and the move for one test."""

    def __init__(self, elements, drag=True, existing=()):
        self.by_id = dict((rh.eid_int(e.Id), e) for e in elements)
        self.drag = drag
        self.existing = set(existing)

    def move(self, doc, eid, vec):
        fit = self.by_id[rh.eid_int(eid)]
        for c in fit.ConnectorManager.Connectors:
            c.Origin = P(c.Origin.X + vec.X, c.Origin.Y + vec.Y,
                         c.Origin.Z + vec.Z)
            for other in list(c.refs):
                pipe = other.Owner
                if self.drag:
                    if other is pipe.c0:
                        pipe.set_line(c.Origin, pipe.line.b)
                    else:
                        pipe.set_line(pipe.line.a, c.Origin)
                else:
                    unlink(c, other)

    def __enter__(self):
        self.saved = (rh.get_element_by_id, rh.is_new_construction)
        rh.get_element_by_id = lambda doc, i: self.by_id.get(i)
        rh.is_new_construction = lambda e, doc: (
            rh.eid_int(e.Id) not in self.existing)
        model = self

        class ETU(object):
            @staticmethod
            def MoveElement(doc, eid, vec):
                model.move(doc, eid, vec)

        _DB.ElementTransformUtils = ETU
        _DB.Line = Line
        _DB.XYZ = P
        return self

    def __exit__(self, *a):
        rh.get_element_by_id, rh.is_new_construction = self.saved


def _coupling(loose_end_x=0.1, loose_end_y=0.0):
    """Pipe 1 from x -10 to 0 joined to coupling 5 (connectors at 0 and
    0.3 after its resize); pipe 2 starts at the loose end and runs to 10,
    no longer joined."""
    a = Pipe(1, P(-10), P(0))
    fit = Fitting(5, [P(0), P(0.3)])
    b = Pipe(2, P(loose_end_x, loose_end_y), P(10))
    link(a.c1, fit.ConnectorManager.Connectors[0])
    return a, fit, b


# ---------------------------------------------------------------------------
class TestPure(unittest.TestCase):

    def test_slide_on_axis(self):
        v = rh.slide_vector((0.3, 0, 0), (0.1, 0, 0), (10, 0, 0))
        self.assertAlmostEqual(v[0], -0.2)
        self.assertAlmostEqual(v[1], 0.0)

    def test_slide_zero(self):
        self.assertEqual(rh.slide_vector((1, 2, 3), (1, 2, 3), (0, 0, 1)),
                         (0.0, 0.0, 0.0))

    def test_slide_off_axis(self):
        self.assertIsNone(rh.slide_vector((0, 0, 0), (0.1, 0.2, 0),
                                          (1, 0, 0)))

    def test_slide_too_long(self):
        self.assertIsNone(rh.slide_vector((0, 0, 0), (0.6, 0, 0), (1, 0, 0)))
        self.assertIsNotNone(rh.slide_vector((0, 0, 0), (0.5, 0, 0),
                                             (1, 0, 0)))

    def test_slide_bad_axis(self):
        self.assertIsNone(rh.slide_vector((0, 0, 0), (0.1, 0, 0), (0, 0, 0)))

    def test_six_inch_cap(self):
        self.assertEqual(rh.SLIDE_MAX_FT, 0.5)

    def test_lost(self):
        self.assertEqual(rh.lost_neighbours({1, 2, 3}, {1, 3, 9}), {2})
        self.assertEqual(rh.lost_neighbours(None, {1}), set())


class TestNeighbours(unittest.TestCase):

    def test_ids_skip_self_and_systems(self):
        a, fit, b = _coupling()

        class Sys(object):
            Id = _Id(77)

            def GetType(self):
                return _TypeName("PipingSystem")

        sys_conn = Conn(Sys(), P(0))
        fit.ConnectorManager.Connectors[0].refs.append(sys_conn)
        self.assertEqual(rh.neighbour_ids(fit), {1})


class TestThroughTransitions(unittest.TestCase):
    """G10 (2026-12-02): Revit puts reducers on a valve sized by Type when
    its pipes grow first, and removes them when the valve takes the pipe
    size. Through a reducer the valve is still joined to the same pipe, so
    no joint is lost and the pipe System Type is still readable."""

    def _valve_on_reducer(self):
        a = Pipe(1, P(-10), P(-0.5))
        red = Fitting(9, [P(-0.5), P(0)])
        valve = Fitting(5, [P(0), P(0.3)])
        b = Pipe(2, P(0.3), P(10))
        link(a.c1, red.ConnectorManager.Connectors[0])
        link(red.ConnectorManager.Connectors[1],
             valve.ConnectorManager.Connectors[0])
        link(valve.ConnectorManager.Connectors[1], b.c0)
        return a, red, valve, b

    def test_reducer_counts_as_the_pipe_beyond(self):
        a, red, valve, b = self._valve_on_reducer()
        saved = rh.is_transition
        rh.is_transition = lambda e: rh._safe_eid(e) == 9
        try:
            self.assertEqual(rh.neighbour_ids(valve), {9, 2})
            before = rh.neighbour_ids(valve, through_transitions=True)
            self.assertEqual(before, {1, 2})
            # Revit removes the reducer and the valve joins pipe 1 itself
            unlink(red.ConnectorManager.Connectors[1],
                   valve.ConnectorManager.Connectors[0])
            unlink(a.c1, red.ConnectorManager.Connectors[0])
            link(a.c1, valve.ConnectorManager.Connectors[0])
            after = rh.neighbour_ids(valve, through_transitions=True)
            self.assertEqual(rh.lost_neighbours(before, after), set())
        finally:
            rh.is_transition = saved

    def test_last_fitting_failure_is_the_swap_reason(self):
        saved = rh.swap_to_sized_type
        rh.swap_to_sized_type = lambda e, n, piping_only=False: (
            False, "its family has no Type at 1.25 in.")
        try:
            ok, name = rh.set_fitting_size(Fitting(5, [P(0)]), 1.25)
        finally:
            rh.swap_to_sized_type = saved
        self.assertFalse(ok)
        self.assertEqual(name, "FAILED")
        self.assertEqual(rh.last_fitting_failure(),
                         "its family has no Type at 1.25 in.")


class TestHoldJoint(unittest.TestCase):

    def test_held_when_the_pipe_is_dragged(self):
        a, fit, b = _coupling()
        with _Model([a, fit, b], drag=True):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertTrue(held, note)
        self.assertIn("moved 2.40 in. along pipe 1", note)
        self.assertEqual(rh.neighbour_ids(fit), {1, 2})
        self.assertAlmostEqual(a.line.b.X, -0.2)

    def test_held_when_the_pipe_is_not_dragged(self):
        a, fit, b = _coupling()
        with _Model([a, fit, b], drag=False):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertTrue(held, note)
        self.assertEqual(rh.neighbour_ids(fit), {1, 2})
        self.assertAlmostEqual(a.line.b.X, -0.2)

    def test_off_line_gap_is_not_held(self):
        a, fit, b = _coupling(loose_end_x=0.3, loose_end_y=0.4)
        with _Model([a, fit, b]):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        self.assertIn("not on the line", note)
        self.assertAlmostEqual(fit.ConnectorManager.Connectors[0].Origin.X,
                               0.0)

    def test_more_than_six_inches_is_not_held(self):
        a, fit, b = _coupling(loose_end_x=-0.4)    # 0.7 ft from 0.3
        with _Model([a, fit, b]):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        self.assertIn("6 in.", note)

    def test_existing_pipe_is_never_moved(self):
        a, fit, b = _coupling()
        with _Model([a, fit, b], existing=[1]):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        with _Model([a, fit, b], existing=[2]):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        self.assertIn("existing phase", note)

    def test_two_lost_joints(self):
        a, fit, b = _coupling()
        with _Model([a, fit, b]):
            held, note = rh.hold_joint(_Doc(), fit, {2, 3})
        self.assertFalse(held)
        self.assertIn("only one can be held", note)

    def test_nothing_lost(self):
        self.assertEqual(rh.hold_joint(_Doc(), None, set()), (True, None))

    def _tee(self):
        """The coupling with a third connector joined to branch pipe 3."""
        a, fit, b = _coupling()
        branch_conn = Conn(fit, P(0.15, 0.2))
        fit.ConnectorManager.Connectors.append(branch_conn)
        c = Pipe(3, P(0.15, 0.2), P(0.15, 5.0))
        link(c.c0, branch_conn)
        return a, fit, b, c

    def test_tee_on_existing_branch_is_never_moved(self):
        a, fit, b, c = self._tee()
        with _Model([a, fit, b, c], existing=[3]):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        self.assertIn("element 3 joined to the fitting is not a new "
                      "construction pipe", note)
        # nothing moved
        self.assertAlmostEqual(fit.ConnectorManager.Connectors[0].Origin.X,
                               0.0)
        self.assertAlmostEqual(c.line.a.Y, 0.2)

    def test_slide_that_drags_another_pipe_fails(self):
        a, fit, b, c = self._tee()
        with _Model([a, fit, b, c], drag=True):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        self.assertIn("moved pipe 3 as well", note)

    def test_pinned_neighbour_is_never_moved(self):
        a, fit, b = _coupling()
        a.Pinned = True
        with _Model([a, fit, b]):
            held, note = rh.hold_joint(_Doc(), fit, {2})
        self.assertFalse(held)
        self.assertIn("pinned", note)


# ---------------------------------------------------------------------------
# Transactions
# ---------------------------------------------------------------------------
class _Status(object):
    Committed = "Committed"
    RolledBack = "RolledBack"


class _Options(object):
    def SetFailuresPreprocessor(self, h):
        pass

    def SetClearAfterRollback(self, v):
        pass


class _Log(object):
    events = []


class _Transaction(object):
    def __init__(self, doc, name):
        self.name = name
        self.ended = False

    def GetFailureHandlingOptions(self):
        return _Options()

    def SetFailureHandlingOptions(self, o):
        pass

    def Start(self):
        _Log.events.append(("start", self.name))

    def RollBack(self):
        self.ended = True
        _Log.events.append(("rollback", self.name))

    def Commit(self):
        self.ended = True
        _Log.events.append(("commit", self.name))
        return _Status.Committed

    def HasStarted(self):
        return True

    def HasEnded(self):
        return self.ended


class _Group(object):
    def __init__(self, doc, name):
        self.name = name

    def Start(self):
        _Log.events.append(("group start", self.name))

    def RollBack(self):
        _Log.events.append(("group rollback", self.name))

    def Assimilate(self):
        _Log.events.append(("group assimilate", self.name))


class _FailurePre(object):
    pass


def _install_transactions():
    _DB.Transaction = _Transaction
    _DB.TransactionStatus = _Status
    _DB.TransactionGroup = _Group
    _DB.IFailuresPreprocessor = _FailurePre
    _DB.FailureProcessingResult = _Status
    _DB.FailureSeverity = _Status
    _Log.events = []


class TestRunEach(unittest.TestCase):

    def setUp(self):
        _install_transactions()

    def test_one_item_rolls_back_alone(self):
        def one(i):
            if i == 2:
                raise rh.Rollback("joint could not be held")
            return "note {}".format(i) if i == 3 else None

        r = rh.run_each(_Doc(), "Fitting", [1, 2, 3], one)
        self.assertEqual(r["done"], 2)
        self.assertEqual(r["failed"],
                         [{"id": 2, "reason": "joint could not be held"}])
        self.assertEqual(r["notes"], [{"id": 3, "note": "note 3"}])
        self.assertFalse(r["stopped"])
        self.assertIn(("rollback", "Fitting 2"), _Log.events)
        self.assertIn(("commit", "Fitting 3"), _Log.events)

    def test_stop_on_failure(self):
        def one(i):
            if i == 2:
                raise ValueError("size refused")

        r = rh.run_each(_Doc(), "Pipe", [1, 2, 3], one,
                        stop_on_failure=True)
        self.assertTrue(r["stopped"])
        self.assertEqual(r["done"], 1)
        self.assertNotIn(("start", "Pipe 3"), _Log.events)

    def test_item_id(self):
        r = rh.run_each(_Doc(), "Pipe", [{"id": 9}], lambda i: None,
                        item_id=lambda i: i["id"])
        self.assertIn(("commit", "Pipe 9"), _Log.events)
        self.assertEqual(r["done"], 1)


class TestRunGroup(unittest.TestCase):

    def setUp(self):
        _install_transactions()

    def test_assimilate(self):
        kept, result, err = rh.run_group(_Doc(), "Sizes", lambda: {"n": 1})
        self.assertEqual((kept, result, err), (True, {"n": 1}, None))
        self.assertEqual(_Log.events[-1], ("group assimilate", "Sizes"))

    def test_rollback_on_raise(self):
        def boom():
            raise ValueError("pipe 12 rolled back")
        kept, result, err = rh.run_group(_Doc(), "Sizes", boom)
        self.assertFalse(kept)
        self.assertIn("pipe 12", err)
        self.assertEqual(_Log.events[-1], ("group rollback", "Sizes"))

    def test_rollback_on_request(self):
        kept, result, err = rh.run_group(
            _Doc(), "Sizes", lambda: {"rollback": True, "reason": "pipe 7"})
        self.assertFalse(kept)
        self.assertEqual(err, "pipe 7")
        self.assertEqual(_Log.events[-1], ("group rollback", "Sizes"))


if __name__ == "__main__":
    unittest.main()
