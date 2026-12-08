"""revit_helpers.make_element_id and the lookups that use it (gas bench
finding, 2026-12-02: Revit 2027 refuses ElementId(plain int), so every
lookup by id returned None). Plain CPython with a fake ElementId and a fake
System.Int64; whether Revit 2024 to 2026 accept ElementId(Int64) is the
Revit API (Int64 constructor added in 2024), checked live on 2027 by the
bench session.

Run: python _test_element_id.py
"""
import os
import sys
import types
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import _test_prv_zones       # noqa: E402,F401  (installs the Revit stubs)
import pipe_graph             # noqa: E402
import revit_helpers as rh    # noqa: E402
import water_graph            # noqa: E402


class Int64(int):
    """Stand-in for System.Int64."""


class FakeElementId(object):
    def __init__(self, value):
        if type(value) is int:
            # Revit 2027: a plain int is ambiguous and raises
            raise TypeError("Multiple targets could match: ElementId(Int64), "
                            "ElementId(BuiltInParameter), "
                            "ElementId(BuiltInCategory)")
        self.value = value


class FakeDoc(object):
    def __init__(self):
        self.asked = []

    def GetElement(self, eid):
        self.asked.append(eid)
        return "element {0}".format(int(eid.value))


class Base(unittest.TestCase):

    def setUp(self):
        self.saved = (rh.ElementId, rh.REVIT_VERSION, sys.modules.get("System"))
        rh.ElementId = FakeElementId
        system = types.ModuleType("System")
        system.Int64 = Int64
        sys.modules["System"] = system

    def tearDown(self):
        rh.ElementId, rh.REVIT_VERSION, system = self.saved
        if system is None:
            sys.modules.pop("System", None)
        else:
            sys.modules["System"] = system


class TestMakeElementId(Base):

    def test_2027_builds_from_int64(self):
        rh.REVIT_VERSION = 2027
        eid = rh.make_element_id(3640680)
        self.assertIs(type(eid.value), Int64)
        self.assertEqual(eid.value, 3640680)

    def test_unknown_version_uses_int64(self):
        rh.REVIT_VERSION = None
        self.assertIs(type(rh.make_element_id(5).value), Int64)

    def test_2022_builds_from_int(self):
        rh.REVIT_VERSION = 2022
        rh.ElementId = lambda v: ("int", v)
        self.assertEqual(rh.make_element_id(7), ("int", 7))


class TestLookups(Base):
    """All three lookups go through make_element_id."""

    def test_revit_helpers(self):
        rh.REVIT_VERSION = 2027
        self.assertEqual(rh.get_element_by_id(FakeDoc(), 3640680),
                         "element 3640680")

    def test_pipe_graph(self):
        rh.REVIT_VERSION = 2027
        self.assertEqual(pipe_graph._get_element(FakeDoc(), 12), "element 12")

    def test_water_graph(self):
        rh.REVIT_VERSION = 2027
        self.assertEqual(water_graph._get_element(FakeDoc(), 13),
                         "element 13")

    def test_bad_id_is_none(self):
        rh.REVIT_VERSION = 2027
        self.assertIsNone(rh.get_element_by_id(FakeDoc(), "not an id"))


if __name__ == "__main__":
    unittest.main()
