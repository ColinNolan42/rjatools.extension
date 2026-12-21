# -*- coding: ascii -*-
"""Tests for the pure part of oneline_draw.py (One-Line rebuild step 6,
2026-11-18): symbol family order and paths, text type choice, fallback
geometry. The Revit calls (load, place, rotate, text, view) are checked by
the live G3C run (step 8), not here.

Run:  python -I _test_oneline_draw.py
"""

import json
import math
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import oneline_draw as D        # noqa: E402
import oneline_layout as L      # noqa: E402
import oneline_schematic as S   # noqa: E402


class Symbols(unittest.TestCase):

    def test_every_role_has_families(self):
        roles = [r for r, _n in D.SYMBOL_FAMILIES]
        self.assertEqual(sorted(roles), sorted(
            ["meter", "equipment", "prv", "iso", "ansul", "cap", "squiggle"]))
        self.assertEqual(dict(D.SYMBOL_FAMILIES)["meter"],
                         ["RJA - P Symbols - Meter Annotation"])
        self.assertEqual(dict(D.SYMBOL_FAMILIES)["prv"][0],
                         "RJA - P Symbols - Pressure Regulating Valve")

    def test_never_loads_a_family(self):
        # Colin 2026-11-19: loading inside the command left Revit 2024 and
        # 2025 stuck; the button only uses families already in the project
        src = open(os.path.join(HERE, "oneline_draw.py")).read()
        self.assertNotIn("LoadFamily", src)
        self.assertNotIn("SYMBOL_DIR", src)
        self.assertIn("Load the family into the project", D.FALLBACK_REASON)


class TextType(unittest.TestCase):

    def test_pick(self):
        t = [(1, "Schedule Default", 0.125 / 12), (2, '3/32" Arial - Narrow',
                                                   0.09375 / 12),
             (3, '3/32" Arial', 0.09375 / 12)]
        self.assertEqual(D.pick_text_type(t), 3)
        self.assertEqual(D.pick_text_type(t[:2]), 2)
        self.assertEqual(D.pick_text_type(t[:1]), 1)
        self.assertIsNone(D.pick_text_type([]))


class TextTypeWarning(unittest.TestCase):
    """Review n44: a non 3/32 in. label type is reported, not silent."""

    def test_no_note_for_3_32(self):
        t = [(1, "Schedule Default", 0.125 / 12), (3, '3/32" Arial', 0.09375 / 12)]
        self.assertIsNone(D.text_type_note(t, D.pick_text_type(t)))
        t = [(2, "Other 3/32", 0.09375 / 12)]
        self.assertIsNone(D.text_type_note(t, D.pick_text_type(t)))

    def test_note_when_only_larger_text(self):
        t = [(1, '1/8" Arial', 0.125 / 12)]
        note = D.text_type_note(t, D.pick_text_type(t))
        self.assertIn("No 3/32 in. text type", note)
        self.assertIn('1/8" Arial', note)

    def test_note_when_no_types(self):
        self.assertIn("No text type", D.text_type_note([], None))


class _FakeStyleType(object):
    Projection = "P"
    Cut = "C"


class _FakeStyle(object):
    def __init__(self, name, kind):
        self.name = name
        self.GraphicsStyleType = kind


class _FakeDB(object):
    GraphicsStyle = "GraphicsStyle"
    GraphicsStyleType = _FakeStyleType

    class Element(object):
        class Name(object):
            @staticmethod
            def GetValue(el):
                return el.name

    styles = []

    @classmethod
    def FilteredElementCollector(cls, _doc):
        class _C(object):
            def OfClass(self, _k):
                return list(cls.styles)
        return _C()


class _RejectingCurve(object):
    def __setattr__(self, k, v):
        raise RuntimeError("style rejected")


class LineStyles(unittest.TestCase):
    """Review n12 and n45: line style choice and failures are reported."""

    def setUp(self):
        self._old = D._db
        D._db = lambda: _FakeDB

    def tearDown(self):
        D._db = self._old

    def test_projection_style_chosen_over_cut(self):
        cut = _FakeStyle("Line 4", "C")
        proj = _FakeStyle("Line 4", "P")
        _FakeDB.styles = [cut, proj]
        self.assertIs(D.line_style(None, "Line 4"), proj)
        _FakeDB.styles = [cut]
        self.assertIs(D.line_style(None, "Line 4"), cut)
        self.assertIsNone(D.line_style(None, "Line 9"))

    def test_rejected_style_is_counted_and_reported(self):
        d = D._Drawer(None, None, {}, None, _FakeStyle("Line 4", "P"))
        d._set_style(_RejectingCurve(), d.new_style)
        d._set_style(_RejectingCurve(), d.new_style)
        self.assertEqual(d.style_failures["Line 4"][0], 2)
        notes = D.style_notes(True, True, d.style_failures)
        self.assertEqual(len(notes), 1)
        self.assertIn("could not be set on 2 line(s)", notes[0])

    def test_missing_line_2_is_reported(self):
        notes = D.style_notes(True, False, {})
        self.assertEqual(len(notes), 1)
        self.assertIn("'Line 2' not found", notes[0])
        self.assertEqual(D.style_notes(True, True, {}), [])


class BorderAndCentering(unittest.TestCase):

    def test_border_type_name(self):
        self.assertEqual(D.border_type_name('3/32" Arial'),
                         '3/32" Arial - Border')
        self.assertEqual(D.border_type_name('3/32" Arial - Border'),
                         '3/32" Arial - Border')
        self.assertEqual(D.border_type_name(None), '3/32" Arial - Border')

    def test_center_shift_g1_equipment(self):
        # G1 2026-11-18: inserted at (20, 19.44), the family drew down to
        # 18.327 from its top line; the shift moves its center onto 19.44
        dx, dy = D.center_shift(20.0, 19.44, (18.991, 18.327, 21.009, 19.44))
        self.assertAlmostEqual(dx, 0.0, 3)
        self.assertAlmostEqual(dy, 0.5565, 3)

    def test_center_shift_already_centered(self):
        self.assertEqual(D.center_shift(1.0, 2.0, (0.0, 1.0, 2.0, 3.0)),
                         (0.0, 0.0))

    def test_squiggle_centered_on_line_end(self):
        # Colin 2026-11-19: the line runs into the squiggle's center
        self.assertIn("squiggle", D.CENTER_BY_BOX)
        dx, dy = D.center_shift(-6.04, -3.0, (-6.526, -3.662, -5.554, -3.338))
        self.assertAlmostEqual(dx, 0.0, 6)
        self.assertAlmostEqual(dy, 0.5, 6)

    def test_line_styles(self):
        self.assertEqual(D.NEW_LINE_STYLE, "Line 4")
        self.assertEqual(D.EXISTING_LINE_STYLE, "Line 2")

    def test_prv_and_cap_not_recentered(self):
        self.assertNotIn("prv", D.CENTER_BY_BOX)
        self.assertNotIn("cap", D.CENTER_BY_BOX)
        self.assertIn("equipment", D.CENTER_BY_BOX)


class Fallbacks(unittest.TestCase):

    def test_equipment_three_lines_rotated(self):
        segs = D.fallback_segments({"role": "equipment", "x": 10.0, "y": 5.0,
                                    "rot": 90})
        self.assertEqual(len(segs), 3)
        for s in segs:
            self.assertAlmostEqual(s[0], s[2], places=6)       # vertical
        xs = sorted(round(s[0], 3) for s in segs)
        self.assertEqual(xs, [9.44, 10.0, 10.56])

    def test_cap_on_insertion_point(self):
        segs = D.fallback_segments({"role": "cap", "x": 10.15, "y": 0.0,
                                    "ix": 10.0, "iy": 0.0, "rot": 90})
        self.assertEqual(len(segs), 1)
        self.assertAlmostEqual(segs[0][0], 10.0)
        self.assertAlmostEqual(segs[0][2], 10.0)

    def test_valves_and_meter(self):
        self.assertEqual(len(D.fallback_segments({"role": "iso", "x": 0,
                                                  "y": 0, "rot": 0})), 4)
        self.assertEqual(len(D.fallback_segments({"role": "prv", "x": 0,
                                                  "y": 0, "rot": 0})), 7)
        self.assertEqual(D.fallback_segments({"role": "meter", "x": 0,
                                              "y": 0}), [])

    def test_prv_reads_as_prv(self):
        # Colin 2026-12-21: the fallback PRV is the RJA family, a V from
        # the bowtie center to a bar with a half circle dome, not a stem
        # and bar (read as a gate valve handwheel)
        segs = D.fallback_segments({"role": "prv", "x": 0, "y": 0, "rot": 0})
        self.assertIn((0.0, 0.0, -D._PRV_DOME_R, D._PRV_DOME_Y), segs)
        self.assertIn((0.0, 0.0, D._PRV_DOME_R, D._PRV_DOME_Y), segs)
        self.assertNotIn((0.0, 0.0, 0.0, D._VALVE_HALF_T + 0.4), segs)
        arcs = D.fallback_arcs({"role": "prv", "x": 0, "y": 0, "rot": 0})
        self.assertEqual(len(arcs), 1)
        cx, cy, r, a0, a1 = arcs[0]
        self.assertAlmostEqual(cx, 0.0)
        self.assertAlmostEqual(cy, D._PRV_DOME_Y)
        self.assertAlmostEqual(r, D._PRV_DOME_R)
        self.assertAlmostEqual(a1 - a0, math.pi)
        self.assertEqual(D.fallback_arcs({"role": "iso", "x": 0, "y": 0}), [])

    def test_prv_dome_turns_with_a_drop(self):
        # on a vertical drop (rot 90) the dome sits to the left of the pipe
        cx, cy, r, a0, a1 = D.fallback_arcs({"role": "prv", "x": 5.0,
                                             "y": 2.0, "rot": 90})[0]
        self.assertAlmostEqual(cx, 5.0 - D._PRV_DOME_Y)
        self.assertAlmostEqual(cy, 2.0)
        self.assertAlmostEqual(a0, math.pi / 2.0)

    def test_text_value(self):
        self.assertEqual(D.text_value({"lines": ["RTU-1", "180 MBH"]}),
                         "RTU-1\r180 MBH")


class LayoutFeedsDraw(unittest.TestCase):
    """Every primitive the layout makes is one the draw layer knows."""

    def test_g3c_prims(self):
        f = open(os.path.join(HERE, "_fixtures", "oneline_g3c.json"))
        try:
            snap = json.load(f)
        finally:
            f.close()
        out = L.layout(S.build(snap))
        roles = dict(D.SYMBOL_FAMILIES)
        for p in out["prims"]:
            self.assertIn(p["t"], ("line", "text", "symbol"))
            if p["t"] == "symbol":
                self.assertIn(p["role"], roles)
                self.assertIn(p.get("rot") or 0, (0, 90, 180, 270))
            if p["t"] == "text":
                self.assertIn(p["align"], ("center", "left"))
        caps = [p for p in out["prims"] if p["t"] == "symbol"
                and p["role"] == "cap"]
        self.assertTrue(caps and "ix" in caps[0])

    def _g3c(self):
        f = open(os.path.join(HERE, "_fixtures", "oneline_g3c.json"))
        try:
            return S.build(json.load(f))
        finally:
            f.close()

    def test_symbols_follow_their_pipe(self):
        # Colin 2026-12-21: valves, PRVs and equipment on existing pipe draw
        # thin like the pipe; on new pipe, heavy as before
        out = L.layout(self._g3c())
        syms = [p for p in out["prims"] if p["t"] == "symbol"
                and p["role"] not in ("squiggle",)]
        self.assertTrue(syms)
        self.assertTrue(all(p.get("new") is True for p in syms))
        sch = self._g3c()
        for seg in sch["segments"].values():
            seg["is_existing"] = True
        out = L.layout(sch)
        on_pipe = [p for p in out["prims"] if p["t"] == "symbol"
                   and p["role"] in ("prv", "iso", "ansul", "equipment",
                                     "cap")]
        self.assertTrue(on_pipe)
        self.assertTrue(all(p.get("new") is False for p in on_pipe))
        prv = [p for p in on_pipe if p["role"] == "prv"]
        self.assertTrue(prv)


if __name__ == "__main__":
    unittest.main()
