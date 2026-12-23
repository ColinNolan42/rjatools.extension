# -*- coding: utf-8 -*-
"""One duct numbering for the console, the sheet table and the plan circles,
and no mark lost in silence (Colin, 2026-12-23, Cliff House).

Plain CPython: python _test_duct_numbers.py
"""
import unittest

import _test_duct_perf_sheet as stubs    # stubs the Revit API

rd, dpc = stubs.rd, stubs.dpc


class _DR(object):
    def __init__(self, cfm, area=1.0):
        self.cfm, self.area_ft2 = cfm, area


class _Param(object):
    def __init__(self, kind='String', read_only=False, takes=True):
        self.StorageType, self.IsReadOnly = kind, read_only
        self.takes, self.value = takes, None

    def Set(self, v):
        if self.takes:
            self.value = v
        return self.takes


class _Inst(object):
    Id = 77

    def __init__(self, param):
        self.param = param

    def LookupParameter(self, name):
        return self.param if name == 'Label' else None


class _Doc(object):
    def __init__(self, param=None, boom=False):
        self.inst, self.boom, self.deleted = _Inst(param), boom, []
        self.Create = self

    def NewFamilyInstance(self, pt, sym, view):
        if self.boom:
            raise RuntimeError('cannot place here')
        return self.inst

    def Delete(self, i):
        self.deleted.append(i)


class _View(object):
    Id = 5


class TestOrder(unittest.TestCase):
    def test_worst_first_and_ties_keep_id_order(self):
        items = [('GREEN', _DR(300), 'g'), ('PURPLE', _DR(200), 'p2'),
                 ('RED', _DR(500), 'r1'), ('YELLOW', _DR(900), 'y'),
                 ('PURPLE', _DR(100), 'p1'), ('RED', _DR(800), 'r0'),
                 ('RED', _DR(500), 'r2'), ('GRAY', _DR(0, 0.0), 'x')]
        self.assertEqual([i[2] for i in dpc.flag_order(items)],
                         ['r0', 'r1', 'r2', 'y', 'p1', 'p2', 'g', 'x'])


class TestPlaceMark(unittest.TestCase):
    def setUp(self):
        self.notes = notes = []
        self._saved = (rd.TextNote, rd.TextNoteOptions)
        rd.TextNote = type('TN', (), {'Create': staticmethod(
            lambda doc, vid, pt, text, opts: notes.append(text))})
        rd.TextNoteOptions = lambda tid: tid

    def tearDown(self):
        rd.TextNote, rd.TextNoteOptions = self._saved

    def mark(self, doc, text='3', sym=object(), tid=9):
        return rd.place_mark(doc, _View(), None, text, sym, tid)

    def test_circle(self):
        p = _Param()
        self.assertEqual(self.mark(_Doc(p)), (True, None))
        self.assertEqual((p.value, self.notes), ('3', []))

    def test_integer_label(self):
        p = _Param('Integer')
        self.assertEqual(self.mark(_Doc(p)), (True, None))
        self.assertEqual(p.value, 3)

    def test_unusable_label_falls_back_and_leaves_no_blank_circle(self):
        for param, text in ((None, '3'), (_Param(read_only=True), '3'),
                            (_Param('Integer'), 'R'), (_Param(takes=False), '3')):
            del self.notes[:]
            doc = _Doc(param)
            ok, why = self.mark(doc, text)
            self.assertTrue(ok and why)
            self.assertEqual((doc.deleted, self.notes), ([77], ['(%s)' % text]))

    def test_refused_circle_falls_back(self):
        ok, why = self.mark(_Doc(boom=True))
        self.assertTrue(ok)
        self.assertIn('cannot place here', why)
        self.assertEqual(self.notes, ['(3)'])

    def test_no_family_is_plain_text(self):
        self.assertEqual(self.mark(_Doc(), sym=None), (True, None))

    def test_nothing_placed_says_why(self):
        ok, why = self.mark(_Doc(boom=True), tid=None)
        self.assertFalse(ok)
        self.assertIn('cannot place here', why)


class TestLimits(unittest.TestCase):
    def test_velocity_and_friction_print_rounded_up(self):
        import vav_checks
        up = vav_checks.round_up_text
        self.assertEqual(up(0.08023, 3), '0.081')      # Cliff House 12x12
        self.assertEqual(up(0.0801, 3), '0.081')
        self.assertEqual(up(0.08, 3), '0.080')         # at the limit
        self.assertEqual(up(0.05, 3), '0.050')
        self.assertEqual(up(0.152, 3), '0.152')
        self.assertEqual(up(0.0, 3), '0.000')
        self.assertEqual(up(800.3, 0), '801')
        self.assertEqual(up(800.0, 0), '800')
        self.assertEqual(up(8000.0 / (64 * 30 / 144.0), 0), '600')
        self.assertEqual(up(600.0000001, 0), '600')    # float error only

    def test_a_duct_over_its_limit_never_prints_the_limit(self):
        import vav_checks
        for limit, places in ((0.08, 3), (0.05, 3), (0.3, 3), (800.0, 0), (2000.0, 0)):
            for over in (1.00001, 1.0005, 1.004):
                shown = float(vav_checks.round_up_text(limit * over, places))
                self.assertGreater(shown, limit)
            self.assertAlmostEqual(
                float(vav_checks.round_up_text(limit, places)), limit)


class TestWords(unittest.TestCase):
    def test_unplaced(self):
        t = dpc.unplaced_text([('3', 101, 'why'), ('R', 102, 'x')], 'M101')
        self.assertIn('3 on element 101 (why); R on element 102 (x)', t)
        g, s, _e = dpc.plain('warn', t)
        self.assertEqual(g, dpc.MODEL)
        self.assertIn('2 numbers are missing on the plan', s)

    def test_circle_not_used(self):
        g, s, _e = dpc.plain('note', 'NOTE: the RJA keynote circle was not used (the '
                             'family is not loaded); the plan numbers are plain text.')
        self.assertEqual(g, dpc.INFO)
        self.assertIn('plain text', s)


if __name__ == '__main__':
    unittest.main()
