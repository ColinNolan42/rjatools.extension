# -*- coding: utf-8 -*-
"""Tests for the open main end check in hvac_graph (Colin, 2026-12-23, TB-M01
exhaust mains 3692498 and 3697726, which the report called capped).

Plain CPython: python _test_open_end.py
"""
import unittest

import _test_ceiling_fan as stubs    # stubs the Revit API, then imports hvac_graph

HG = stubs.HG
END, CURVE = HG.ConnectorType.End, HG.ConnectorType.Curve


class _C(object):
    def __init__(self, kind, joined):
        self.ConnectorType, self.IsConnected = kind, joined


class _Duct(object):
    def __init__(self, *conns):
        self.ConnectorManager = type('CM', (), {'Connectors': conns})()


class _Broken(object):
    @property
    def ConnectorManager(self):
        raise RuntimeError('unreadable')


class TestOpenEnd(unittest.TestCase):
    def setUp(self):
        self._is_duct = HG.is_duct
        HG.is_duct = lambda e: isinstance(e, _Duct)

    def tearDown(self):
        HG.is_duct = self._is_duct

    def test_end_and_curve_differ(self):
        self.assertNotEqual(END, CURVE)

    def test_open_end(self):
        self.assertTrue(HG.duct_has_open_end(
            _Duct(_C(END, True), _C(CURVE, True), _C(END, False))))

    def test_capped_or_joined_both_ends(self):
        self.assertFalse(HG.duct_has_open_end(_Duct(_C(END, True), _C(END, True))))

    def test_an_unjoined_side_connector_is_not_an_end(self):
        self.assertFalse(HG.duct_has_open_end(_Duct(_C(END, True), _C(CURVE, False))))

    def test_unreadable_is_not_open(self):
        self.assertFalse(HG.duct_has_open_end(_Broken()))

    def test_only_mains_feeding_a_terminal(self):
        opened = _Duct(_C(END, True), _C(END, False))
        closed = _Duct(_C(END, True), _C(END, True))
        nodes = {1: opened, 2: closed, 3: opened, 4: opened, 5: object()}
        kids = {1: [5], 2: [5], 3: [], 4: [5]}
        down = {1: {9}, 2: {9}, 3: {9}, 4: set(), 5: {9}}
        # 3 ends there (nothing past it), 4 feeds no terminal (gray already)
        self.assertEqual(HG.open_main_ends(down, nodes, kids), [1])

    def test_text(self):
        t = HG.open_end_text(3692498, 'Exhaust Air', '12"x12"')
        self.assertTrue(t.startswith(
            'WARNING: duct 3692498 (Exhaust Air 12"x12") has an open end. Cap it.'))
        import duct_perf_console
        plain = duct_perf_console.plain('warn', t)
        self.assertIn('has an open end. Add an end cap.', ' '.join(str(x) for x in plain))
        self.assertIn('(size unread)', HG.open_end_text(1, None, None))


if __name__ == '__main__':
    unittest.main()
