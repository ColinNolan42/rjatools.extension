# -*- coding: utf-8 -*-
"""Ducts are numbered from the unit out (Colin, 2026-12-23).

Plain CPython: python _test_outward_order.py
"""
import unittest

import _test_ceiling_fan as stubs    # stubs the Revit API, then imports hvac_graph

HG = stubs.HG

# unit 1: return 50 (listed first), supply main 10 with taps 23 (far), 21
# (near), 22 (mid, not found in id order) and its end 30, a tee: 32 carries on
# to two grilles, 31 is the branch.
KIDS = {1: [50, 10], 10: [23, 21, 30, 22], 21: [41], 22: [42], 23: [43],
        30: [32, 31], 31: [44], 32: [45, 46]}
DOWN = {50: {90}, 10: {1, 2, 3, 4, 5, 6}, 21: {1}, 22: {2}, 23: {3},
        30: {4, 5, 6}, 31: {4}, 32: {5, 6}, 45: {5}, 46: {6}}
AT = {21: 2.0, 22: 9.0, 23: 20.0}


class TestOutward(unittest.TestCase):
    def setUp(self):
        self._saved = (HG.is_duct, HG.is_equipment, HG._branch_sys_class)
        HG.is_duct = lambda e: e == 'duct'
        HG.is_equipment = lambda e: e == 'unit'
        HG._branch_sys_class = lambda c, n, k: {
            50: 'Return Air', 10: 'Supply Air'}.get(c)
        self.nodes = dict((n, 'x') for n in range(100))
        self.nodes.update({1: 'unit', 10: 'duct'})

    def tearDown(self):
        HG.is_duct, HG.is_equipment, HG._branch_sys_class = self._saved

    def walk(self, positions, roots=(1,), kids=KIDS):
        return HG.outward_order(list(roots), self.nodes, kids, DOWN, positions)

    def test_supply_first_taps_by_distance_branch_before_main(self):
        self.assertEqual(self.walk(lambda d, p: AT if p == 1 else {}), [
            1, 10, 21, 41, 22, 42, 23, 43, 30, 31, 44, 32, 45, 46, 50])

    def test_unread_positions_still_take_branches_first(self):
        out = self.walk(lambda d, p: {})
        self.assertEqual(out[:8], [1, 10, 21, 41, 22, 42, 23, 43])
        self.assertEqual(len(out), len(set(out)))

    def test_shared_duct_is_listed_once(self):
        kids = dict(KIDS)
        kids[2] = [10]
        out = self.walk(lambda d, p: AT, (1, 2), kids)
        self.assertEqual(out.count(10), 1)


if __name__ == '__main__':
    unittest.main()
