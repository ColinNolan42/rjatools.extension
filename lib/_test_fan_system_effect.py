# -*- coding: utf-8 -*-
"""CPython tests for fan_system_effect.py (Colin, 2026-10-29). No Revit.

Expected values are hand calculations from the 2001 ASHRAE Fundamentals (SI)
equations and table cells read off the rendered pages: Eq. 36 (p. 34.12),
Eq. 37 (p. 34.13), SR7-5 to SR7-12 (p. 34.66 to 34.68), ED7-2 (p. 34.48),
ER7-1 (p. 34.60). The Duct Performance dialog's XAML and _settings_result
are pulled out of script.py as text, the way _test_critical_path does.

Run:  python lib\\_test_fan_system_effect.py
"""
import io
import os
import re
import sys
import unittest
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import fan_system_effect as F  # noqa: E402
import vav_checks              # noqa: E402

SCRIPT = os.path.join(os.path.dirname(HERE), 'Developer Tools.tab', 'Performance.panel',
                      'Duct Performance.pushbutton', 'script.py')
# The engine moved to lib/duct_perf_run.py (2026-11-12); read both files.
ENGINE = os.path.join(HERE, 'duct_perf_run.py')

M_PER_FT = 0.3048


class MeasuredDistanceTest(unittest.TestCase):
    """A distance short of its limit never prints as the limit (Colin,
    2026-12-23, Cliff House elbow 4410002)."""

    def test_rounds_down(self):
        for v, want in ((2.97, 2.9), (3.0, 3.0), (2.9999999, 3.0), (4.29, 4.2), (0.0, 0.0)):
            self.assertAlmostEqual(F.floor_to(v), want)
        self.assertAlmostEqual(F.floor_to(0.498, 2), 0.49)

    def test_warning_does_not_contradict_itself(self):
        text = F.cabinet_warn_text('return inlet', 7, 2.97, 12.0, False, 383.0)
        self.assertIn('is 2.9 ft from the return inlet; recommended: at least 3.0 ft', text)

    def test_past_a_limit_rounds_up(self):
        self.assertEqual(F.l_text(5.04, unit=True, past=True), '5.1 ft')
        self.assertEqual(F.l_text(5.04, unit=True), '5.0 ft')


class EffectiveLengthTest(unittest.TestCase):
    def test_eq37_at_or_below_13_mps(self):
        # 24 x 24 in. = 4 ft2 = 371,612 mm2, sqrt 609.6 mm; Le = 609.6 / 350 m
        le, eq = F.effective_duct_length_ft(4.0, 1000.0)
        self.assertEqual(eq, 'Eq. 37')
        self.assertAlmostEqual(le, 609.6 / 350.0 / M_PER_FT, places=6)
        self.assertAlmostEqual(le, 5.714, places=3)

    def test_eq36_above_13_mps(self):
        # 3000 fpm = 15.24 m/s; Le = 15.24 x 609.6 / 4500 m
        le, eq = F.effective_duct_length_ft(4.0, 3000.0)
        self.assertEqual(eq, 'Eq. 36')
        self.assertAlmostEqual(le, 15.24 * 609.6 / 4500.0 / M_PER_FT, places=6)

    def test_split_is_13_mps(self):
        at = 13.0 / 0.00508                     # 2559 fpm
        self.assertEqual(F.effective_duct_length_ft(4.0, at)[1], 'Eq. 37')
        self.assertEqual(F.effective_duct_length_ft(4.0, at + 1.0)[1], 'Eq. 36')


class OutletTest(unittest.TestCase):
    def test_dwdi_worst_position_at_zero_length(self):
        # Ab/Ao 0.5, L/Le 0: A 2.20, B 3.60, C 3.80, D 3.20 -> C governs
        c, pos, key, notes = F.outlet_c('DWDI', 0.5, 0.0)
        self.assertAlmostEqual(c, 3.80)
        self.assertEqual((pos, key), ('C', 'SR7-11'))
        self.assertEqual(notes, [])

    def test_swsi_tables(self):
        # SWSI Ab/Ao 0.4, L/Le 0: A 3.20, B 3.80, C 5.50, D 5.50 -> C (first)
        c, pos, key, _n = F.outlet_c('SWSI', 0.4, 0.0)
        self.assertAlmostEqual(c, 5.50)
        self.assertEqual(key, 'SR7-7')

    def test_interpolates_between_columns(self):
        # DWDI Ab/Ao 0.5 at L/Le 0.06, half way 0.00 to 0.12:
        # A 2.00, B 3.25, C 3.50, D 2.95 -> 3.50
        c, pos, _k, _n = F.outlet_c('DWDI', 0.5, 0.06)
        self.assertAlmostEqual(c, 3.50)
        self.assertEqual(pos, 'C')

    def test_zero_from_le_on_without_clamp_note(self):
        for x in (1.0, 3.0, 25.0):
            c, _p, _k, notes = F.outlet_c('DWDI', 0.5, x)
            self.assertEqual(c, 0.0, x)
            self.assertEqual(notes, [], x)

    def test_unknown_fan_type_takes_default_and_says_so(self):
        c, _p, key, notes = F.outlet_c('AXIAL', 0.5, 0.0)
        self.assertEqual(key, 'SR7-11')
        self.assertTrue(any('unknown' in n for n in notes))

    def test_outlet_effect_reasonable_loss_not_high(self):
        # Colin, 2026-11-02: judged on the loss, not C. C 3.80 at 1000 fpm is
        # 3.80 x 0.0623 = 0.237 in. wc, under 0.5: priced, not GRAY.
        r = F.outlet_effect('DWDI', 0.5, 4.0, 4000.0, 0.0)
        self.assertAlmostEqual(r['v_fpm'], 1000.0)
        self.assertAlmostEqual(r['c'], 3.80)
        self.assertAlmostEqual(r['loss'], 3.80 * (1000.0 / 4005.0) ** 2)
        self.assertFalse(r['high'])
        self.assertIsNone(r['fix_ft'])
        # Le 5.71 ft is shown rounded up like the lengths asked for (5.8)
        self.assertEqual(F.basis_text(r), 'SR7-11 pos C, L 0.0 / Le 5.8 ft')
        # one round up, a 0.01 ft tolerance (TB-M01: Le 4.206 -> 4.2, half 2.103 -> 2.1)
        self.assertEqual((F._ceil_step(4.206), F._ceil_step(2.103), F._ceil_step(2.12)),
                         (4.2, 2.1, 2.2))

    def test_outlet_effect_high_and_fix_length(self):
        # 2000 fpm: 3.80 x 0.2494 = 0.948 in. wc, GRAY. The fix is where the
        # worst of A to D drops under 0.5 / 0.2494 = 2.00.
        r = F.outlet_effect('DWDI', 0.5, 4.0, 8000.0, 0.0)
        self.assertTrue(r['high'])
        fx = r['fix_ft']
        self.assertIsNotNone(fx)
        self.assertLess(F.outlet_effect('DWDI', 0.5, 4.0, 8000.0, fx)['loss'], 0.5)
        self.assertGreaterEqual(F.outlet_effect('DWDI', 0.5, 4.0, 8000.0, fx - 0.1)['loss'], 0.5)
        txt = F.high_text(r, 'supply outlet', 921)
        self.assertTrue(txt.startswith('GRAY: System Effect Pressure Loss too high'))
        # names the elbow and its distance from the unit (Colin, 2026-11-02)
        self.assertIn('at elbow 921, 0.0 ft from the supply outlet, 0.948 in. wc', txt)
        self.assertIn('increase length of duct to %.1f ft' % fx, txt)
        self.assertIn('SR7-11', txt)
        self.assertIn('0.5 in. wc or more', txt)

    def test_pv_of_is_used(self):
        r = F.outlet_effect('DWDI', 0.5, 4.0, 4000.0, 0.0, pv_of=lambda v: 0.2)
        self.assertAlmostEqual(r['loss'], 0.76)
        self.assertTrue(r['high'])

    def test_outlet_effect_past_le_is_zero(self):
        r = F.outlet_effect('DWDI', 0.5, 4.0, 4000.0, 6.0)
        self.assertEqual(r['c'], 0.0)
        self.assertFalse(r['high'])
        self.assertIsNone(r['fix_ft'])

    def test_reasonable_c_not_high(self):
        # Ab/Ao 1.0, L/Le 0.5: A 0.18, B 0.23, C 0.26, D 0.22 -> 0.26
        le, _eq = F.effective_duct_length_ft(4.0, 1000.0)
        r = F.outlet_effect('DWDI', 1.0, 4.0, 4000.0, 0.5 * le)
        self.assertAlmostEqual(r['c'], 0.26)
        self.assertFalse(r['high'])


class InletTest(unittest.TestCase):
    def test_ed7_2_cells(self):
        self.assertAlmostEqual(F.inlet_c(True, 1.5, 0.0)[0], 1.10)
        self.assertAlmostEqual(F.inlet_c(True, 1.0, 2.0)[0], 0.67)
        self.assertAlmostEqual(F.inlet_c(True, 3.0, 10.0)[0], 0.22)

    def test_er7_1_cells(self):
        self.assertAlmostEqual(F.inlet_c(False, 1.0, 2.0)[0], 0.67)
        self.assertAlmostEqual(F.inlet_c(False, 0.5, 0.0)[0], 2.50)
        self.assertEqual(F.inlet_c(False, 1.0, 2.0)[1], 'ER7-1')

    def test_unreadable_radius_takes_smallest_row(self):
        c, key, r_used, notes = F.inlet_c(True, None, 0.0)
        self.assertAlmostEqual(c, 1.80)
        self.assertEqual((key, r_used), ('ED7-2', 0.5))
        self.assertTrue(any('conservative' in n for n in notes))

    def test_long_run_reads_the_floor_without_clamp_note(self):
        c, _k, _r, notes = F.inlet_c(True, 1.5, 40.0)
        self.assertAlmostEqual(c, 0.33)
        self.assertEqual(notes, [])

    def test_mitered_radius_clamps_with_note(self):
        _c, _k, _r, notes = F.inlet_c(False, 0.1, 0.0)
        self.assertTrue(any(n.endswith('(table edge)') for n in notes), notes)

    def test_floor_ratio(self):
        self.assertEqual(F.floor_ratio('ED7-2', 1.0), 5.0)
        self.assertEqual(F.floor_ratio('ED7-2', 0.6), 5.0)
        self.assertEqual(F.floor_ratio('ER7-1', 2.0), 5.0)
        self.assertEqual(F.zero_ratio('SR7-10'), 1.0)

    def test_inlet_effect_floor_length_and_reasonable_loss(self):
        # 24 in. round, r/D 1.0, elbow on the inlet: C 1.20, floor 0.33 at 5 D
        # = 10 ft. At 1000 fpm 1.20 x 0.0623 = 0.075 in. wc: not GRAY.
        r = F.inlet_effect(True, 24.0, 24.0, 3.1416, 3141.6, 0.0)
        self.assertAlmostEqual(r['c'], 1.20)
        self.assertFalse(r['high'])
        self.assertAlmostEqual(r['floor_ft'], 10.0)
        self.assertAlmostEqual(r['floor_c'], 0.33)
        self.assertAlmostEqual(r['v_fpm'], 1000.0)
        self.assertEqual(F.basis_text(r), 'ED7-2 r/D 1.00, L 0.0 ft, D 24 in')

    def test_inlet_effect_high_and_fix_length(self):
        # 3000 fpm: Pv 0.561, 1.20 x 0.561 = 0.673 in. wc, GRAY. Under 0.5
        # once C < 0.891: L/D 2 x 0.309 / 0.53 = 1.166, 2.33 ft, up to 2.4 ft.
        r = F.inlet_effect(True, 24.0, 24.0, 3.1416, 9424.8, 0.0)
        self.assertTrue(r['high'])
        self.assertAlmostEqual(r['fix_ft'], 2.4)
        txt = F.high_text(r, 'return inlet', 1002)
        self.assertIn('elbow 1002, 0.0 ft from the return inlet', txt)
        self.assertIn('increase length of duct to 2.4 ft', txt)
        self.assertIn('ED7-2', txt)

    def test_inlet_effect_at_two_diameters(self):
        r = F.inlet_effect(False, 24.0, 36.0, 4.0, 4000.0, 4.0)   # r/H 1.5, L/H 2.0
        self.assertAlmostEqual(r['c'], 0.57)
        self.assertFalse(r['high'])


class SwirlTest(unittest.TestCase):
    """Elbows turning in different planes within 6 Dh (Colin, 2026-11-02)."""

    def test_window_is_six_hydraulic_diameters(self):
        self.assertEqual(F.SWIRL_DH, 6.0)
        self.assertAlmostEqual(F.swirl_window_ft(6.0), 3.0)

    def test_planes(self):
        self.assertTrue(F.planes_differ((0, 1, 0), (1, 0, 0)))
        self.assertFalse(F.planes_differ((1, 0, 0), (1, 0, 0)))
        self.assertFalse(F.planes_differ((1, 0, 0), (-1, 0, 0)))   # same plane, other way round
        self.assertFalse(F.planes_differ((1, 0, 0), (0.999, 0.045, 0)))

    def test_pair_is_the_first_two_in_different_planes(self):
        elbows = [(1, 0.4, (0, 1, 0)), (2, 0.9, (1, 0, 0)), (3, 2.0, (1, 0, 0))]
        a, b = F.swirl_pair(elbows)
        self.assertEqual((a[0], b[0]), (1, 2))
        self.assertIsNone(F.swirl_pair([(1, 0.4, (1, 0, 0)), (2, 0.9, (1, 0, 0))]))
        self.assertIsNone(F.swirl_pair([(1, 0.4, None), (2, 0.9, (1, 0, 0))]))
        self.assertIsNone(F.swirl_pair([(1, 0.4, (0, 1, 0))]))

    def test_text_inlet_and_outlet(self):
        pair = ((5731293, 0.394, (0, 1, 0)), (5731211, 0.867, (1, 0, 0)))
        inlet = F.swirl_text(F.INLET, 'exhaust inlet', pair, 3.0, 6.0)
        self.assertTrue(inlet.startswith('RED: Inlet swirl at the exhaust inlet: elbows '
                                         '5731293 (0.3 ft) and 5731211 (0.8 ft)'))
        self.assertIn('Fig. 12', inlet)
        outlet = F.swirl_text(F.OUTLET, 'supply outlet', pair, 3.0, 6.0)
        self.assertTrue(outlet.startswith('RED: Close-coupled elbows at the supply outlet'))
        self.assertNotIn('swirl', outlet.lower())

    def test_double_elbow_text(self):
        els = [(3650557, 1.5, None), (3650577, 1.8, (1, 0, 0)), (3650600, 3.0, None)]
        t = F.double_elbow_text('supply outlet', els, 8.0, 16.0)
        self.assertTrue(t.startswith('WARNING: Double bend at the supply outlet: elbows '
                                     '3650557 (1.5 ft) and 3650577 (1.8 ft) follow each '
                                     'other within 6 Dh (8.0 ft, Dh 16 in.) of the fan.'))
        self.assertIn('not priced', t)
        self.assertIn('Best practice: avoid a double bend at a fan connection.', t)

    def test_method_names_the_double_bend(self):
        m, _a = F.method_lines(F.default_settings())
        self.assertIn('same plane a double bend WARNING', m)

    def test_damper_window_text(self):
        t = F.damper_window_text('supply outlet', 3695798,
                                 'RJA - Fire Damper - Rectangular', 1.0, 4.8, 'Le')
        self.assertEqual(t, 'WARNING: Damper in the fan clearance at the supply outlet: '
                            'RJA - Fire Damper - Rectangular 3695798 at 1.0 ft is inside '
                            'Le (4.8 ft). The fan system effect counts straight duct only, '
                            'so the damper\'s length is not part of L, and the damper\'s '
                            'added loss this close to the fan is not priced, so the true '
                            'loss is higher than shown. Best practice: place dampers past '
                            'Le from a fan connection.')
        self.assertEqual(F.DAMPER_KINDS, ('damper', 'zone_damper', 'fire_damper', 'backdraft'))

    def test_method_names_the_damper_warning(self):
        m, _a = F.method_lines(F.default_settings())
        self.assertIn('A damper within the fan system effect window of a unit connection '
                      'is a WARNING; its length is not counted in L', m)


class SettingsTest(unittest.TestCase):
    def test_defaults(self):
        d = F.default_settings()
        self.assertEqual(d, {'on': True, 'fan_type': 'DWDI', 'blast_ratio': 0.5,
                             'velocity_basis': 'default', 'fan_fpm': 1500.0})
        self.assertEqual(F.HIGH_LOSS_INWC, 0.5)
        self.assertFalse(hasattr(F, 'HIGH_C'))
        self.assertFalse(hasattr(F, 'RED_C'))
        self.assertFalse(hasattr(F, 'WINDOW_FT'))    # fixed window dropped

    def test_scope_fan_velocity(self):
        # Colin, 2026-11-11: Exhaust System 1000 fpm, every other Scope 1500
        self.assertEqual(F.scope_fan_fpm('exhaust'), 1000.0)
        for sc in ('rtu', 'vav', 'vavbox', 'fancoil', None):
            self.assertEqual(F.scope_fan_fpm(sc), 1500.0)
        self.assertEqual(F.default_settings('exhaust')['fan_fpm'], 1000.0)
        self.assertEqual(F.default_settings('rtu')['fan_fpm'], 1500.0)

    def test_method_prints_the_fan_velocity_used(self):
        m, _a = F.method_lines(F.default_settings('exhaust'))
        self.assertIn('the larger of the fan velocity, 1000 fpm, and the connection', m)
        m, _a = F.method_lines(dict(F.default_settings(), fan_fpm=1750.0))
        self.assertIn('the larger of the fan velocity, 1750 fpm, and the connection', m)
        self.assertNotIn('default fan velocity, 2000', m)

    def test_inlet_window_is_the_floor_distance(self):
        # every ED7-2 / ER7-1 row floors at the 5.0 column: 5 D, 5 H
        self.assertAlmostEqual(F.inlet_window_ft(True, 24.0), 10.0)
        self.assertAlmostEqual(F.inlet_window_ft(False, 18.0), 7.5)

    def test_inlet_effect_within_flag(self):
        self.assertTrue(F.inlet_effect(True, 24.0, 24.0, 3.1416, 3141.6, 9.9)['within'])
        self.assertFalse(F.inlet_effect(True, 24.0, 24.0, 3.1416, 3141.6, 10.0)['within'])

    def test_connection_role_hook(self):
        # today: by classification
        self.assertEqual(F.connection_role('Supply Air'), F.OUTLET)
        self.assertEqual(F.connection_role('Return Air'), F.INLET)
        self.assertEqual(F.connection_role('Exhaust Air'), F.INLET)
        self.assertIsNone(F.connection_role('Outside Air'))
        self.assertIsNone(F.connection_role(None))
        # the exhaust fan hook: a known direction wins
        self.assertEqual(F.connection_role('Exhaust Air', 'out'), F.OUTLET)
        self.assertEqual(F.connection_role('Exhaust Air', 'in'), F.INLET)
        self.assertEqual(F.where_text('Exhaust Air', F.OUTLET), 'exhaust outlet')
        self.assertEqual(F.where_text('Supply Air', F.OUTLET), 'supply outlet')

    def test_method_lines_and_dwdi_assumption(self):
        m, a = F.method_lines({'on': True, 'fan_type': 'DWDI', 'blast_ratio': 0.5})
        self.assertIn('SR7-9 to SR7-12', m)
        self.assertIn('charged once, as the larger of the fan system effect', m)
        self.assertIn('At an inlet: the connection velocity on a cabinet unit (RTU, AHU, '
                      'furnace, fan coil), the fan sits past the filter and coil, with at '
                      'least 3 D of straight duct before the first elbow; closer, the air '
                      'speeds up toward the fan and the loss, proportional to velocity '
                      'pressure, may be understated at the opening velocity; a WARNING says '
                      'so; on '
                      'exhaust fans (inline, roof), where the duct meets the fan, the larger '
                      'of the fan velocity and the connection velocity.', m)
        self.assertEqual(F.velocity_clause(812.4, 812.4, False, cabinet=True),
                         'at the 812 fpm connection velocity (cabinet inlet, the fan sits past '
                         'the filter and coil)')
        # the tap caveat once in METHOD (Colin, 2026-11-11)
        self.assertEqual(m.count(F.TAP_AS_ELBOW_CAVEAT), 1)
        self.assertIn('in the plane of the turn', m)
        self.assertEqual(len(a), 1)
        self.assertTrue(a[0].startswith('ASSUMPTION'))
        self.assertIn('SWSI', a[0])
        self.assertIn('DWDI', a[0])
        m2, a2 = F.method_lines({'on': True, 'fan_type': 'SWSI', 'blast_ratio': 0.7})
        self.assertIn('SR7-5 to SR7-8', m2)
        self.assertIn('0.70', m2)
        self.assertEqual(a2, [])
        self.assertNotIn('adapter', m)
        self.assertIn('their length counted', m)
        self.assertIn('r/H 1.0', m)
        m3, a3 = F.method_lines({'on': False})
        self.assertIn('not included', m3)
        self.assertEqual(a3, [])
        # Colin, 2026-11-03: no duct pick; 5 D RED and the velocity basis named
        self.assertNotIn('duct pick', m.lower())
        self.assertIn('under 2 H', m)
        self.assertIn('the larger of the fan velocity, 1500 fpm', m)   # basis missing: default
        m4, _a4 = F.method_lines(dict(F.default_settings(), velocity_basis='connection'))
        self.assertIn('the connection velocity, cfm over the unit connector', m4)
        self.assertNotIn('default fan velocity', m4)


class VelocityBasisTest(unittest.TestCase):
    """Colin, 2026-11-03: the larger of a default fan velocity and the
    connection velocity, or the connection alone."""

    def test_design_velocity(self):
        d = F.default_settings()
        self.assertEqual(F.design_velocity(d, 1031.0), (1500.0, True))
        self.assertEqual(F.design_velocity(d, 2400.0), (2400.0, False))
        self.assertEqual(F.design_velocity(d, 3000.0), (3000.0, False))
        self.assertEqual(F.design_velocity(dict(d, fan_fpm=800.0), 1031.0), (1031.0, False))
        conn = dict(d, velocity_basis='connection')
        self.assertEqual(F.design_velocity(conn, 1031.0), (1031.0, False))
        self.assertEqual(F.design_velocity(None, 1031.0), (1031.0, False))

    def test_parse_fan_fpm(self):
        self.assertEqual(F.parse_fan_fpm('2500'), (2500.0, None))
        for bad in ('0', '-1', 'abc', '', 'nan'):
            v, err = F.parse_fan_fpm(bad)
            self.assertIsNone(v, bad)
            self.assertTrue(err, bad)

    def test_outlet_at_fan_velocity(self):
        # 2000 cfm through a 20x14 connection (1.944 ft2, 1029 fpm), elbow at 0.
        # At 2500 fpm Pv = (2500/4005)^2 = 0.3897; DWDI Ab/Ao 0.5 L 0 C 3.80.
        a = 20.0 * 14.0 / 144.0
        base = F.outlet_effect('DWDI', 0.5, a, 2000.0, 0.0)
        fan = F.outlet_effect('DWDI', 0.5, a, 2000.0, 0.0, v_fpm=2500.0)
        self.assertAlmostEqual(base['v_fpm'], 2000.0 / a)
        self.assertAlmostEqual(fan['v_fpm'], 2500.0)
        self.assertAlmostEqual(fan['loss'], 3.80 * (2500.0 / 4005.0) ** 2, places=6)
        self.assertGreater(fan['loss'], base['loss'])
        self.assertTrue(fan['high'])
        # 12.7 m/s is Eq. 37: Le depends on the area only
        self.assertEqual(fan['eq'], 'Eq. 37')
        self.assertAlmostEqual(fan['le_ft'], base['le_ft'])
        # above 13 m/s Eq. 36 lengthens Le with the velocity
        fast = F.outlet_effect('DWDI', 0.5, a, 2000.0, 0.0, v_fpm=3000.0)
        self.assertEqual(fast['eq'], 'Eq. 36')
        self.assertGreater(fast['le_ft'], base['le_ft'])

    def test_inlet_at_fan_velocity(self):
        a = 24.0 * 24.0 / 144.0
        base = F.inlet_effect(False, 24.0, None, a, 4000.0, 1.0)
        fan = F.inlet_effect(False, 24.0, None, a, 4000.0, 1.0, v_fpm=2500.0)
        self.assertAlmostEqual(base['v_fpm'], 1000.0)
        self.assertAlmostEqual(fan['v_fpm'], 2500.0)
        self.assertAlmostEqual(fan['c'], base['c'])
        self.assertAlmostEqual(fan['loss'] / base['loss'], 6.25, places=6)


class FiveDTest(unittest.TestCase):
    """Colin, 2026-11-03: an elbow under 5 D of a unit connection is RED."""

    def test_length_and_text(self):
        # Colin, 2026-11-03 (plan section C): outlet 0.5 Le, inlet 2 D, 5 D floor
        self.assertEqual((F.OUTLET_RED_RATIO, F.INLET_RED_D, F.INLET_FLOOR_D), (0.5, 2.0, 5.0))
        self.assertFalse(hasattr(F, 'FIVE_D'))
        self.assertAlmostEqual(F.outlet_red_ft(3.9), 1.95)
        self.assertAlmostEqual(F.inlet_red_ft(20.0), 40.0 / 12.0)
        self.assertAlmostEqual(F.inlet_floor_ft(20.0), 100.0 / 12.0)
        # the plan's section D wording; lengths rounded UP (3.33 to 3.4 ft,
        # 8.33 to 8.4 ft), so the figure given is past the edge
        t = F.inlet_red_text('return inlet', 456, 0.8, 20.0)
        self.assertEqual(t, 'RED: Elbow 456 is 0.8 ft from the return inlet, 0.4 D (D 20 in.). '
                            'Recommended: at least 3.4 ft of straight duct (2 D); 8.4 ft (5 D) is '
                            'where the loss stops falling. Priced as drawn; the engineer has '
                            'final say where space does not allow.')
        self.assertIn('(H 20 in.)', F.inlet_red_text('return inlet', 456, 0.8, 20.0, False))
        # the size named (Colin, 2026-11-09, TB-M12 3720096)
        t = F.inlet_red_text('exhaust inlet', 3720096, 1.3, 12.0, False,
                             'the 12x12 inlet collar', 'the collar')
        self.assertIn('1.3 H (H 12 in., the 12x12 inlet collar). Recommended: at least 2.0 ft of '
                      'straight duct (2 H of the collar); 5.0 ft (5 H) is where', t)
        g = F.run_note('exhaust inlet', 'EG-1, id 5', via={
            'kind': 'elbow', 'id': 3720096, 'l_ft': 1.3, 'win_short': '5 D',
            'win_ft': 40.0 / 12.0, 'size': ('D 8 in.', 'elbow')}, priced={
            'table': 'ED7-2', 'vel': 'at the 2000 fpm fan velocity (connection 500 fpm)',
            'fse': 0.1, 'own': 0.05, 'fse_wins': True})
        self.assertEqual(g, 'NOTE: exhaust inlet, most restrictive run (EG-1, id 5): first '
                            'elbow 3720096 at 1.3 ft, inside 5 D 3.4 ft (D 8 in., the elbow); '
                            'ED7-2 at the 2000 fpm fan velocity (connection 500 fpm), 0.100 '
                            'in. wc, charged over the straight duct and elbow 0.050.')
        o = F.le_text('supply outlet', 123, 1.2, 3.9, 'Eq. 37')
        self.assertEqual(o, 'RED: Elbow 123 is 1.2 ft from the supply outlet, L/Le 0.30 (Le 3.9 '
                            'ft, Eq. 37). Recommended: at least 2.0 ft of straight duct; 3.9 ft '
                            '(1.0 Le) removes the system effect. Priced as drawn; the '
                            'engineer has final say where space does not allow.')
        self.assertEqual(F.straight_duct_reason(941, 3.0, F.INLET),
                         'Straight duct: elbow 941 at 3.0 ft, under 2 D')
        self.assertEqual(F.straight_duct_reason(941, 1.0, F.OUTLET),
                         'Straight duct: elbow 941 at 1.0 ft, under 0.5 Le')

    def test_le_text_and_method(self):
        m, _a = F.method_lines(F.default_settings())
        self.assertIn('under 0.5 Le of a unit outlet, or under 2 H of an inlet', m)
        self.assertIn('the engineer has final say', m)
        self.assertNotIn('larger of the unit opening', m)
        # Eq. 37 is the 2.5 D rule: a 24 x 24 outlet's Le over its round
        # equivalent diameter (27.08 in.)
        le, _eq = F.effective_duct_length_ft(4.0, 1000.0)
        self.assertAlmostEqual(le * 12.0 / (2.0 * (4.0 * 144.0 / 3.14159265) ** 0.5), 2.53, 2)

    def test_note_builders(self):
        # One run NOTE per connection (Colin, 2026-11-11): the velocity only
        # where a fan system effect is priced.
        v = F.velocity_clause(2500.0, 1031.0, True)
        self.assertEqual(v, 'at the 2500 fpm fan velocity (connection 1031 fpm)')
        self.assertEqual(F.velocity_clause(2500.0, 1031.0, False),
                         'at the 1031 fpm connection velocity')
        for gone in ('velocity_text', 'cabinet_inlet_text', 'transition_text',
                     'tap_passed_text', 'tap_main_text', 'drop_text', 'tap_turn_text',
                     'governs_text', 'no_effect_text', 'no_effect_run_text', 'curb_note'):
            self.assertFalse(hasattr(F, gone), gone)
        priced = F.run_note('supply outlet', 'D-3.2, id 3764693', via={
            'kind': 'tap', 'id': 3764399, 'l_ft': 2.7, 'win_short': 'Le', 'win_ft': 6.4},
            priced={'table': 'SR7-11', 'vel': v.replace('2500', '2000').replace('1031', '798'),
                    'fse': 0.342, 'own': 0.031, 'fse_wins': True}, curb_ft=14.0 / 12.0)
        self.assertEqual(priced, 'NOTE: supply outlet, most restrictive run (D-3.2, id '
                                 '3764693): leaves through tap 3764399 at 2.7 ft incl. 14 in. '
                                 'curb, inside Le 6.4 ft; tap priced as an elbow, SR7-11 at the '
                                 '2000 fpm fan velocity (connection 798 fpm), 0.342 in. wc, '
                                 'charged over the straight duct and tap 0.031.')
        own = F.run_note('supply outlet', 'id 7', via={
            'kind': 'elbow', 'id': 123, 'l_ft': 2.0, 'win_short': 'Le', 'win_ft': 6.4},
            priced={'table': 'SR7-11', 'vel': 'at the 800 fpm connection velocity',
                    'fse': 0.059, 'own': 0.063, 'fse_wins': False})
        self.assertEqual(own, 'NOTE: supply outlet, most restrictive run (id 7): first elbow 123 '
                              'at 2.0 ft, inside Le 6.4 ft; SR7-11 at the 800 fpm connection '
                              'velocity; straight duct and elbow charged at their own losses '
                              '0.063, over the fan system effect 0.059.')
        none = F.run_note('return inlet', 'RG-1.3, id 3764543', passed=[(3764402, 3.2)],
                          none='no elbow within 5 H (6.7 ft)',
                          own=('straight duct and transition', 0.006), curb_ft=14.0 / 12.0)
        self.assertEqual(none, 'NOTE: return inlet, most restrictive run (RG-1.3, id 3764543): '
                               'stays on the main past tap 3764402 (3.2 ft incl. curb); no elbow '
                               'within 5 H (6.7 ft), no fan system effect; straight duct and '
                               'transition at their own losses, 0.006 in. wc.')
        self.assertNotIn('fpm', none)
        drop = F.run_note('supply outlet', 'id 8', via={
            'kind': 'drop', 'id': 5, 'l_ft': 1.5, 'drop_duct': 4,
            'drop_end': 'capped', 'win_short': 'Le',
            'win_ft': 5.8}, priced={'table': 'SR7-11', 'vel': 'at the 750 fpm connection '
                                    'velocity', 'fse': 0.075, 'own': 0.028, 'fse_wins': True})
        self.assertIn('duct 4 is a drop (capped); the run leaves through tap 5 at 1.5 ft, '
                      'inside Le 5.8 ft; tap priced as an elbow, ', drop)
        turn = F.run_note('supply outlet', 'id 8', via={
            'kind': 'tap_turn', 'id': 5, 'l_ft': 0.5, 'win_short': 'Le', 'win_ft': 5.8},
            priced={'table': 'SR7-11', 'vel': 'at the 750 fpm connection velocity',
                    'fse': 0.1, 'own': 0.01, 'fse_wins': True})
        self.assertIn('the unit duct tees into the main through tap 5 at 0.5 ft', turn)
        self.assertTrue(F.run_note('supply outlet', 'id 8', none='x', run='run 2')
                        .startswith('NOTE: supply outlet, run 2 (id 8): x, no fan system '
                                    'effect.'))

    def test_no_adapter_rule(self):
        # Colin, 2026-11-02: every transition in the window is passed, its
        # length counted, so the 1.0 ft adapter rule is gone.
        for name in ('is_adapter', 'adapter_text', 'ADAPTER_TRANSITION_FT'):
            self.assertFalse(hasattr(F, name), name)
        self.assertEqual(F.MITERED_R_OVER_H, 1.0)
        # the r/H 1.0 row of ER7-1 at L 0 is below the unreadable row (r/H 0.5)
        self.assertLess(F.inlet_c(False, F.MITERED_R_OVER_H, 0.0)[0],
                        F.inlet_c(False, None, 0.0)[0])

    def test_blast_ratio_validation(self):
        self.assertEqual(F.parse_blast_ratio('0.5'), (0.5, None))
        self.assertEqual(F.parse_blast_ratio('0.4'), (0.4, None))
        self.assertEqual(F.parse_blast_ratio('1.0'), (1.0, None))
        for bad in ('0.39', '1.01', 'abc', '', 'nan'):
            v, err = F.parse_blast_ratio(bad)
            self.assertIsNone(v, bad)
            self.assertTrue(err, bad)

    def test_high_threshold(self):
        self.assertTrue(F.is_high(0.5))
        self.assertFalse(F.is_high(0.49))
        self.assertFalse(F.is_high(None))
        self.assertAlmostEqual(F.c_limit(0.25), 2.0)

    def test_fix_length_none_when_floor_is_high(self):
        # nothing in ED7-2 / ER7-1 floors at 1.0 or more, so a fix always exists
        # (at a C limit of 1.0)
        self.assertIsNotNone(F.inlet_fix_ft(False, 0.5, 24.0, 1.0))       # ER7-1 worst row
        self.assertAlmostEqual(F.inlet_fix_ft(True, 1.5, 24.0, 1.0), 0.8)   # 1.10 -> 0.60: L/D 0.4 x 2 ft
        self.assertAlmostEqual(F.outlet_fix_ft('DWDI', 1.0, 5.0, 1.0), 0.1)   # C 1.00 at L 0
        # ED7-2 floors at 0.33 at r/D 1.0: a limit under it has no fix
        self.assertIsNone(F.inlet_fix_ft(True, 1.0, 24.0, 0.3))
        self.assertTrue(F.ER7_1_SQUARE_ASSUMPTION.startswith('ASSUMPTION: ER7-1'))

    def test_text_builders(self):
        t = F.disruption_text('tap', 982, 'supply outlet', 1.0, 5.7, 'Le')
        self.assertTrue(t.startswith('WARNING: tap 982, 1.0 ft from the supply outlet'))
        self.assertIn('not priced', t)
        self.assertIn('inside Le (5.7 ft)', t)


class ReportTest(unittest.TestCase):
    """The unit's fan system effect notes are System Corrections lines
    (Colin, 2026-11-02): said once per unit, a GRAY one under Action required
    as a gray callout in the console and as its own 'GRAY:' line on the
    sheet, a NOTE under Notes; none under the external static table."""

    def test_gray_once_per_unit_console_and_sheet(self):
        import console_report as cr
        import duct_perf_console as dpc
        gray = F.high_text(F.outlet_effect('DWDI', 0.5, 4.0, 8000.0, 0.0), 'supply outlet',
                           921)
        unit = {'label': 'RTU-1', 'classes': [
            {'sys_class': 'Supply Air', 'rows': [], 'subtotal': 0.1, 'safety': 0.01,
             'total': 0.11},
            {'sys_class': 'Return Air', 'rows': [], 'subtotal': 0.1, 'safety': 0.01,
             'total': 0.11}]}
        fse = [('gray', gray), ('note', 'NOTE: x')]
        # the walker hands every class leaf the same list: gathered twice
        entries = [dpc.correction(k, t, 'RTU-1') for k, t in fse + fse]
        groups = dpc.correction_lines(entries)
        # one unit in the run: no unit prefix (Colin, 2026-11-02)
        self.assertEqual(groups[dpc.ACTION], [('gray', gray)])
        self.assertEqual(groups[dpc.NOTES], [('note', 'NOTE: x')])
        # two units: each line names its unit
        two = entries + [dpc.correction('note', 'NOTE: y', 'RTU-2')]
        g2 = dpc.correction_lines(two)
        self.assertEqual(g2[dpc.ACTION], [('gray', 'RTU-1: ' + gray)])
        self.assertIn(('note', 'RTU-2: NOTE: y'), g2[dpc.NOTES])
        # sheet: the plain sentence only (Colin, 2026-11-23)
        sheet = dpc.corrections_sheet(entries)
        self.assertEqual(sheet[0][0], 'FIX THE DESIGN')
        self.assertEqual(sheet[0][1], [dpc.plain('gray', gray)[1]])
        self.assertNotIn('921', sheet[0][1][0])
        html = dpc.system_corrections(['#'], [], entries)
        self.assertEqual(html.count('System Effect Pressure Loss too high'), 1)
        self.assertEqual(html.count('Fan connection loss is too high'), 1)
        self.assertIn(cr.CALLOUT_STYLES['red'][1], html)
        esp = dpc.external_static({'units': [unit]})
        self.assertNotIn('System Effect Pressure Loss', esp)
        self.assertEqual(dpc.esp_unit_notes(unit), [])
        # Colin, 2026-11-03: an exhaust fan's detected type under its table
        fan = dict(unit, fan_type='Exhaust fan type: inline (inlet and outlet): x')
        self.assertEqual(dpc.esp_unit_notes(fan),
                         [('note', 'Exhaust fan type: inline (inlet and outlet): x')])


class InlineDischargeTest(unittest.TestCase):
    """hvac_graph.inline_discharge (Colin, 2026-11-03): the discharge of an
    inline exhaust fan carries the cfm picked up walking back from the
    grilles, so it is colored and sized like any duct. hvac_graph needs
    Revit, so the function is read out of its source and run on stubs."""

    @classmethod
    def setUpClass(cls):
        with io.open(os.path.join(HERE, 'hvac_graph.py'), encoding='utf-8') as fh:
            src = fh.read()
        m = re.search(r"^def inline_discharge\(.*?(?=^def )", src, re.S | re.M)
        import logging
        cls.ns = {'is_duct': lambda e: e == 'duct',
                  'is_fitting_or_accessory': lambda e: e in ('fitting', 'accessory'),
                  'log': logging.getLogger('test')}
        exec(m.group(0), cls.ns)

    def test_inline(self):
        # fan 1: intake 2 -> 3 -> grilles 4 (200), 5 (300); discharge 6 -> 7 -> 8
        nodes = {2: 'duct', 3: 'fitting', 4: 'term', 5: 'term', 6: 'duct', 7: 'fitting',
                 8: 'duct', 9: 'system'}
        children = {1: [2, 6, 9], 2: [3], 3: [4, 5], 6: [7], 7: [8]}
        cfm_map = {2: 500.0, 3: 500.0, 4: 200.0, 5: 300.0}
        ids, cfm = self.ns['inline_discharge'](1, nodes, children, {4: 200.0, 5: 300.0},
                                               cfm_map)
        self.assertEqual(ids, {6, 7, 8})
        self.assertEqual(cfm, 500.0)

    def test_roof_fan_and_no_intake(self):
        nodes = {2: 'duct', 4: 'term'}
        f = self.ns['inline_discharge']
        self.assertEqual(f(1, nodes, {1: [2], 2: [4]}, {4: 200.0}, {2: 200.0}), (set(), 0.0))
        nodes2 = {6: 'duct', 7: 'duct'}
        self.assertEqual(f(1, nodes2, {1: [6], 6: [7]}, {}, {}), (set(), 0.0))


class DialogTest(unittest.TestCase):
    """The themed dialog's XAML parses and carries the new controls, and the
    legacy dialog (no fan fields) still yields the defaults."""

    @classmethod
    def setUpClass(cls):
        with io.open(SCRIPT, encoding='utf-8') as fh:
            cls.src = fh.read() + '\n\n\n' + io.open(ENGINE, encoding='utf-8').read()

    def test_xaml_parses_with_fan_controls(self):
        m = re.search(r"^_SETTINGS_XAML = '''(.*?)'''", self.src, re.S | re.M)
        self.assertIsNotNone(m)
        xaml = m.group(1).replace('@@RESOURCES@@', '').replace('@@HEADER@@', '')
        root = ET.fromstring(xaml)
        xn = '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
        names = set(e.get(xn) for e in root.iter() if e.get(xn))
        for n in ('cb_fse', 'pnl_fse', 'rb_fan_dwdi', 'rb_fan_swsi', 'tb_blast',
                  'pnl_static', 'cb_static'):
            self.assertIn(n, names)
        # the fan fields sit inside the external static group, greyed with it
        pnl = [e for e in root.iter() if e.get(xn) == 'pnl_static'][0]
        inner = set(e.get(xn) for e in pnl.iter() if e.get(xn))
        self.assertTrue({'cb_fse', 'pnl_fse', 'tb_blast'} <= inner)
        # VAV boxes and Exhaust fans moved out of the external static group
        # into the Scope options group (Colin, 2026-11-12).
        opts = [e for e in root.iter() if e.get(xn) == 'pnl_scope_opts'][0]
        opts_inner = set(e.get(xn) for e in opts.iter() if e.get(xn))
        self.assertTrue({'pnl_curb', 'cb_curb', 'tb_curb', 'pnl_vav_static',
                         'pnl_exh_static', 'cb_exh_backdraft', 'tb_backdraft',
                         'cb_exh_cap', 'tb_exh_cap'} <= opts_inner)
        self.assertFalse({'pnl_vav_static', 'pnl_exh_static', 'cb_curb'} & inner)
        exh = [e for e in root.iter() if e.get(xn) == 'pnl_exh_static'][0]
        exh_inner = set(e.get(xn) for e in exh.iter() if e.get(xn))
        self.assertTrue({'cb_exh_backdraft', 'cb_exh_cap'} <= exh_inner)
        # Colin, 2026-11-03: no rated static, no explanatory hints
        self.assertNotIn('tb_exh_sp', names)
        self.assertFalse([e for e in exh.iter() if e.get('Style') and 'RjaHint' in e.get('Style')])
        for gone in ('exp_vav', 'grid_vav', 'pnl_exhaust'):
            self.assertNotIn(gone, names)
        order = [e.get(xn) for e in opts.iter() if e.get(xn)]
        self.assertLess(order.index('pnl_vav_static'), order.index('pnl_exh_static'))
        # Colin, 2026-11-03: the fan velocity basis sits in the fan panel
        fse = [e for e in root.iter() if e.get(xn) == 'pnl_fse'][0]
        fse_inner = set(e.get(xn) for e in fse.iter() if e.get(xn))
        self.assertIn('tb_fan_fpm', fse_inner)
        # Colin, 2026-11-03: no velocity choice, no long hints; SWSI first
        for gone in ('rb_vel_default', 'rb_vel_conn', 'tb_fse_hint'):
            self.assertNotIn(gone, names)
        order = [e.get(xn) for e in fse.iter() if e.get(xn)]
        self.assertLess(order.index('rb_fan_swsi'), order.index('rb_fan_dwdi'))
        self.assertIn("fan_effect['velocity_basis'] = 'default'", self.src)

    def test_scope_switch_sets_fan_velocity(self):
        # Colin, 2026-11-09: switching the Scope resets the fan velocity box
        # and the roof curb to its defaults, with the fan type; a value typed
        # after holds. Indoor System: 1500 fpm, curb off and greyed out.
        import textwrap
        m = re.search(r'^    def _dialog_scope\(.*?(?=^    for rb in)', self.src, re.S | re.M)
        self.assertIsNotNone(m)
        so = re.search(r'^def _scope_of\(.*?(?=^\S)', self.src, re.S | re.M).group(0)

        class Box(object):
            IsChecked = False
            IsEnabled = True
            Text = ''
        ns = {'fan_system_effect': F}
        exec(so, ns)
        names = ('rb_scope_rtu', 'rb_scope_vav', 'rb_scope_vavbox', 'rb_scope_exhaust',
                 'rb_scope_fancoil', 'rb_fan_swsi', 'rb_fan_dwdi', 'tb_fan_fpm', 'cb_curb',
                 'tb_curb')
        for n in names:
            ns[n] = Box()
        exec(textwrap.dedent(m.group(0)), ns)

        def pick(rb):
            for n in names[:5]:
                ns[n].IsChecked = (n == rb)
            ns['_scope_fan_type']()
            return (ns['tb_fan_fpm'].Text, ns['rb_fan_swsi'].IsChecked,
                    ns['cb_curb'].IsChecked, ns['cb_curb'].IsEnabled, ns['tb_curb'].Text)
        self.assertEqual(pick('rb_scope_exhaust'), ('1000', True, False, False, '14'))
        self.assertEqual(pick('rb_scope_fancoil'), ('1500', False, False, False, '14'))
        self.assertEqual(pick('rb_scope_rtu'), ('1500', False, True, True, '14'))
        self.assertEqual(pick('rb_scope_vav'), ('1500', False, True, True, '14'))
        self.assertEqual(pick('rb_scope_vavbox'), ('1500', False, False, False, '14'))
        self.assertEqual(ns['_dialog_scope'](), 'vavbox')
        # the plain fallback dialog takes the Scope's fan velocity and curb,
        # Indoor System included
        self.assertIn('fan_system_effect.default_settings(fb_scope)', self.src)
        self.assertIn('curb_in=fan_system_effect.scope_curb_in(fb_scope)', self.src)
        self.assertIn("rb_fancoil = _scope_radio('Indoor System.  Lists units only: fan coil, "
                      "furnace, indoor '", self.src)
        self.assertNotIn('Fan Coil', self.src)
        self.assertNotIn('Medium pressure limits are under Main duct limits', self.src)
        self.assertIn('Lists units only: fan coil, furnace, indoor AHU.', self.src)
        self.assertIn('bool(rb_exhaust.IsChecked), bool(rb_fancoil.IsChecked))', self.src)

    def test_ranked_run_dialog(self):
        # Colin, 2026-11-10: Ranked run under external static, default off on
        # every Scope, Supply and Return rank boxes default 2, Exhaust System
        # greys Supply rank, VAV Box greys Return rank.
        import duct_perf_console as dpc
        m = re.search(r"^_SETTINGS_XAML = '{3}(.*?)'{3}", self.src, re.S | re.M)
        root = ET.fromstring(m.group(1).replace('@@RESOURCES@@', '').replace('@@HEADER@@', ''))
        xn = '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
        pnl = [e for e in root.iter() if e.get(xn) == 'pnl_static'][0]
        inner = [e.get(xn) for e in pnl.iter() if e.get(xn)]
        self.assertTrue({'cb_rank', 'pnl_rank', 'tb_rank_sup', 'tb_rank_ret',
                         'lbl_rank_ret'} <= set(inner))
        self.assertNotIn('pnl_exh_static', inner)   # moved to Scope options (2026-11-12)
        self.assertIn('cb_rank.IsChecked = False', self.src)
        self.assertIn('tb_rank_sup.IsEnabled = rank_on and not bool(rb_scope_exhaust.IsChecked)',
                      self.src)
        self.assertIn('tb_rank_ret.IsEnabled = rank_on and not box', self.src)
        self.assertEqual(dpc.DEFAULT_RANK, 2)
        self.assertIn("'ranked':        dict(ranked) if ranked else None,", self.src)
        self.assertIn('keep_runs=True)', self.src)

    def test_curb_dialog_and_settings(self):
        # Colin, 2026-11-09: roof curb box, default on at 14 in., outside the
        # external static group, validated 0 to 48 in.
        m = re.search(r"^_SETTINGS_XAML = '{3}(.*?)'{3}", self.src, re.S | re.M)
        root = ET.fromstring(m.group(1).replace('@@RESOURCES@@', '').replace('@@HEADER@@', ''))
        xn = '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
        names = set(e.get(xn) for e in root.iter() if e.get(xn))
        self.assertTrue({'pnl_curb', 'cb_curb', 'tb_curb'} <= names)
        pnl = [e for e in root.iter() if e.get(xn) == 'pnl_static'][0]
        inner = set(e.get(xn) for e in pnl.iter() if e.get(xn))
        self.assertNotIn('cb_curb', inner)
        # Colin, 2026-11-09: the hint is the one line, and the dialog's
        # Calculation basis keeps only the high level steps (no curb or tap row).
        # 2026-11-12: the curb sits in the Scope options group, shown on RTU
        # and VAV System only, so the indoor hint is gone.
        self.assertNotIn('Untick for indoor units', m.group(1))
        self.assertIn("show_curb = bool(rb_scope_rtu.IsChecked) or bool(rb_scope_vav.IsChecked)", self.src)
        self.assertNotIn('The curb is never modeled.', m.group(1))
        self.assertNotIn("('Roof curb', ", self.src)
        self.assertNotIn("('Tap near a supply outlet', ", self.src)
        self.assertNotIn('fan coils, about 1500 fpm', self.src)
        self.assertEqual(F.parse_curb_in('14'), (14.0, None))
        self.assertEqual(F.parse_curb_in('0'), (0.0, None))
        for bad in ('-1', '49', 'x', 'nan'):
            v, err = F.parse_curb_in(bad)
            self.assertIsNone(v)
            self.assertTrue(err)
        self.assertEqual([F.scope_curb_in(k) for k in ('rtu', 'vav', 'fancoil', 'vavbox',
                                                       'exhaust')],
                         [14.0, 14.0, 0.0, 0.0, 0.0])
        self.assertEqual(F.scope_fan_fpm('fancoil'), 1500.0)
        self.assertIn("errors.append((tb_curb, 'Roof curb height ' + err + '.', ()))", self.src)

    def test_scope_is_one_choice(self):
        # Colin, 2026-11-03: Scope is RTU, VAV System or Exhaust System, one
        # radio group; the old check boxes are gone.
        m = re.search(r"^_SETTINGS_XAML = '''(.*?)'''", self.src, re.S | re.M)
        root = ET.fromstring(m.group(1).replace('@@RESOURCES@@', '').replace('@@HEADER@@', ''))
        xn = '{http://schemas.microsoft.com/winfx/2006/xaml}Name'
        radios = dict((e.get(xn), e) for e in root.iter()
                      if e.tag.endswith('RadioButton') and e.get('GroupName') == 'scope')
        self.assertEqual(sorted(radios), ['rb_scope_exhaust', 'rb_scope_fancoil',
                                          'rb_scope_rtu', 'rb_scope_vav', 'rb_scope_vavbox'])
        self.assertEqual(radios['rb_scope_fancoil'].get('Content'), 'Indoor System')
        self.assertEqual(radios['rb_scope_vavbox'].get('Content'), 'VAV Box')
        self.assertEqual(radios['rb_scope_rtu'].get('Content'), 'Rooftop Unit')
        # the Scope label wherever it prints (Colin, 2026-11-09)
        self.assertIn("_SCOPE_LABEL = {'rtu': 'Rooftop Unit',", self.src)
        self.assertIn("'Rooftop Unit, Indoor System or VAV System'", self.src)
        self.assertIn("rb_rtu = _scope_radio('Rooftop Unit.  Lists units only", self.src)
        # the pick prompt does not double 'unit' (Colin, 2026-11-09)
        pm = re.search(r"    prompt = ('Select the \{\}\{\} to analyze'\.format\(\s+.*?\))\s*\n",
                       self.src.replace('\r\n', '\n'), re.S)
        self.assertIsNotNone(pm)
        for lab, want in (('Rooftop Unit', 'Select the Rooftop Unit to analyze'),
                          ('Indoor System', 'Select the Indoor System unit to analyze'),
                          ('VAV Box', 'Select the VAV Box unit to analyze')):
            self.assertEqual(eval(pm.group(1), {'scope_label': lab}), want)
        names = set(e.get(xn) for e in root.iter() if e.get(xn))
        self.assertFalse({'cb_vav', 'cb_exhaust'} & names)
        self.assertIn('rb_scope_rtu.IsChecked = True', self.src)

    def test_picker_is_one_pick_no_duct_route(self):
        m = re.search(r"^_PICKER_XAML = '''(.*?)'''", self.src, re.S | re.M)
        self.assertIn('SelectionMode="Single"', m.group(1))
        for gone in ('_pick_duct_system', '_PICKER_DUCT_TAG', '_warn_if_same_side',
                     'Select Duct System', 'SelectionMode.Extended'):
            self.assertNotIn(gone, self.src)
        self.assertIn('SelectionMode.Single', self.src)
        # Colin, 2026-11-03: a Select unit in model entry, clicking only the
        # Scope's equipment
        self.assertIn("pick_title.Text = 'Select unit in model'", self.src)
        self.assertIn("result[0] = ('pick', None)", self.src)
        self.assertEqual(self.src.count("result[0] = ('pick', None)"), 2)  # themed, legacy
        self.assertIn('class _UnitPickFilter(ISelectionFilter):', self.src)
        self.assertIn("if mode == 'pick':", self.src)

    def test_fan_panel_text(self):
        # Colin, 2026-11-03: short fan type tooltips, no DWDI/SWSI paragraph,
        # a plain Ab/Ao hint, no SWSI inlet sentence in the dialog (it stays
        # an ASSUMPTION line in the report).
        m = re.search(r"^_SETTINGS_XAML = '''(.*?)'''", self.src, re.S | re.M)
        x = m.group(1)
        # the long paragraph is gone; one short line on each type stays
        self.assertNotIn('as in most air handler', x)
        self.assertIn('SWSI, single width single inlet: air enters one side of the wheel', x)
        self.assertIn('DWDI, double width double inlet: air enters both sides', x)
        self.assertIn('The unit connection velocity (cfm over the connector area) is used '
                      'when it is higher.', x)
        self.assertNotIn('the outlet Le and the transitions', x)
        self.assertIn('ToolTip="Outlet tables SR7-9 to SR7-12.', x)
        self.assertIn('ToolTip="Outlet tables SR7-5 to SR7-8.', x)
        self.assertIn('Ab = blast area, the discharge opening at the scroll cutoff. '
                      'Ao = outlet area, H x W at the fan discharge.', x)
        self.assertNotIn('The inlet tables are printed for SWSI fans', self.src)
        self.assertNotIn('Exhaust fan inputs are under', x)

    def test_fan_type_follows_scope(self):
        # set only on a Scope change: wired to Checked of the three Scope radios
        m = re.search(r"    def _scope_fan_type\(.*?\n    for rb in \((.*?)\):\n"
                      r"        rb\.Checked \+= _scope_fan_type", self.src, re.S)
        self.assertIsNotNone(m)
        self.assertEqual([n.strip() for n in m.group(1).split(',')],
                         ['rb_scope_rtu', 'rb_scope_vav', 'rb_scope_vavbox',
                          'rb_scope_exhaust', 'rb_scope_fancoil'])
        body = m.group(0)
        self.assertIn("swsi = key == 'exhaust'", body)
        self.assertIn("fan_type='SWSI' if bool(rb_exhaust.IsChecked)", self.src)  # legacy

    def test_dialog_basis_vav_static_only(self):
        # Colin, 2026-11-03: the dialog's Calculation basis keeps VAV static only
        m = re.search(r"^def _dialog_vav_rows\(\):.*?\n\n\n", self.src, re.S | re.M)
        ns = {'vav_checks': vav_checks}
        exec(m.group(0), ns)
        self.assertEqual([r[0] for r in ns['_dialog_vav_rows']()], ['VAV, static'])
        self.assertEqual(self.src.count('_dialog_vav_rows()'), 3)   # def, themed, legacy
        self.assertNotIn('+ vav_checks.basis_rows()', self.src)

    def test_scope_lists(self):
        m = re.search(r"^_SCOPE_LISTS = (\{.*?\})\n", self.src, re.M | re.S)
        lists = eval(m.group(1))
        self.assertEqual(lists['rtu'], ('unit',))
        # Colin, 2026-11-03: VAV System is the unit's full system, VAV Box one box
        self.assertEqual(lists['vav'], ('unit',))
        self.assertEqual(lists['vavbox'], ('VAV box',))
        self.assertEqual(lists['exhaust'], ('exhaust fan',))

    def test_exhaust_defaults_and_mp_row(self):
        # Colin, 2026-11-03: backdraft damper off by default, in main() too;
        # rated static removed everywhere.
        self.assertIn('cb_exh_backdraft.IsChecked = False', self.src)
        self.assertIn("exh_set.get('backdraft', False)", self.src)
        for gone in ('EXHAUST_FAN_RATED_SP_DEFAULT', 'rated_sp', 'tb_exh_sp'):
            self.assertNotIn(gone, self.src)
        self.assertIn('cb_exh_cap.IsChecked = False', self.src)
        self.assertIn("lb.Text = 'Supply Air (medium pressure)'", self.src)

    def test_return_filter_starts_checked(self):
        # Colin, 2026-11-02: Include return filter is on by default, in the
        # themed dialog and the legacy fallback alike.
        self.assertEqual(len(re.findall(r'^\s*cb_filter\.IsChecked = True', self.src,
                                        re.M)), 2)
        # The one untick is VAV Box scope's (Colin, 2026-11-09), after the
        # tick is saved to be given back on leaving VAV Box.
        self.assertEqual(self.src.count('cb_filter.IsChecked = False'), 1)
        self.assertIn("filter_state['tick'] = bool(cb_filter.IsChecked)\n"
                      "            cb_filter.IsChecked = False",
                      self.src.replace('\r\n', '\n'))

    def test_settings_result_defaults_for_legacy_dialog(self):
        m = re.search(r"^def _settings_result\(.*?\n    }\n", self.src, re.S | re.M)
        self.assertIsNotNone(m)
        ns = {'vav_checks': vav_checks, 'fan_system_effect': F}
        exec(re.search(r"^def _scope_of\(.*?\n\n\n", self.src, re.S | re.M).group(0), ns)
        exec(re.search(r"^def _full_report_columns\(.*?\n\n\n", self.src, re.S | re.M).group(0), ns)
        exec(m.group(0), ns)
        r = ns['_settings_result']({}, 10, set(), False, True, 10, {}, {}, {}, 0.0,
                                   False, vav_checks.default_settings())
        self.assertEqual(r['fan_effect'], F.default_settings())
        # Full Report adds CFM and Length, nothing else (Colin, 2026-11-12)
        self.assertEqual(r['selected_cols'], set())
        rf = ns['_settings_result']({}, 10, set(['fpm']), True, False, 10, {}, {}, {}, 0.0,
                                    False, vav_checks.default_settings())
        self.assertEqual(rf['selected_cols'], set(['cfm', 'length']))
        r2 = ns['_settings_result']({}, 10, set(), False, True, 10, {}, {}, {}, 0.0,
                                    False, vav_checks.default_settings(),
                                    {'on': False, 'fan_type': 'SWSI', 'blast_ratio': 0.7})
        self.assertEqual(r2['fan_effect']['fan_type'], 'SWSI')
        self.assertFalse(r2['fan_effect']['on'])
        # Colin, 2026-11-03: the Scope choice comes back as one key
        self.assertEqual(r['scope'], 'rtu')
        r3 = ns['_settings_result']({}, 10, set(), False, True, 10, {}, {}, {}, 0.0,
                                    True, vav_checks.default_settings())
        self.assertEqual(r3['scope'], 'vav')
        r4 = ns['_settings_result']({}, 10, set(), False, True, 10, {}, {}, {}, 0.0,
                                    False, vav_checks.default_settings(), exhaust=True)
        self.assertEqual(r4['scope'], 'exhaust')
        r5 = ns['_settings_result']({}, 10, set(), False, False, 10, {}, {}, {}, 0.0,
                                    False, vav_checks.default_settings(), scope='vavbox')
        self.assertEqual(r5['scope'], 'vavbox')

    def test_vav_box_external_static(self):
        # Colin, 2026-11-09 (replaces the 2026-11-03 block): VAV Box scope
        # computes external static from the box outlet, with no fan checks
        # at the box and no return filter.
        self.assertNotIn('cb_static.IsEnabled = not box', self.src)
        self.assertNotIn('and not bool(rb_scope_vavbox.IsChecked)\n', self.src)
        self.assertNotIn('ext_static = bool(cb_static.IsChecked) and not', self.src)
        self.assertNotIn("dialog_result.get('scope') != 'vavbox'", self.src)
        # the picked boxes are walked as boxes, in both walks
        self.assertIn("box_root_ids = set(all_root_ids) if scope == 'vavbox' else set()",
                      self.src)
        self.assertEqual(self.src.count('vav_box_ids=walk_box_ids'), 2)
        # return filter greyed out and off, in both dialogs and in main()
        self.assertIn('cb_filter.IsEnabled = not box', self.src)
        self.assertIn('not bool(rb_exhaust.IsChecked) and not bool(rb_vavbox.IsChecked)',
                      self.src)
        self.assertIn("if dialog_result.get('scope') == 'vavbox':\n"
                      "        # No return path after a VAV box (Colin, 2026-11-09).\n"
                      "        filter_inwc = 0.0", self.src.replace('\r\n', '\n'))
        # the caution is wired to the unit block and the System Summary
        self.assertIn("unit_rec['caution'] = duct_perf_console.VAVBOX_ESP_CAUTION",
                      self.src)
        self.assertIn("rep['caution'] = duct_perf_console.VAVBOX_ESP_CAUTION", self.src)

    def test_vav_box_caution_console(self):
        import duct_perf_console as dpc
        self.assertTrue(dpc.VAVBOX_ESP_CAUTION.startswith(
            'EXTERNAL STATIC AFTER THE VAV BOX ONLY. NOT THE TOTAL SYSTEM LOSS.'))
        unit = {'label': 'VAV-1', 'classes': [
            {'sys_class': 'Supply Air', 'rows': [], 'subtotal': 0.3, 'safety': 0.03,
             'total': 0.33}], 'esp_total': 0.33, 'esp_sides': ['Supply Air'],
            'caution': dpc.VAVBOX_ESP_CAUTION}
        self.assertEqual(dpc.esp_unit_notes(unit)[0], ('warn', dpc.VAVBOX_ESP_CAUTION))
        _rows, total = dpc.esp_unit_rows(unit)
        self.assertEqual(total[0], dpc.VAVBOX_ESP_LABEL + dpc.MR_TAG)
        self.assertIn('NOT THE TOTAL SYSTEM LOSS', dpc.external_static({'units': [unit]}))
        self.assertIn('NOT THE TOTAL SYSTEM LOSS', dpc.system_summary(
            {'grand': [], 'equipment': [], 'caution': dpc.VAVBOX_ESP_CAUTION}))
        # an RTU keeps its plain total and no caution
        rtu = dict(unit, caution=None)
        self.assertEqual(dpc.esp_unit_rows(rtu)[1][0], dpc.MR_LABEL)
        self.assertNotIn('NOT THE TOTAL', dpc.external_static({'units': [rtu]}))


if __name__ == '__main__':
    unittest.main(verbosity=2)
