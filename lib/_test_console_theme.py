# -*- coding: utf-8 -*-
"""Dark and light theme of the console reports (Colin, 2026-12-23).

Plain CPython: python _test_console_theme.py
"""
import io
import os
import re
import sys
import types
import unittest

import console_report as cr


def _lum(c):
    v = [int(c[i:i + 2], 16) / 255.0 for i in (1, 3, 5)]
    v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
    return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]


def ratio(a, b):
    hi, lo = sorted((_lum(a), _lum(b)), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


class _Out(object):
    def __init__(self, boom=False):
        self.css, self.boom = [], boom

    def add_style(self, css):
        if self.boom:
            raise RuntimeError('no page')
        self.css.append(css)


def _blocks():
    return ''.join([
        cr.section('T', 'sub'), cr.subsection('S'),
        cr.table(['A', 'Status'], [['1', 'RED'], ['2', 'x'], {'band': 'b'},
                                   {'band': 't', 'strong': True}],
                 status_col=1, total_row=['T', '2'], caption='c'),
        cr.keyvalue([('k', 'v')]), cr.note('n'), cr.paragraph('p'), cr.swatch('RED')]
        + [cr.callout('x', k) for k in sorted(cr.CALLOUT_STYLES)])


class TestTheme(unittest.TestCase):
    def tearDown(self):
        cr.set_theme(False)

    def test_same_names_in_both(self):
        self.assertEqual(sorted(cr.LIGHT), sorted(cr.DARK))
        self.assertEqual(sorted(cr.LIGHT_CALLOUTS), sorted(cr.DARK_CALLOUTS))

    def test_dark_then_light_is_unchanged(self):
        before = _blocks()
        cr.set_theme(True)
        dark = _blocks()
        cr.set_theme(False)
        self.assertEqual(_blocks(), before)
        self.assertNotEqual(dark, before)

    def test_no_light_background_left_in_dark(self):
        cr.set_theme(True)
        keep = set(cr.STATUS_COLORS.values())
        for bg in re.findall(r'background:(#[0-9A-Fa-f]{6})', _blocks()):
            self.assertTrue(bg in keep or _lum(bg) < 0.2, bg)

    def test_contrast(self):
        for dark in (False, True):
            cr.set_theme(dark)
            pairs = [(cr.TEXT, bg, 7.0) for bg in (cr.ROW_BG, cr.ZEBRA_BG, cr.TOTAL_BG,
                                                   cr.HEADER_BG, cr.PAGE_BG)]
            pairs += [(cr.MUTED, cr.PAGE_BG, 4.5), ('#FFFFFF', cr.BAR_BG, 4.5)]
            if dark:
                pairs += [(cr.HEADING, cr.PAGE_BG, 4.5), (cr.HEADING, cr.HEADER_BG, 4.5),
                          (cr.BAR_SUB, cr.BAR_BG, 4.5)]
            pairs += [(t, bg, 4.5) for _b, bg, t in cr.CALLOUT_STYLES.values()]
            for fg, bg, least in pairs:
                self.assertGreaterEqual(ratio(fg, bg), least, (dark, fg, bg))

    def test_start_theme(self):
        out = _Out()
        self.assertTrue(cr.start_theme(out, True))
        self.assertIn(cr.DARK['PAGE_BG'], out.css[0])
        # pyRevit's print_code box is cream with the page's text color
        self.assertIn('.code { background: ' + cr.DARK['HEADER_BG'], out.css[0])
        out = _Out()
        self.assertFalse(cr.start_theme(out, False))
        self.assertEqual((out.css, cr.PAGE_BG), ([], '#FFFFFF'))

    def test_unstyled_page_goes_back_to_light(self):
        self.assertFalse(cr.start_theme(_Out(boom=True), True))
        self.assertEqual(cr.TEXT, cr.LIGHT['TEXT'])


    def test_every_tool_starts_the_theme_before_it_prints(self):
        lib = os.path.dirname(os.path.abspath(__file__))
        diagnose = os.path.join(lib, '..', 'Developer Tools.tab',
                                'Performance.panel', 'Diagnose.pushbutton',
                                'script.py')
        for path, entry in ((os.path.join(lib, 'water_run.py'), 'def run('),
                            (os.path.join(lib, 'water_perf_run.py'), 'def run('),
                            (diagnose, 'def main(')):
            with io.open(path, encoding='utf-8') as handle:
                body = handle.read().split(entry, 1)[1]
            self.assertLess(-1, body.find('start_theme('), path)
            self.assertLess(body.find('start_theme('),
                            min(i for i in (body.find('output.print_md('),
                                          body.find('_header(output)')) if i > -1), path)


class TestRevitIsDark(unittest.TestCase):
    """ui_helpers.revit_is_dark, taken from the source: ui_helpers itself
    needs Revit."""

    def dark(self, **themes):
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            'ui_helpers.py')
        with io.open(path, encoding='utf-8') as handle:
            text = handle.read()
        body = re.search(r'def revit_is_dark\(\):\n(?:(?:    .*)?\n)+',
                         text + '\n').group(0)
        names = ('Autodesk', 'Autodesk.Revit', 'Autodesk.Revit.UI')
        saved = dict((n, sys.modules.get(n)) for n in names)
        try:
            for n in names:
                sys.modules[n] = types.ModuleType(n)
            if themes:
                sys.modules[names[-1]].UIThemeManager = type('T', (), themes)
            scope = {}
            exec(body, scope)
            return scope['revit_is_dark']()
        finally:
            for n, module in saved.items():
                if module is None:
                    del sys.modules[n]
                else:
                    sys.modules[n] = module

    def test_the_canvas_decides(self):
        self.assertTrue(self.dark(CurrentCanvasTheme='Dark', CurrentTheme='Light'))
        self.assertFalse(self.dark(CurrentCanvasTheme='Light', CurrentTheme='Dark'))

    def test_no_canvas_theme_reads_the_own_theme(self):
        self.assertTrue(self.dark(CurrentTheme='Dark'))
        self.assertFalse(self.dark(CurrentTheme='Light'))

    def test_no_theme_is_light(self):
        self.assertFalse(self.dark())


if __name__ == '__main__':
    unittest.main()
