# -*- coding: utf-8 -*-
"""
console_report.py  --  RJA themed HTML blocks for the pyRevit output window.

Pure string builders, no Revit imports, so they run under IronPython 2.7 in
pyRevit and under CPython in lib/_test_console_report.py. Every function
returns an HTML string; the caller prints it with output.print_html().

The pyRevit output window is an embedded browser, so the markup is kept to
plain tables, divs and spans with inline styles: no flex or grid CSS, no
classes, no external fonts or images.

Theme: RJA blue #0070C0, Segoe UI, compact (lib/rja_theme.xaml uses the same
blue and font for the dialogs).

Status colors match the plan override colors used by Duct Performance
(script.py GREEN / YELLOW / RED / PURPLE / GRAY).

    >>> html = section('System Summary') + table(['A', 'B'], [['1', '2']])

IronPython 2.7: no f-strings, '{:.0f}'.format(int) raises, so every value is
passed in already formatted as text.
"""

RJA_BLUE = '#0070C0'
FONT = "'Segoe UI', Tahoma, Arial, sans-serif"

# The colors below are the light theme; set_theme() swaps them for the dark
# one, so read them as console_report.TEXT when a block is built, never with
# 'from console_report import TEXT'.
PAGE_BG = '#FFFFFF'
TEXT = '#1F1F1F'
MUTED = '#666666'
HEADING = RJA_BLUE         # subsection titles, captions, band rows
BAR_BG = RJA_BLUE          # section bar and strong bands, white text
BAR_SUB = '#DCE9F5'        # subtitle on the section bar
BORDER = '#C9D6E3'
HEADER_BG = '#DCE9F5'
ROW_BG = '#FFFFFF'
ZEBRA_BG = '#F4F8FC'
TOTAL_BG = '#C5DBF0'
SWATCH_EDGE = '#555555'
STATUS_BORDER = ''         # extra edge on a status cell

# Plan override colors from Duct Performance (Color(r, g, b) in script.py).
STATUS_COLORS = {
    'GREEN':  '#00C800',
    'YELLOW': '#FFD700',
    'RED':    '#D22828',
    'PURPLE': '#8C28C8',
    'GRAY':   '#A0A0A0',
}
# Text color that reads on each status background.
STATUS_TEXT = {
    'GREEN':  '#000000',
    'YELLOW': '#000000',
    'RED':    '#FFFFFF',
    'PURPLE': '#FFFFFF',
    'GRAY':   '#000000',
}
# Other status words that map onto a plan color.
STATUS_ALIASES = {
    'OK': 'GREEN', 'PASS': 'GREEN', 'WITHIN': 'GREEN',
    'LOW': 'RED', 'FAIL': 'RED', 'EXCEEDS': 'RED',
    'GREY': 'GRAY', 'N/A': 'GRAY', 'NOT': 'GRAY',
    'FALLBACK': 'YELLOW',
    # Size Gas pipe status: OVER TABLE (unsized) and MIN SIZE (zero load).
    'OVER': 'RED', 'MIN': 'YELLOW',
    # Size Gas pipe status DATA ERROR: leads only to 0 MBH fixtures, unsized.
    'DATA': 'RED',
}

# (border, background, text) per callout kind.
CALLOUT_STYLES = {
    'warn':  ('#E0A800', '#FFF6D6', '#5C4300'),
    'error': ('#D22828', '#FDE3E3', '#7A1010'),
    'info':  (RJA_BLUE,  '#E3F0FB', '#00365E'),
    'ok':    ('#1E9E3A', '#E2F5E6', '#0F4D1D'),
    # GRAY plan status (Duct Performance: could not be judged, or a fan
    # system effect too high), the plan's own gray as the border.
    'gray':  (STATUS_COLORS['GRAY'], '#EFEFEF', '#333333'),
    # RED plan status (Duct Performance: elbows turning in different planes
    # at a fan connection), the plan's own red as the border.
    'red':   (STATUS_COLORS['RED'], '#FDE3E3', '#7A1010'),
}

_THEMED = ('PAGE_BG', 'TEXT', 'MUTED', 'HEADING', 'BAR_BG', 'BAR_SUB', 'BORDER',
           'HEADER_BG', 'ROW_BG', 'ZEBRA_BG', 'TOTAL_BG', 'SWATCH_EDGE',
           'STATUS_BORDER')
LIGHT = dict((_n, globals()[_n]) for _n in _THEMED)
LIGHT_CALLOUTS = dict(CALLOUT_STYLES)
# Dark theme (Colin, 2026-12-23). The status colors do not change: they are
# the plan's own.
DARK = {
    'PAGE_BG': '#222933', 'TEXT': '#E8ECF1', 'MUTED': '#A9B4C2',
    'HEADING': '#7CC0F5', 'BAR_BG': RJA_BLUE, 'BAR_SUB': '#F0F6FC',
    'BORDER': '#465266', 'HEADER_BG': '#2F3D52', 'ROW_BG': '#222933',
    'ZEBRA_BG': '#2A3240', 'TOTAL_BG': '#2C486A', 'SWATCH_EDGE': '#8A97A8',
    # the plan's purple and red sink into dark rows without an edge
    'STATUS_BORDER': 'border:2px solid #8A97A8;',
}
DARK_CALLOUTS = {
    'warn':  ('#E0A800', '#3A3220', '#F5DC8A'),
    'error': ('#F06060', '#3F262B', '#FFC2C2'),
    'info':  ('#4DA6E8', '#1F3A55', '#CDE6FA'),
    'ok':    ('#3FBF5F', '#21382C', '#BDEBC8'),
    'gray':  (STATUS_COLORS['GRAY'], '#343A44', '#DDE1E6'),
    'red':   (STATUS_COLORS['RED'], '#3F262B', '#FFC2C2'),
}


def set_theme(dark):
    """Build every block after this in the dark or the light colors. Called at
    the start of every run, so an earlier run's theme never carries over."""
    globals().update(DARK if dark else LIGHT)
    CALLOUT_STYLES.clear()
    CALLOUT_STYLES.update(DARK_CALLOUTS if dark else LIGHT_CALLOUTS)


def page_css():
    """Style for the output window's own page and its print_md text and
    tables, which pyRevit draws light. Inline styles of the themed blocks win
    over it."""
    return ('html, body {{ background: {page}; color: {text}; '
            'scrollbar-base-color: {head}; scrollbar-face-color: {head}; '
            'scrollbar-track-color: {page}; scrollbar-arrow-color: {text}; '
            'scrollbar-highlight-color: {page}; scrollbar-shadow-color: {page}; }} '
            'table, th, td {{ border-color: {border}; }} '
            'th {{ background-color: {head}; color: {text}; }} '
            'tr, tr:nth-child(odd) {{ background-color: {row}; }} '
            'a {{ color: {link}; }} '
            'pre, code, .code {{ background: {head}; color: {text}; }}').format(
                page=PAGE_BG, text=TEXT, head=HEADER_BG, border=BORDER,
                row=ROW_BG, link=HEADING)


def style_page(output):
    """Put page_css on the output window. When it cannot, the report goes
    back to light, never light text on a light page. Returns True when
    styled."""
    try:
        output.add_style(page_css())
        return True
    except Exception:
        set_theme(False)
        return False


def start_theme(output, dark):
    """Set the colors for this run (dark from ui_helpers.revit_is_dark), and
    style the page when dark. Returns True when the report is dark."""
    set_theme(dark)
    return PAGE_BG != LIGHT['PAGE_BG'] and style_page(output)


def esc(value):
    """HTML escape any value as text. None becomes ''."""
    if value is None:
        return ''
    try:
        text = value if isinstance(value, basestring) else str(value)  # noqa: F821
    except NameError:   # CPython 3
        text = value if isinstance(value, str) else str(value)
    return (text.replace('&', '&amp;').replace('<', '&lt;')
            .replace('>', '&gt;').replace('"', '&quot;').replace("'", '&#39;'))


def status_key(text):
    """The STATUS_COLORS key for a status cell, or None when it has none.

    Reads the first word, so 'LOW: under the minimum' and 'RED' both color.
    """
    if text is None:
        return None
    words = str(text).strip().upper().replace(':', ' ').replace(',', ' ').split()
    if not words:
        return None
    word = words[0]
    if word in STATUS_COLORS:
        return word
    return STATUS_ALIASES.get(word)


def _wrap(inner, margin='6px 0'):
    return ('<div style="font-family:{};font-size:12px;color:{};margin:{};">'
            '{}</div>').format(FONT, TEXT, margin, inner)


def section(title, subtitle=None):
    """Full width RJA blue title bar, white bold text, optional subtitle."""
    sub = ''
    if subtitle:
        sub = ('<span style="font-weight:normal;font-size:11px;'
               'margin-left:10px;color:{};">{}</span>').format(BAR_SUB, esc(subtitle))
    return ('<div style="font-family:{};background:{};color:#FFFFFF;'
            'font-weight:bold;font-size:14px;padding:5px 10px;'
            'margin:14px 0 6px 0;">{}{}</div>').format(
                FONT, BAR_BG, esc(title), sub)


def subsection(title):
    """Bold title with a blue left rule."""
    return ('<div style="font-family:{};border-left:4px solid {};'
            'padding:2px 8px;margin:10px 0 4px 0;font-weight:bold;'
            'font-size:13px;color:{};">{}</div>').format(
                FONT, HEADING, HEADING, esc(title))


def swatch(key):
    """A small filled square in a status color, followed by nothing."""
    color = STATUS_COLORS.get(key, '#FFFFFF')
    return ('<span style="display:inline-block;width:12px;height:12px;'
            'background:{};border:1px solid {};vertical-align:middle;'
            'margin-right:6px;"></span>').format(color, SWATCH_EDGE)


def _cell_style(align, extra=''):
    return ('padding:3px 8px;border:1px solid {};text-align:{};'
            'vertical-align:top;{}').format(BORDER, align, extra)


def _widths_pct(widths, ncol):
    """Column widths as whole percentages summing to 100, or None."""
    if not widths or len(widths) != ncol:
        return None
    total = float(sum(widths))
    if total <= 0:
        return None
    pct = [int(round(100.0 * w / total)) for w in widths]
    pct[pct.index(max(pct))] += 100 - sum(pct)
    return pct


def table(headers, rows, align=None, total_row=None, status_col=None,
          caption=None, swatch_col=None, widths=None, width='100%'):
    """A compact bordered table.

    headers     list of header texts
    rows        list of row lists (text values, escaped here); a dict
                {'band': text} is a full width group heading row
                ({'strong': True} draws it as a solid blue band)
    align       list of 'l' / 'r' / 'c' per column, default left
    total_row   optional row list, drawn bold on a shaded band at the bottom
    status_col  optional column index whose cell is colored by status_key()
    caption     optional bold line above the table
    swatch_col  optional column index whose cell gets a color swatch, keyed by
                status_key() of the cell text
    widths      optional relative column widths (any units, scaled to 100%).
                Fixed layout: every table built with the same widths lines up
                column for column, whatever its content. Long text wraps in
                its own column; right aligned (number) cells never wrap.
    width       table width when widths is given ('100%' or e.g. '60%')
    """
    ncol = len(headers)
    align = list(align or [])
    align = [({'r': 'right', 'c': 'center'}.get(a, 'left')) for a in align]
    align += ['left'] * (ncol - len(align))
    pct = _widths_pct(widths, ncol)
    num_extra = ['white-space:nowrap;' if a == 'right' else
                 'word-wrap:break-word;' for a in align]

    out = []
    if caption:
        out.append('<div style="font-family:{};font-size:12px;font-weight:bold;'
                   'color:{};margin:8px 0 2px 0;">{}</div>'
                   .format(FONT, HEADING, esc(caption)))
    layout = ''
    if pct is not None:
        layout = 'table-layout:fixed;width:{};'.format(width)
    out.append('<table style="border-collapse:collapse;font-family:{};'
               'font-size:12px;margin:2px 0 6px 0;{}">'.format(FONT, layout))
    if pct is not None:
        out.append('<colgroup>')
        for p in pct:
            out.append('<col style="width:{}%;" />'.format(p))
        out.append('</colgroup>')
    out.append('<tr>')
    for i, h in enumerate(headers):
        wrap = 'word-wrap:break-word;' if pct is not None else 'white-space:nowrap;'
        out.append('<th style="{}">{}</th>'.format(
            _cell_style(align[i], 'background:{};font-weight:bold;color:{};{}'
                        .format(HEADER_BG, TEXT, wrap)), esc(h)))
    out.append('</tr>')

    for r, row in enumerate(rows):
        if isinstance(row, dict):
            # Band row: one cell across the table, a heading inside it.
            # {'band': text} for a group heading, {'band': text, 'strong': True}
            # for a group total line.
            style = ('padding:4px 8px;border:1px solid {};text-align:left;'
                     'font-weight:bold;color:{};background:{};'
                     'word-wrap:break-word;').format(
                         BORDER, '#FFFFFF' if row.get('strong') else HEADING,
                         BAR_BG if row.get('strong') else HEADER_BG)
            out.append('<tr><td colspan="{}" style="{}">{}</td></tr>'.format(
                ncol, style, esc(row.get('band'))))
            continue
        bg = ZEBRA_BG if r % 2 else ROW_BG
        out.append('<tr>')
        cells = list(row) + [''] * (ncol - len(row))
        for i, cell in enumerate(cells[:ncol]):
            extra = 'background:{};color:{};{}'.format(bg, TEXT, num_extra[i])
            body = esc(cell)
            if status_col is not None and i == status_col:
                key = status_key(cell)
                if key is not None:
                    extra = 'background:{};color:{};font-weight:bold;{}'.format(
                        STATUS_COLORS[key], STATUS_TEXT[key], STATUS_BORDER)
            if swatch_col is not None and i == swatch_col:
                key = status_key(cell)
                if key is not None:
                    body = swatch(key) + body
            out.append('<td style="{}">{}</td>'.format(_cell_style(align[i], extra), body))
        out.append('</tr>')

    if total_row is not None:
        cells = list(total_row) + [''] * (ncol - len(total_row))
        out.append('<tr>')
        for i, cell in enumerate(cells[:ncol]):
            out.append('<td style="{}">{}</td>'.format(
                _cell_style(align[i], 'background:{};color:{};font-weight:bold;'
                            'border-top:2px solid {};{}'.format(
                                TOTAL_BG, TEXT, HEADING, num_extra[i])),
                esc(cell)))
        out.append('</tr>')
    out.append('</table>')
    return ''.join(out)


def callout(text, kind='info'):
    """A highlighted box. kind: 'warn' (amber), 'error' (red), 'info' (blue),
    'ok' (green), 'gray' (the GRAY plan status), 'red' (the RED plan
    status). An unknown kind falls back to 'info'."""
    border, bg, color = CALLOUT_STYLES.get(kind, CALLOUT_STYLES['info'])
    return ('<div style="font-family:{};border-left:5px solid {};background:{};'
            'color:{};padding:5px 10px;margin:4px 0;font-size:12px;">{}</div>'
            ).format(FONT, border, bg, color, esc(text))


def keyvalue(rows):
    """Two column label / value grid. rows: [(label, value), ...]."""
    out = ['<table style="border-collapse:collapse;font-family:{};'
           'font-size:12px;margin:2px 0 6px 0;">'.format(FONT)]
    for label, value in rows:
        out.append('<tr><td style="padding:2px 12px 2px 0;color:{};'
                   'white-space:nowrap;">{}</td>'
                   '<td style="padding:2px 0;font-weight:bold;color:{};">{}</td></tr>'
                   .format(MUTED, esc(label), TEXT, esc(value)))
    out.append('</table>')
    return ''.join(out)


def note(text):
    """Small muted paragraph."""
    return ('<div style="font-family:{};font-size:11px;color:{};'
            'margin:3px 0;">{}</div>').format(FONT, MUTED, esc(text))


def paragraph(text, bold_lead=None):
    """Normal text, with an optional bold lead in sentence."""
    lead = ''
    if bold_lead:
        lead = '<b>{}</b> '.format(esc(bold_lead))
    return _wrap(lead + esc(text), margin='4px 0')


def emit(output, html, fallback, logger=None, tool='RJA tool'):
    """Print one themed section with output.print_html, or run fallback()
    (plain print_md text) when print_html is missing or throws. A failure is
    logged, never silent. Returns True when the HTML printed.

    The one emit path for themed consoles (Plan B, 2026-11-18). Duct
    Performance still has its own copy in duct_perf_run._emit_html."""
    try:
        output.print_html(html)
        return True
    except Exception as ex:
        if logger is not None:
            logger.warning('{}: output.print_html failed ({}: {}), plain text '
                           'printed instead.'.format(tool, type(ex).__name__, ex))
    try:
        fallback()
    except Exception as ex:
        if logger is not None:
            logger.error('{}: plain text fallback failed too ({}: {}).'.format(
                tool, type(ex).__name__, ex))
    return False


def markdown_table(headers, rows):
    """The same rows as a markdown table, for the print_md fallback."""
    def _md(v):
        return esc(v).replace('|', '/')
    lines = ['| ' + ' | '.join(_md(h) for h in headers) + ' |',
             '| ' + ' | '.join('---' for _h in headers) + ' |']
    for row in rows:
        lines.append('| ' + ' | '.join(_md(c) for c in row) + ' |')
    return '\n'.join(lines)
