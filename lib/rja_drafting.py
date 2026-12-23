# -*- coding: ascii -*-
# rja_drafting.py
# The RJA table look for drafting views, shared by every tool that draws a
# schedule (Water Performance, the WSFU take-off, Duct Performance): RJA blue
# title bands, shaded header rows, banded body rows, a shaded totals row and a
# heavier outer border, all with "RJA Table" text types (Colin, 2026-10-20:
# "a little bit more flair"; 2026-10-21: the duct tables use it too).
#
# At the drafting view's 1:1 scale model feet are paper feet, so every
# dimension here is printed inches / 12. Every helper fails soft: a piece
# that cannot be drawn is skipped, never the whole view.
#
# View scale (2026-11-20): a view that is not 1:1 (the Gas One-Line draws
# at 1:100) passes its scale to _Style(doc, scale). The constants below
# (PAD, ROW_H, HEAD_H, TEXT_H, CHAR_W) are then multiplied by it wherever a
# helper uses them, so the cells grow with the text, which Revit already
# prints at paper size. Positions and widths a caller passes in are model
# feet and are never scaled again; a caller that sizes a band from BAND_H
# multiplies by the scale itself. Scale 1 (the default, every other tool)
# draws exactly as before.
#
# The names keep their leading underscore from water_drafting, where they
# started, so the callers did not change.
#
# IronPython 2.7

from Autodesk.Revit.DB import (
    XYZ, Line, TextNote, TextNoteOptions, TextNoteType,
    ViewDrafting, ViewFamily, ViewFamilyType, Viewport,
    FilteredElementCollector, BuiltInCategory, CurveLoop, FilledRegion,
    FilledRegionType, OverrideGraphicSettings, ElementId, Color,
    FillPatternElement, BuiltInParameter, HorizontalTextAlignment)

PAD = 0.004        # text inset from the cell edge, about 1/24 in
HEAD_H = 0.030     # header row height, about 3/8 in
ROW_H = 0.022      # data row height, about 1/4 in
TEXT_H = 0.018     # plain text line height, about 1/5 in
GAP = 0.020        # gap between blocks
RJA_BLUE = (0, 112, 192)
HEAD_FILL = (221, 235, 247)     # header rows, label cells
ZEBRA_FILL = (244, 247, 251)    # every other body row
TOTALS_FILL = (189, 215, 238)   # totals row
# Revit swaps pure black and pure white to stand out from the drawing
# background, whatever is drawn behind them: white titles turned black on the
# blue bands (light background) and black cells turned white on the pale rows
# (dark background). Off black, off white and a fill under every cell keep a
# table the same on both, and in print (Colin, 2026-12-23). Text with no fill
# behind it stays pure black ("loose") so Revit can swap it.
WHITE = (254, 254, 254)         # band titles
PAPER = (254, 254, 254)         # body rows with no other shading
INK = (31, 31, 31)              # text on a fill
GRID = (192, 192, 192)          # cell lines
BAND_H = 0.036                  # title band, about 7/16 in
SUB_BAND_H = 0.028              # section band, about 11/32 in
OUTER_WEIGHT = 5                # outer border line weight
CHAR_W = 0.0062                 # average character width, plain text
BOLD_CHAR_W = 0.0068            # average character width, bold text


class _Style(object):
    """Text types, solid fill and filled region type for one drafting view.

    RJA text types are made once per project by duplicating the project's
    first text type: "RJA Table Cell" and "RJA Table Cell Bold" (INK, on a
    fill), "RJA Table Band" (bold, WHITE, 1/8 in) and "RJA Table Text" and
    "RJA Table Bold" (pure black, off the fills). All have a transparent
    background so the shaded rows show through. If a type cannot be made the project's
    first text type is used instead, so the table still draws.

    scale: the drafting view's scale (view.Scale), 1 for a 1:1 view.
    """

    def __init__(self, doc, scale=1.0):
        self.doc = doc
        self.scale = float(scale or 1.0)
        base = _text_note_type_id(doc)
        self.types = {
            "text": _ensure_text_type(doc, base, "RJA Table Cell", rgb=INK),
            "bold": _ensure_text_type(doc, base, "RJA Table Cell Bold",
                                      bold=True, rgb=INK),
            "loose": _ensure_text_type(doc, base, "RJA Table Text",
                                       rgb=(0, 0, 0)),
            "loose_bold": _ensure_text_type(doc, base, "RJA Table Bold",
                                            bold=True, rgb=(0, 0, 0)),
            "title": _ensure_text_type(doc, base, "RJA Table Band",
                                       bold=True, rgb=WHITE,
                                       size_ft=1.0 / 8.0 / 12.0),
        }
        self.fill_id = _solid_fill_id(doc)
        self.region_type_id = None
        for frt in FilteredElementCollector(doc).OfClass(FilledRegionType):
            self.region_type_id = frt.Id
            break


def _k(st):
    """The view scale a style was made for, 1 when there is none (a 1:1
    view, or the stand ins the CPython tests pass)."""
    try:
        return float(getattr(st, "scale", 1.0) or 1.0)
    except Exception:
        return 1.0


def _t(st, view, x, y, value, kind="text", align="left"):
    """A TextNote whose origin is the TOP of the text box, flowing down.
    align "center" or "right" puts x at the middle or right of the text."""
    if not value:
        return None
    try:
        k = _k(st)
        opts = TextNoteOptions(st.types[kind])
        if align == "center":
            opts.HorizontalAlignment = HorizontalTextAlignment.Center
        elif align == "right":
            opts.HorizontalAlignment = HorizontalTextAlignment.Right
        pad = PAD * k if align == "left" else (
            -PAD * k if align == "right" else 0.0)
        return TextNote.Create(st.doc, view.Id,
                               XYZ(x + pad, y - PAD * k, 0.0),
                               str(value), opts)
    except Exception:
        return None


def _fill(st, view, x0, top, x1, bottom, rgb):
    """A solid filled rectangle drawn in rgb, edges in the same colour."""
    if st.region_type_id is None or x1 <= x0 or top <= bottom:
        return
    pts = [XYZ(x0, bottom, 0.0), XYZ(x1, bottom, 0.0),
           XYZ(x1, top, 0.0), XYZ(x0, top, 0.0)]
    loop = CurveLoop()
    for i in range(4):
        loop.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    try:
        region = FilledRegion.Create(st.doc, st.region_type_id, view.Id, [loop])
        color = Color(rgb[0], rgb[1], rgb[2])
        ogs = OverrideGraphicSettings()
        ogs.SetSurfaceForegroundPatternColor(color)
        ogs.SetProjectionLineColor(color)
        if st.fill_id != ElementId.InvalidElementId:
            ogs.SetSurfaceForegroundPatternId(st.fill_id)
        view.SetElementOverrides(region.Id, ogs)
    except Exception:
        pass


def _line(st, view, x0, y0, x1, y1, weight=None):
    try:
        curve = st.doc.Create.NewDetailCurve(
            view, Line.CreateBound(XYZ(x0, y0, 0.0), XYZ(x1, y1, 0.0)))
        ogs = OverrideGraphicSettings()
        ogs.SetProjectionLineColor(Color(GRID[0], GRID[1], GRID[2]))
        if weight:
            ogs.SetProjectionLineWeight(weight)
        view.SetElementOverrides(curve.Id, ogs)
    except Exception:
        pass


def _band(st, view, ox, top, width, title, right_text, height):
    """RJA blue band with a white title, optional text at its right end.
    Returns the y of its bottom edge."""
    k = _k(st)
    bottom = top - height
    _fill(st, view, ox, top, ox + width, bottom, RJA_BLUE)
    inset = (height - TEXT_H * k) / 2.0
    _t(st, view, ox, top - inset + PAD * k, title, "title")
    if right_text:
        _t(st, view, ox + width, top - inset + PAD * k, right_text, "title",
           "right")
    return bottom


def _info_grid(st, view, ox, top, widths, rows):
    """Label / value grid: even columns are shaded bold labels."""
    row_h = ROW_H * _k(st)
    xs = [ox]
    for w in widths:
        xs.append(xs[-1] + w)
    bottom = top - row_h * len(rows)
    for r, row in enumerate(rows):
        row_top = top - row_h * r
        for c, value in enumerate(row):
            label = (c % 2 == 0)
            _fill(st, view, xs[c], row_top, xs[c + 1], row_top - row_h,
                  HEAD_FILL if label else PAPER)
            _t(st, view, xs[c], row_top, value, "bold" if label else "text")
    for r in range(len(rows) + 1):
        _line(st, view, ox, top - row_h * r, xs[-1], top - row_h * r)
    for x in xs:
        _line(st, view, x, top, x, bottom)
    _outline(st, view, ox, top, xs[-1], bottom)
    return bottom


def _note_panel(st, view, ox, top, width, lines, chars=None):
    """Plain lines in a lightly shaded, outlined panel. Returns its bottom."""
    k = _k(st)
    wrapped = []
    for line in lines:
        wrapped.extend(_wrap(line, chars or int(width / (CHAR_W * k))))
    bottom = top - TEXT_H * k * len(wrapped) - 2.0 * PAD * k
    _fill(st, view, ox, top, ox + width, bottom, ZEBRA_FILL)
    y = top - PAD * k
    for line in wrapped:
        _t(st, view, ox, y, line)
        y -= TEXT_H * k
    _outline(st, view, ox, top, ox + width, bottom)
    return bottom


def _outline(st, view, x0, top, x1, bottom):
    for a, b in (((x0, top), (x1, top)), ((x1, top), (x1, bottom)),
                 ((x1, bottom), (x0, bottom)), ((x0, bottom), (x0, top))):
        _line(st, view, a[0], a[1], b[0], b[1], OUTER_WEIGHT)


def text_width(text, bold=False, scale=1.0):
    """Estimated width (feet) of a cell holding text: its characters at the
    average width, on the generous side, plus the inset on both sides.
    scale: the view scale (model feet per paper foot)."""
    return (len(str(text)) * (BOLD_CHAR_W if bold else CHAR_W)
            + 2.0 * PAD) * float(scale or 1.0)


def column_needs(headers, rows, totals_row=False, scale=1.0):
    """(needs, band_need): the width each column needs for its longest text
    (header in bold, bold and totals rows in bold), and the width a heading
    row ({'band': text}) needs across the whole table, in model feet at the
    view scale."""
    needs = [text_width(h, True, scale) for h in headers]
    band_need = 0.0
    last = len(rows) - 1
    for r, row in enumerate(rows):
        bold = totals_row and r == last
        if isinstance(row, dict):
            if "band" in row:
                if row.get("band"):
                    band_need = max(band_need,
                                    text_width(row["band"], True, scale))
                continue
            bold = bold or bool(row.get("bold"))
            row = row.get("cells") or []
        for c, value in enumerate(row):
            if c < len(needs) and value:
                needs[c] = max(needs[c], text_width(value, bold, scale))
    return needs, band_need


def table_need(headers, rows, totals_row=False, scale=1.0):
    """Narrowest table width that holds every text of the table."""
    needs, band_need = column_needs(headers, rows, totals_row, scale)
    return max(sum(needs, 0.0), band_need)


def fit_widths(needs, fractions, target):
    """Column widths that hold each column's need (feet), sharing target
    out by fractions (Colin, 2026-11-09: widen, never clip, never wrap).

    A column whose share is under its need gets its need, and the rest of
    target is shared again by fractions over the others, until every column
    holds its text. When the needs add up past target the table is just
    their sum, so it widens instead."""
    n = len(needs)
    total_f = float(sum(fractions)) or 1.0
    fixed = [False] * n
    while True:
        left = target - sum([needs[i] for i in range(n) if fixed[i]], 0.0)
        free_f = sum([fractions[i] for i in range(n) if not fixed[i]], 0.0)
        widths = []
        grew = False
        for i in range(n):
            if fixed[i]:
                widths.append(needs[i])
                continue
            share = left * fractions[i] / free_f if free_f > 0 else 0.0
            if share < needs[i] - 1e-12:
                fixed[i] = True
                grew = True
            widths.append(share)
        if not grew:
            return widths


def _styled_table(st, view, ox, top, columns, rows, groups=None,
                  totals_row=False, left_cols=(0,), fit=False):
    """A gridded table in the RJA look.

    columns: [(header, width)]. rows: [[cell, ...]]. groups: optional
    [(label, column span)] drawn as a row above the headers. With totals_row
    the last row is shaded and bold. Columns in left_cols are left aligned,
    the rest centred. Returns the y of the bottom edge.

    A row may also be a dict:
      {'band': text}                  a full width heading row, shaded like
                                      the header, bold text from the left;
                                      the banding of the rows under it
                                      starts again
      {'cells': [...], 'bold': True}  a body row drawn in bold
    fit True widens any column narrower than its longest text, and the last
    column when a heading row is longer than the table, so no text runs
    over its cell (Colin, 2026-11-09: no cell is ever clipped).
    """
    k = _k(st)
    row_h = ROW_H * k
    widths = [c[1] for c in columns]
    if fit:
        needs, band_need = column_needs([c[0] for c in columns], rows,
                                        totals_row, k)
        widths = [max(w, n) for w, n in zip(widths, needs)]
        short = band_need - sum(widths, 0.0)
        if short > 0 and widths:
            widths[-1] += short
    xs = [ox]
    for w in widths:
        xs.append(xs[-1] + w)
    right = xs[-1]

    head_top = top
    if groups:
        group_bottom = top - row_h
        _fill(st, view, ox, top, right, group_bottom, HEAD_FILL)
        col = 0
        for label, span in groups:
            x0, x1 = xs[col], xs[col + span]
            if label:
                _t(st, view, (x0 + x1) / 2.0, top, label, "bold", "center")
                _line(st, view, x0, group_bottom, x1, group_bottom)
            _line(st, view, x0, top, x0, group_bottom)
            col += span
        head_top = group_bottom

    head_bottom = head_top - HEAD_H * k
    _fill(st, view, ox, head_top, right, head_bottom, HEAD_FILL)
    row_tops = [head_bottom]
    for _ in rows:
        row_tops.append(row_tops[-1] - row_h)
    bottom = row_tops[-1]

    last = len(rows) - 1
    band = [isinstance(row, dict) and "band" in row for row in rows]
    stripe = 0
    for r in range(len(rows)):
        if band[r]:
            _fill(st, view, ox, row_tops[r], right, row_tops[r + 1],
                  HEAD_FILL)
            stripe = 0
            continue
        if totals_row and r == last:
            _fill(st, view, ox, row_tops[r], right, row_tops[r + 1],
                  TOTALS_FILL)
        else:
            _fill(st, view, ox, row_tops[r], right, row_tops[r + 1],
                  ZEBRA_FILL if stripe % 2 == 1 else PAPER)
        stripe += 1

    _line(st, view, ox, head_bottom, right, head_bottom)
    for y in row_tops[1:-1]:
        _line(st, view, ox, y, right, y)
    if totals_row and rows:
        _line(st, view, ox, row_tops[last], right, row_tops[last], 3)
    # Column lines stop at a heading row so its text reads as one band.
    seg_top = head_top
    for r in range(len(rows) + 1):
        if r == len(rows) or band[r]:
            seg_bottom = row_tops[r]
            if seg_bottom < seg_top:
                for x in xs[1:-1]:
                    _line(st, view, x, seg_top, x, seg_bottom)
            if r < len(rows):
                seg_top = row_tops[r + 1]
    _outline(st, view, ox, top, right, bottom)

    for c, column in enumerate(columns):
        header = column[0]
        if c in left_cols:
            _t(st, view, xs[c], head_top, header, "bold")
        else:
            _t(st, view, (xs[c] + xs[c + 1]) / 2.0, head_top, header,
               "bold", "center")
    for r, row in enumerate(rows):
        if band[r]:
            text = row.get("band")
            _t(st, view, ox, row_tops[r], text, "bold")
            continue
        bold = (totals_row and r == last)
        if isinstance(row, dict):
            bold = bold or bool(row.get("bold"))
            row = row.get("cells") or []
        kind = "bold" if bold else "text"
        for c, value in enumerate(row):
            if c >= len(widths):
                break
            if not value:   # TextNote.Create rejects an empty string
                continue
            if c in left_cols:
                _t(st, view, xs[c], row_tops[r], value, kind)
            else:
                _t(st, view, (xs[c] + xs[c + 1]) / 2.0, row_tops[r], value,
                   kind, "center")
    return bottom


def _ensure_text_type(doc, base_id, name, bold=False, rgb=None, size_ft=None):
    """The TextNoteType called name, made from base_id when missing.

    I believe TEXT_STYLE_BOLD, LINE_COLOR (BGR packed int), TEXT_BACKGROUND
    (1 = transparent) and TEXT_SIZE are the right BuiltInParameters; each is
    set on its own so one that does not apply only loses that one look.
    Falls back to base_id.
    """
    if base_id is None:
        return None
    for tnt in FilteredElementCollector(doc).OfClass(TextNoteType):
        try:
            p = tnt.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
            if p is not None and p.AsString() == name:
                return tnt.Id
        except Exception:
            continue
    try:
        new_type = doc.GetElement(base_id).Duplicate(name)
    except Exception:
        return base_id
    settings = [(BuiltInParameter.TEXT_BACKGROUND, 1),
                (BuiltInParameter.TEXT_STYLE_BOLD, 1 if bold else 0)]
    if rgb is not None:
        settings.append((BuiltInParameter.LINE_COLOR,
                         rgb[0] + rgb[1] * 256 + rgb[2] * 65536))
    if size_ft is not None:
        settings.append((BuiltInParameter.TEXT_SIZE, float(size_ft)))
    for bip, value in settings:
        try:
            p = new_type.get_Parameter(bip)
            if p is not None and not p.IsReadOnly:
                p.Set(value)
        except Exception:
            pass
    # Fallback for the colour: the Type Properties "Color" parameter by name,
    # in case LINE_COLOR is not the one that holds it in this Revit version.
    if rgb is not None:
        try:
            p = new_type.LookupParameter("Color")
            if p is not None and not p.IsReadOnly:
                p.Set(rgb[0] + rgb[1] * 256 + rgb[2] * 65536)
        except Exception:
            pass
    return new_type.Id


def _solid_fill_id(doc):
    for fp in FilteredElementCollector(doc).OfClass(FillPatternElement):
        try:
            if fp.GetFillPattern().IsSolidFill:
                return fp.Id
        except Exception:
            pass
    return ElementId.InvalidElementId


def _new_drafting_view(doc, name):
    drafting_type_id = _drafting_view_type_id(doc)
    if drafting_type_id is None or _text_note_type_id(doc) is None:
        return None
    try:
        view = ViewDrafting.Create(doc, drafting_type_id)
        view.Scale = 1
    except Exception:
        return None
    _name_view(view, name)
    return view


def _legend_swatch(doc, view, region_type_id, x0, y0, size, color, fill_id):
    """A small square filled with the same color the plan uses."""
    pts = [XYZ(x0, y0, 0.0), XYZ(x0 + size, y0, 0.0),
           XYZ(x0 + size, y0 + size, 0.0), XYZ(x0, y0 + size, 0.0)]
    loop = CurveLoop()
    for i in range(4):
        loop.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    try:
        region = FilledRegion.Create(doc, region_type_id, view.Id, [loop])
        ogs = OverrideGraphicSettings()
        ogs.SetSurfaceForegroundPatternColor(color)
        if fill_id != ElementId.InvalidElementId:
            ogs.SetSurfaceForegroundPatternId(fill_id)
        view.SetElementOverrides(region.Id, ogs)
    except Exception:
        pass


def _wrap(text, width):
    """Wrap on spaces. The basis lines are long sentences and a drafting view
    TextNote does not wrap itself unless it is given a width."""
    words = str(text).split()
    if not words:
        return [""]
    lines = []
    current = words[0]
    for word in words[1:]:
        if len(current) + 1 + len(word) <= width:
            current = current + " " + word
        else:
            lines.append(current)
            current = word
    lines.append(current)
    return lines


def _drafting_view_type_id(doc):
    for vft in FilteredElementCollector(doc).OfClass(ViewFamilyType).ToElements():
        try:
            if vft.ViewFamily == ViewFamily.Drafting:
                return vft.Id
        except Exception:
            continue
    return None


def _text_note_type_id(doc):
    """The first TextNoteType in the project.

    Arbitrary, and deliberately the same arbitrary choice the Duct Velocity
    schedule makes, so both tools' tables come out in the same text style. In
    RJA's template this lands on 3/32" Arial. Change the text type in the view
    afterwards if a job wants something else.
    """
    try:
        collector = FilteredElementCollector(doc).OfClass(TextNoteType)
        for tnt in collector.ToElements():
            return tnt.Id
    except Exception:
        pass
    return None


def _title_block_type_id(doc):
    try:
        collector = (FilteredElementCollector(doc)
                     .OfCategory(BuiltInCategory.OST_TitleBlocks)
                     .WhereElementIsElementType())
        for tb in collector.ToElements():
            return tb.Id
    except Exception:
        pass
    return None


def _hide_viewport_title(doc, viewport):
    """Switch a new viewport to the title-less type, "None" in RJA's template.

    Every viewport the tools place defaults to None, not the template's
    RJA - Double Line (Colin, 2026-10-21).

    The types come from viewport.GetValidTypes(), confirmed live (Revit 2026,
    lists None, RJA - Double Line, the Single Line variants). The old way
    sampled viewports already on sheets and found nothing when no viewport in
    the model used None yet. The name is read through SYMBOL_NAME_PARAM
    because .Name can throw in pyRevit's IronPython. Cosmetic only, so it
    never breaks the run.
    """
    try:
        for type_id in viewport.GetValidTypes():
            vp_type = doc.GetElement(type_id)
            param = vp_type.get_Parameter(
                BuiltInParameter.SYMBOL_NAME_PARAM) if vp_type else None
            name = param.AsString() if param is not None else None
            if name is not None and name.strip().lower() in ("none", "no title"):
                viewport.ChangeTypeId(type_id)
                return True
    except Exception:
        pass
    return False


# Public name for the pushbutton scripts.
set_viewport_type_none = _hide_viewport_title


def _name_view(view, base_name):
    """View names must be unique in the project, so fall back with a suffix."""
    for attempt in range(1, 20):
        candidate = base_name if attempt == 1 else "{} ({})".format(
            base_name, attempt)
        try:
            view.Name = candidate
            return candidate
        except Exception:
            continue
    return None


def place_mark(doc, view, point, text, symbol, text_type_id):
    """One circled mark on a plan: the keynote circle family with its Label
    set to text, or '(text)' as a text note when the family is not loaded or
    its Label cannot take the text. Returns (placed, why the circle was not
    used or None); placed False means nothing is on the plan. Call inside a
    transaction."""
    why = None
    if symbol is not None:
        inst = None
        try:
            inst = doc.Create.NewFamilyInstance(point, symbol, view)
            label = inst.LookupParameter('Label')
            if label is None:
                why = 'its family has no Label parameter'
            elif label.IsReadOnly:
                why = 'its Label is read only'
            else:
                kind = str(label.StorageType)
                if kind == 'String':
                    done = label.Set(text)
                elif kind == 'Integer' and text.isdigit():
                    done = label.Set(int(text))
                else:
                    done = False
                if done is not False:
                    return True, None
                why = 'its Label would not take "%s"' % text
        except Exception as ex:
            why = 'Revit refused it: %s' % ex
        # an unnumbered circle is worse than none
        if inst is not None:
            try:
                doc.Delete(inst.Id)
            except Exception as ex:
                why = '%s, and the blank circle could not be deleted: %s' % (why, ex)
    if text_type_id is None:
        return False, why or 'the project has no text type'
    try:
        TextNote.Create(doc, view.Id, point, '(%s)' % text,
                        TextNoteOptions(text_type_id))
    except Exception as ex:
        return False, '%s; text note: %s' % (why, ex) if why else 'text note: %s' % ex
    return True, why
