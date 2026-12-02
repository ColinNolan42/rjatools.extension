# -*- coding: ascii -*-
# Gas Sizer.pushbutton/script.py
# IFGC Longest Run gas pipe sizing with the gas one-line diagram as an
# output (Colin, 2026-12-02): dialog -> pick the gas meter, or the first new
# pipe on an existing building -> checks -> sizes written -> diagram drawn,
# one undo.
#
# The pipeline lives in lib/gas_run.py (run_sizer), shared with Size Gas and
# the headless entry; the drawing in lib/oneline_run.py, shared with
# One-Line. This button is the dialog and the pick only.
#
# IronPython 2.7 / PyRevit

import os
import sys

from pyrevit import script, forms

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument
output = script.get_output()

_lib_dir = os.path.normpath(
    os.path.join(os.path.dirname(__file__), '..', '..', '..', 'lib'))
if _lib_dir not in sys.path:
    sys.path.insert(0, _lib_dir)

import gas_run

gas_run.run_sizer(doc, uidoc, output, forms)
