# -*- coding: ascii -*-
"""
gas_tables.py

IFGC gas pipe sizing table loader and lookup.

Loads ifgc_gas_sizing_tables.json (co-located in lib/) and provides
lookup functions used by sizing_engine.py.

Pure data module. No Revit API calls. Raises ValueError on bad inputs
so the caller can log and surface the error.

Per 2024 IFGC Appendix A, Section A103.1 Step 5: when the actual pipe
length does not match a row in the table, the NEXT LONGER row is used.
This is conservative (lower capacity for the same pipe size).

Supported materials and tables:
    Schedule 40 Steel   402.4(1)-(7) natural, 402.4(25)-(28) propane
    Semirigid Copper    402.4(8)-(14) natural, 402.4(29)-(31) propane
    CSST                402.4(15)-(19) natural, 402.4(32)-(34) propane
    PE Plastic Pipe     402.4(20)-(24) natural, 402.4(35)-(37) propane

IronPython 2.7 compatible. Pure ASCII source.
"""

import os
import json


# ---------------------------------------------------------------------------
# Module-level data load
# ---------------------------------------------------------------------------

_HERE = os.path.dirname(os.path.abspath(__file__))
_JSON_PATH = os.path.join(_HERE, "ifgc_gas_sizing_tables.json")

_DATA = None  # Populated by _load() on first access


def _load():
    """Load the JSON file once and cache it at module level."""
    global _DATA
    if _DATA is not None:
        return _DATA

    if not os.path.isfile(_JSON_PATH):
        raise IOError(
            "IFGC sizing tables JSON not found at: " + _JSON_PATH +
            ". Expected ifgc_gas_sizing_tables.json in the lib/ folder "
            "next to gas_tables.py."
        )

    f = open(_JSON_PATH, "r")
    try:
        _DATA = json.load(f)
    finally:
        f.close()

    if "tables" not in _DATA:
        raise ValueError(
            "IFGC sizing tables JSON is malformed: missing 'tables' key."
        )

    return _DATA


def _tables():
    """Return the tables dict from the loaded JSON."""
    return _load()["tables"]


def code_edition():
    """The code edition the tables were taken from, e.g. '2024 IFGC'."""
    return str(_load().get("code", "IFGC"))


# ---------------------------------------------------------------------------
# Material support
# ---------------------------------------------------------------------------

SUPPORTED_MATERIALS = (
    "Schedule 40 Steel",
    "Semirigid Copper Tubing",
    "CSST",
    "Polyethylene Plastic Pipe",
)


# ---------------------------------------------------------------------------
# Table options - used by Size Gas dialog to populate the sizing table list.
# Each entry maps a human-readable label to a specific IFGC table.
# "inlet_pressure_psi" is 0.7 for the under 2 psi and in. w.c. tables, a
# placeholder below HIGH_PRESSURE_THRESHOLD_PSI, never None.
# ---------------------------------------------------------------------------

TABLE_OPTIONS = [
    # --- Schedule 40 Steel - Natural gas ---
    {
        "label":   "Sched 40 Steel - Natural, <2 psi, 0.3\" w.c.  [402.4(1)]",
        "table_id": "402.4(1)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Sched 40 Steel - Natural, <2 psi, 0.5\" w.c.  [402.4(2)]",
        "table_id": "402.4(2)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Sched 40 Steel - Natural, <2 psi (supply >= 8.0\" w.c.), 3.0\" w.c. drop  [402.4(3)]",
        "table_id": "402.4(3)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Sched 40 Steel - Natural, <2 psi (supply >= 11.0\" w.c.), 6.0\" w.c. drop  [402.4(4)]",
        "table_id": "402.4(4)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Sched 40 Steel - Natural, 2 psi, 1 psi drop  [402.4(5)]",
        "table_id": "402.4(5)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "Sched 40 Steel - Natural, 3 psi, 2 psi drop  [402.4(6)]",
        "table_id": "402.4(6)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 3.0,
    },
    {
        "label":   "Sched 40 Steel - Natural, 5 psi, 3.5 psi drop  [402.4(7)]",
        "table_id": "402.4(7)",
        "material": "Schedule 40 Steel",
        "gas":      "Natural",
        "inlet_pressure_psi": 5.0,
    },
    # --- Schedule 40 Steel - Propane ---
    {
        "label":   "Sched 40 Steel - Propane, 10 psi, 1 psi drop (1st to 2nd stage regulator)  [402.4(25)]",
        "table_id": "402.4(25)",
        "material": "Schedule 40 Steel",
        "gas":      "Propane",
        "inlet_pressure_psi": 10.0,
    },
    {
        "label":   "Sched 40 Steel - Propane, 10 psi, 3 psi drop (1st to 2nd stage regulator)  [402.4(26)]",
        "table_id": "402.4(26)",
        "material": "Schedule 40 Steel",
        "gas":      "Propane",
        "inlet_pressure_psi": 10.0,
    },
    {
        "label":   "Sched 40 Steel - Propane, 2 psi, 1 psi drop (2 psig service to regulator)  [402.4(27)]",
        "table_id": "402.4(27)",
        "material": "Schedule 40 Steel",
        "gas":      "Propane",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "Sched 40 Steel - Propane, 11.0\" w.c., 0.5\" w.c. drop (regulator to appliance)  [402.4(28)]",
        "table_id": "402.4(28)",
        "material": "Schedule 40 Steel",
        "gas":      "Propane",
        "inlet_pressure_psi": 0.7,
    },
    # --- Semirigid Copper Tubing - Natural gas ---
    {
        "label":   "Copper Tubing - Natural, <2 psi, 0.3\" w.c.  [402.4(8)]",
        "table_id": "402.4(8)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Copper Tubing - Natural, <2 psi, 0.5\" w.c.  [402.4(9)]",
        "table_id": "402.4(9)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Copper Tubing - Natural, <2 psi, 1.0\" w.c.  [402.4(10)]",
        "table_id": "402.4(10)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Copper Tubing - Natural, <2 psi (special), 17.0\" w.c. drop  [402.4(11)]",
        "table_id": "402.4(11)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Copper Tubing - Natural, 2 psi, 1 psi drop  [402.4(12)]",
        "table_id": "402.4(12)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "Copper Tubing - Natural, 2 psi, 1.5 psi drop (max 150 CFH, single house regulator)  [402.4(13)]",
        "table_id": "402.4(13)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "Copper Tubing - Natural, 5 psi, 3.5 psi drop  [402.4(14)]",
        "table_id": "402.4(14)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Natural",
        "inlet_pressure_psi": 5.0,
    },
    # --- Semirigid Copper Tubing - Propane ---
    {
        "label":   "Copper Tubing - Propane, 10 psi, 1 psi drop (1st to 2nd stage regulator)  [402.4(29)]",
        "table_id": "402.4(29)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Propane",
        "inlet_pressure_psi": 10.0,
    },
    {
        "label":   "Copper Tubing - Propane, 11.0\" w.c., 0.5\" w.c. drop (regulator to appliance)  [402.4(30)]",
        "table_id": "402.4(30)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Propane",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "Copper Tubing - Propane, 2 psi, 1 psi drop (2 psig service to regulator)  [402.4(31)]",
        "table_id": "402.4(31)",
        "material": "Semirigid Copper Tubing",
        "gas":      "Propane",
        "inlet_pressure_psi": 2.0,
    },
    # --- CSST - Natural gas ---
    {
        "label":   "CSST - Natural, <2 psi, 0.5\" w.c.  [402.4(15)]",
        "table_id": "402.4(15)",
        "material": "CSST",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "CSST - Natural, <2 psi (supply >= 8.0\" w.c.), 3.0\" w.c. drop  [402.4(16)]",
        "table_id": "402.4(16)",
        "material": "CSST",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "CSST - Natural, <2 psi (supply >= 11.0\" w.c.), 6.0\" w.c. drop  [402.4(17)]",
        "table_id": "402.4(17)",
        "material": "CSST",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "CSST - Natural, 2 psi, 1 psi drop  [402.4(18)]",
        "table_id": "402.4(18)",
        "material": "CSST",
        "gas":      "Natural",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "CSST - Natural, 5 psi, 3.5 psi drop  [402.4(19)]",
        "table_id": "402.4(19)",
        "material": "CSST",
        "gas":      "Natural",
        "inlet_pressure_psi": 5.0,
    },
    # --- CSST - Propane ---
    {
        "label":   "CSST - Propane, 11.0\" w.c., 0.5\" w.c. drop (regulator to appliance shutoff valve)  [402.4(32)]",
        "table_id": "402.4(32)",
        "material": "CSST",
        "gas":      "Propane",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "CSST - Propane, 2 psi, 1 psi drop (2 psi service to regulator)  [402.4(33)]",
        "table_id": "402.4(33)",
        "material": "CSST",
        "gas":      "Propane",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "CSST - Propane, 5 psi, 3.5 psi drop  [402.4(34)]",
        "table_id": "402.4(34)",
        "material": "CSST",
        "gas":      "Propane",
        "inlet_pressure_psi": 5.0,
    },
    # --- Polyethylene Plastic Pipe - Natural gas ---
    {
        "label":   "PE Plastic Pipe - Natural, <2 psi, 0.3\" w.c.  [402.4(20)]",
        "table_id": "402.4(20)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "PE Plastic Pipe - Natural, <2 psi, 0.5\" w.c.  [402.4(21)]",
        "table_id": "402.4(21)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "PE Plastic Pipe - Natural, 2 psi, 1 psi drop  [402.4(22)]",
        "table_id": "402.4(22)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Natural",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "PE Plastic Pipe - Natural, <2 psi, 0.3\" w.c. (CTS tubing)  [402.4(23)]",
        "table_id": "402.4(23)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "PE Plastic Pipe - Natural, <2 psi, 0.5\" w.c. (CTS tubing)  [402.4(24)]",
        "table_id": "402.4(24)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Natural",
        "inlet_pressure_psi": 0.7,
    },
    # --- Polyethylene Plastic Pipe - Propane ---
    {
        "label":   "PE Plastic Pipe - Propane, 11.0\" w.c., 0.5\" w.c. drop (regulator to building)  [402.4(35)]",
        "table_id": "402.4(35)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Propane",
        "inlet_pressure_psi": 0.7,
    },
    {
        "label":   "PE Plastic Pipe - Propane, 2 psi, 1 psi drop (2 psig service to regulator)  [402.4(36)]",
        "table_id": "402.4(36)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Propane",
        "inlet_pressure_psi": 2.0,
    },
    {
        "label":   "PE Plastic Pipe - Propane, 11.0\" w.c., 0.5\" w.c. drop (CTS tubing, regulator to building)  [402.4(37)]",
        "table_id": "402.4(37)",
        "material": "Polyethylene Plastic Pipe",
        "gas":      "Propane",
        "inlet_pressure_psi": 0.7,
    },
]

# Label -> option dict for fast lookup by label string
_LABEL_INDEX = {opt["label"]: opt for opt in TABLE_OPTIONS}


def get_table_options():
    """Return the full list of TABLE_OPTIONS dicts."""
    return list(TABLE_OPTIONS)


def get_table_option_labels():
    """Return just the label strings, in order."""
    return [opt["label"] for opt in TABLE_OPTIONS]


def get_table_option_by_label(label):
    """Return the TABLE_OPTIONS entry for a given label string.

    Args:
        label: Label string matching an entry in TABLE_OPTIONS.

    Returns:
        Dict with keys: label, table_id, material, gas, inlet_pressure_psi.

    Raises:
        ValueError: If label is not found.
    """
    opt = _LABEL_INDEX.get(label)
    if opt is None:
        raise ValueError(
            "Unknown sizing table option: '" + str(label) + "'."
        )
    return opt


def get_material_labels():
    """Return ordered list of unique pipe material names for the first dropdown."""
    seen = []
    for opt in TABLE_OPTIONS:
        m = opt["material"]
        if m not in seen:
            seen.append(m)
    return seen


def _short_label(opt):
    """Strip the material-abbreviation prefix from a TABLE_OPTIONS label.

    Labels are formatted as '<material abbrev> - <pressure/table info>'.
    Returns everything after the first ' - '.
    """
    label = opt["label"]
    idx = label.find(" - ")
    return label[idx + 3:] if idx >= 0 else label


def get_table_option_labels_for_material(material):
    """Return short label strings (pressure/table info only) for a given material.

    Args:
        material: Material string matching a TABLE_OPTIONS 'material' field.

    Returns:
        List of short label strings for the second dropdown.
    """
    return [_short_label(opt) for opt in TABLE_OPTIONS if opt["material"] == material]


def get_table_option_labels_for_material_and_gas(material, gas):
    """Short labels for one material AND one gas, in TABLE_OPTIONS order.

    Feeds the downstream-of-regulator dropdown: a regulator steps pressure
    down within the same pipe material and the same gas, so only those tables
    are offered.

    Args:
        material: Material string matching a TABLE_OPTIONS 'material' field.
        gas:      Gas string matching a TABLE_OPTIONS 'gas' field
                  ("Natural" or "Propane").
    """
    return [_short_label(opt) for opt in TABLE_OPTIONS
            if opt["material"] == material and opt["gas"] == gas]


def get_table_option_by_material_and_short_label(material, short_label):
    """Return the TABLE_OPTIONS entry matching a material and short label.

    Args:
        material:    Material string (e.g. 'Schedule 40 Steel').
        short_label: Short label string from get_table_option_labels_for_material().

    Returns:
        Dict with keys: label, table_id, material, gas, inlet_pressure_psi.

    Raises:
        ValueError: If no matching entry is found.
    """
    for opt in TABLE_OPTIONS:
        if opt["material"] == material and _short_label(opt) == short_label:
            return opt
    raise ValueError(
        "No table option found for material='{}' label='{}'.".format(
            material, short_label)
    )


# ---------------------------------------------------------------------------
# Table selection - legacy helper (Schedule 40 Steel default mapping)
# ---------------------------------------------------------------------------

def select_table(inlet_pressure_psi, pipe_material="Schedule 40 Steel"):
    """Select the default IFGC sizing table based on inlet pressure.

    Returns the most commonly used table for the given material and pressure.
    For precise table selection (specific pressure drop), use TABLE_OPTIONS
    and get_table_option_by_label() instead.

    Only the plain-vanilla pressure tiers are reachable here. Tables that
    represent a special/regulator-specific condition (e.g. 402.4(3)/(4)/(11)
    steel/copper <2 psi specials, 402.4(13) capped-load copper, 402.4(23)/(24)
    CTS tubing) are intentionally not selectable by this legacy helper --
    those require an explicit TABLE_OPTIONS pick, not a pressure-only guess.

    Schedule 40 Steel (natural gas):
        inlet_pressure < 2.0    -> 402.4(2)   0.5 in. w.c. drop
        inlet_pressure == 2.0   -> 402.4(5)   1 psi drop
        inlet_pressure == 3.0   -> 402.4(6)   2 psi drop
        inlet_pressure == 5.0   -> 402.4(7)   3.5 psi drop
        No 10 psi Schedule 40 Steel table exists for natural gas (1-7).

    Semirigid Copper Tubing (natural gas):
        inlet_pressure < 2.0    -> 402.4(9)   0.5 in. w.c. drop
        inlet_pressure == 2.0   -> 402.4(12)  1 psi drop
        inlet_pressure == 5.0   -> 402.4(14)  3.5 psi drop
        No 10 psi Copper Tubing table exists for natural gas (8-14).

    CSST (natural gas):
        inlet_pressure < 2.0    -> 402.4(15)  0.5 in. w.c. drop
        inlet_pressure == 2.0   -> 402.4(18)  1 psi drop
        inlet_pressure == 5.0   -> 402.4(19)  3.5 psi drop

    Polyethylene Plastic Pipe (natural gas):
        inlet_pressure < 2.0    -> 402.4(20)  0.3 in. w.c. drop
        inlet_pressure == 2.0   -> 402.4(22)  1 psi drop
        No 5 psi PE pipe table exists -- 402.4(23)/(24) are CTS tubing
        tables at <2 psi, not a higher-pressure pipe tier.

    Args:
        inlet_pressure_psi: Gas supply pressure at the meter, in PSI.
        pipe_material: Pipe material string from SUPPORTED_MATERIALS.

    Returns:
        Table ID string, e.g. "402.4(2)".

    Raises:
        ValueError: If pipe material is unsupported or pressure not supported.
    """
    if pipe_material not in SUPPORTED_MATERIALS:
        raise ValueError(
            "Unsupported pipe material: '" + str(pipe_material) + "'. "
            "Supported: " + ", ".join(SUPPORTED_MATERIALS) + "."
        )

    if inlet_pressure_psi is None:
        raise ValueError("Inlet pressure must not be None.")

    try:
        p = float(inlet_pressure_psi)
    except (TypeError, ValueError):
        raise ValueError(
            "Inlet pressure must be numeric, got: " + repr(inlet_pressure_psi)
        )

    if p <= 0:
        raise ValueError(
            "Inlet pressure must be positive, got: " + str(p) + " PSI."
        )

    if pipe_material == "Schedule 40 Steel":
        if p < 2.0:
            table_id = "402.4(2)"
        elif p <= 2.0:
            table_id = "402.4(5)"
        elif p <= 3.0:
            table_id = "402.4(6)"
        elif p <= 5.0:
            table_id = "402.4(7)"
        else:
            raise ValueError(
                "No IFGC table for Schedule 40 Steel at " + str(p) + " PSI. "
                "Max supported: 5 PSI (no 10 PSI natural gas table exists "
                "for this material)."
            )

    elif pipe_material == "Semirigid Copper Tubing":
        if p < 2.0:
            table_id = "402.4(9)"
        elif p <= 2.0:
            table_id = "402.4(12)"
        elif p <= 5.0:
            table_id = "402.4(14)"
        else:
            raise ValueError(
                "No IFGC table for Copper Tubing at " + str(p) + " PSI. "
                "Max supported: 5 PSI (no 10 PSI natural gas table exists "
                "for this material)."
            )

    elif pipe_material == "CSST":
        if p < 2.0:
            table_id = "402.4(15)"
        elif p <= 2.0:
            table_id = "402.4(18)"
        elif p <= 5.0:
            table_id = "402.4(19)"
        else:
            raise ValueError(
                "No IFGC table for CSST at " + str(p) + " PSI. "
                "Max supported: 5 PSI."
            )

    elif pipe_material == "Polyethylene Plastic Pipe":
        if p < 2.0:
            table_id = "402.4(20)"
        elif p <= 2.0:
            table_id = "402.4(22)"
        else:
            raise ValueError(
                "No IFGC table for PE Pipe at " + str(p) + " PSI. "
                "Max supported: 2 PSI (402.4(23)/(24) are CTS tubing "
                "tables at <2 PSI, not a higher-pressure pipe tier)."
            )

    else:
        raise ValueError("Unsupported material: " + str(pipe_material))

    # Sanity check: the selected table must exist in the JSON.
    tables = _tables()
    if table_id not in tables:
        raise ValueError(
            "Selected table '" + table_id + "' is not present in the loaded "
            "IFGC tables JSON."
        )

    return table_id


# ---------------------------------------------------------------------------
# Table accessors
# ---------------------------------------------------------------------------

def get_table(table_id):
    """Return the raw table dict for the given table ID.

    Args:
        table_id: Table identifier string, e.g. "402.4(2)".

    Returns:
        Dict with keys: table_id, description, gas, inlet_pressure,
        pressure_drop, specific_gravity, units, pipe_sizes_nominal,
        pipe_sizes_actual_id, data.

    Raises:
        ValueError: If table_id is not present in the JSON.
    """
    tables = _tables()
    if table_id not in tables:
        raise ValueError(
            "Unknown table ID: '" + str(table_id) + "'. "
            "Available tables: " + ", ".join(sorted(tables.keys())) + "."
        )
    return tables[table_id]


def table_units(table_id):
    """Units a table publishes its capacities in: "CFH" or "MBH".

    2024 IFGC Tables 402.4(25) to (36) (propane) print "Capacity in
    Thousands of Btu per Hour"; every other table, 402.4(37) included,
    prints cubic feet per hour. Read from the table's "units" field.

    Raises:
        ValueError: unknown table, or a units value other than CFH or MBH.
    """
    units = str(get_table(table_id).get("units", "CFH")).strip().upper()
    if units not in ("CFH", "MBH"):
        raise ValueError(
            "Table '{}' has unrecognized units '{}'. Expected CFH or "
            "MBH.".format(table_id, units))
    return units


def is_propane_table(table_id):
    """True when the table's "gas" field names propane.

    2024 IFGC Table 402.4(37) is the only propane table published in CFH
    (PDF p.176, "Capacity in Cubic Feet of Gas per Hour", undiluted propane,
    SG 1.50), so a propane CFH table needs a propane heat content, not the
    natural gas one (Colin, 2026-11-20). Read from the table metadata, never
    from a hard-coded table id.

    Raises:
        ValueError: unknown table.
    """
    return "propane" in str(get_table(table_id).get("gas", "")).lower()


def table_kind(table_id):
    """"natural" (a natural gas CFH table), "mbh" (propane 402.4(25) to
    (36), published in MBH), "propane" (402.4(37), propane in CFH) or None
    when the table is unknown. Read from the table metadata (table_units,
    is_propane_table), the one rule for the gas dialogs."""
    if not table_id:
        return None
    try:
        if table_units(table_id) == "MBH":
            return "mbh"
        return "propane" if is_propane_table(table_id) else "natural"
    except ValueError:
        return None


# Heat content plausibility range for natural gas and propane (n=34, Colin
# 2026-11-20). Natural gas runs about 700 to 1200 BTU/CF and propane about
# 2500; a slipped digit (8400 for 840) lands outside and is rejected.
HEAT_CONTENT_MIN_BTU_PER_CF = 500.0
HEAT_CONTENT_MAX_BTU_PER_CF = 3000.0


def read_heat_content(text, label):
    """(value, None) for a usable heat content, else (None, message).

    Rejects text that is not a number, nan and inf (n=39), and anything
    outside HEAT_CONTENT_MIN_BTU_PER_CF to HEAT_CONTENT_MAX_BTU_PER_CF
    (n=34). Shared by the themed gas dialog and its plain fallback.
    """
    import math
    try:
        value = float(str(text).strip())
        if math.isnan(value) or math.isinf(value):
            raise ValueError('not finite')
    except (ValueError, TypeError):
        return None, label + ' shall be a number.'
    if (value < HEAT_CONTENT_MIN_BTU_PER_CF or
            value > HEAT_CONTENT_MAX_BTU_PER_CF):
        return None, '%s shall be between %g and %g BTU/CF.' % (
            label, HEAT_CONTENT_MIN_BTU_PER_CF, HEAT_CONTENT_MAX_BTU_PER_CF)
    return value, None


def first_length_row(table_id):
    """The shortest length row the table publishes, in feet (int).

    Raises:
        ValueError: unknown table.
    """
    return min(int(k) for k in get_table(table_id)["data"].keys())


# Any table with a real numeric inlet pressure at or above this threshold
# routes to the High Pressure (Weymouth/Cox) method; everything else
# (the "<2 psi" placeholder 0.7 value, or a true in.w.c. category) routes
# to the Low Pressure method. Matches RJA's own stated boundary (2026-09-23):
# "for anything over 1.5 psi... use the High Pressure calc."
HIGH_PRESSURE_THRESHOLD_PSI = 1.5


def is_high_pressure(inlet_pressure_psi):
    """True if inlet_pressure_psi routes to the High Pressure (Weymouth/Cox)
    method rather than the Low Pressure (K-constant) method."""
    return inlet_pressure_psi > HIGH_PRESSURE_THRESHOLD_PSI


def get_pressure_drop_value(table_id):
    """Parse a table's "pressure_drop" field (e.g. "0.5 in. w.c.", "3.5 psi")
    into a (numeric_value, unit) pair.

    Args:
        table_id: Table identifier string.

    Returns:
        (value, unit) where unit is "psi" or "in_wc".

    Raises:
        ValueError: If table_id is not present, or the field doesn't match
                    either recognized unit suffix.
    """
    raw = get_table(table_id)["pressure_drop"]
    text = str(raw).strip()
    if text.endswith("in. w.c."):
        return float(text[:-len("in. w.c.")].strip()), "in_wc"
    if text.endswith("psi"):
        return float(text[:-len("psi")].strip()), "psi"
    raise ValueError(
        "Table '{}' has an unrecognized pressure_drop format: '{}'. "
        "Expected a value ending in 'in. w.c.' or 'psi'.".format(
            table_id, raw))


def list_pipe_sizes(table_id):
    """Return the list of nominal pipe size strings for a table.

    Order matches the JSON: ascending from smallest to largest.
    sizing_engine.py iterates this list to find the smallest pipe whose
    capacity meets the demand.

    Args:
        table_id: Table identifier string.

    Returns:
        List of strings, e.g. ["1/2", "3/4", "1", "1-1/4", ...].

    Raises:
        ValueError: If table_id is not present.
    """
    return list(get_table(table_id)["pipe_sizes_nominal"])


# ---------------------------------------------------------------------------
# Length row lookup (IFGC A103.1 Step 5)
# ---------------------------------------------------------------------------

def get_length_row(table_id, length_ft):
    """Return the table row to use for a given pipe length.

    Per IFGC A103.1 Step 5: if the actual length does not match a row,
    use the NEXT LONGER row. This is conservative because longer rows
    have lower capacities for the same pipe size (more friction loss).

    Args:
        table_id: Table identifier string.
        length_ft: Actual pipe length (typically the longest run), in feet.

    Returns:
        Tuple of (table_length_used_ft, capacities_list).
        capacities_list is the raw row from the JSON: a list of
        capacities in the table's units (CFH, or MBH for propane Tables
        402.4(25) to (36), see table_units()), None for unavailable sizes,
        in the same order as pipe_sizes_nominal for that table.

    Raises:
        ValueError: If table_id is unknown, length is invalid, or length
            exceeds the maximum row in the table.
    """
    if length_ft is None:
        raise ValueError("Length must not be None.")

    try:
        L = float(length_ft)
    except (TypeError, ValueError):
        raise ValueError("Length must be numeric, got: " + repr(length_ft))

    if L <= 0:
        raise ValueError("Length must be positive, got: " + str(L) + " ft.")

    table = get_table(table_id)
    data = table["data"]

    # Available lengths are JSON keys (strings). Convert to ints, sort.
    available_lengths = sorted(int(k) for k in data.keys())

    # IFGC Step 5: use the smallest table row >= actual length.
    selected = None
    for row_len in available_lengths:
        if row_len >= L:
            selected = row_len
            break

    if selected is None:
        max_len = available_lengths[-1]
        raise ValueError(
            "The longest run, {0:.2f} ft, is past the maximum row of "
            "{1} ft in Table {2}. Engineering calculations per IFGC A104 "
            "are required.".format(float(L), max_len, table_id)
        )

    return selected, list(data[str(selected)])


# ---------------------------------------------------------------------------
# Capacity lookup
# ---------------------------------------------------------------------------

def get_capacity(table_id, length_ft, pipe_size_nominal):
    """Return the capacity of a pipe size at a given run length.

    Performs IFGC A103.1 Step 5 length rounding internally.

    Args:
        table_id: Table identifier string.
        length_ft: Actual pipe length (typically the longest run), in feet.
        pipe_size_nominal: Nominal pipe size string matching the JSON,
            e.g. "1/2", "3/4", "1", "1-1/4", "2-1/2", "EHD-25", "1 K&L",
            "3/4 CTS".

    Returns:
        Integer capacity in the table's units: CFH, or MBH for propane
        Tables 402.4(25) to (36) (see table_units()).

    Raises:
        ValueError: If table_id is unknown, length is invalid, length
            exceeds the table maximum, pipe size is not in the table,
            or the table entry for this size/length is null (size not
            available at that length).
    """
    table = get_table(table_id)
    sizes = table["pipe_sizes_nominal"]

    if pipe_size_nominal not in sizes:
        raise ValueError(
            "Pipe size '" + str(pipe_size_nominal) + "' is not in Table " +
            table_id + ". Available sizes: " + ", ".join(sizes) + "."
        )

    _table_length_used, row = get_length_row(table_id, length_ft)
    idx = sizes.index(pipe_size_nominal)
    capacity = row[idx]

    if capacity is None:
        raise ValueError(
            "Pipe size '" + str(pipe_size_nominal) + "' has no published "
            "capacity at length " + str(length_ft) + " ft in Table " +
            table_id + " (table cell is null)."
        )

    return capacity


# ---------------------------------------------------------------------------
# Self-test
# ---------------------------------------------------------------------------

def _self_test():
    """Run a non-Revit self-test against the IFGC Appendix A Example."""
    print("gas_tables.py self-test")
    print("JSON path: " + _JSON_PATH)

    table_id = select_table(1.5, "Schedule 40 Steel")
    print("select_table(1.5, 'Schedule 40 Steel') -> " + table_id)
    assert table_id == "402.4(2)", "Expected 402.4(2), got " + table_id

    table_id_4 = select_table(2.0, "Schedule 40 Steel")
    print("select_table(2.0, 'Schedule 40 Steel') -> " + table_id_4)
    assert table_id_4 == "402.4(5)", "Expected 402.4(5), got " + table_id_4

    sizes = list_pipe_sizes("402.4(2)")
    print("list_pipe_sizes('402.4(2)') first 5 -> " + ", ".join(sizes[:5]))

    used_len, _row = get_length_row("402.4(2)", 60)
    print("get_length_row('402.4(2)', 60) used row -> " + str(used_len) + " ft")
    assert used_len == 60, "Expected 60 ft row"

    used_len_2, _row2 = get_length_row("402.4(2)", 63.41)
    print("get_length_row('402.4(2)', 63.41) used row -> " + str(used_len_2) + " ft")
    assert used_len_2 == 70, "Expected 70 ft row (Step 5 rounding)"

    cap_1in_60ft = get_capacity("402.4(2)", 60, "1")
    print("get_capacity('402.4(2)', 60, '1') -> " + str(cap_1in_60ft) + " CFH")
    assert cap_1in_60ft == 257, "Expected 257 CFH"

    # CSST table check
    cap_csst = get_capacity("402.4(15)", 10, "EHD-13")
    print("get_capacity('402.4(15)', 10, 'EHD-13') -> " + str(cap_csst) + " CFH")
    assert cap_csst == 32, "Expected 32 CFH"

    # Copper table check (2024 IFGC Table 402.4(8), 10 ft row: 1/4 K&L 20,
    # 2 K&L 2,650 CFH)
    cap_cu = get_capacity("402.4(8)", 10, "1/4 K&L")
    print("get_capacity('402.4(8)', 10, '1/4 K&L') -> " + str(cap_cu) + " CFH")
    assert cap_cu == 20, "Expected 20 CFH"
    assert get_capacity("402.4(8)", 10, "2 K&L") == 2650, "Expected 2650 CFH"
    assert table_units("402.4(8)") == "CFH"
    assert table_units("402.4(25)") == "MBH"

    # TABLE_OPTIONS check
    opts = get_table_option_labels()
    print("TABLE_OPTIONS count: " + str(len(opts)))
    assert len(opts) == 37, "Expected 37 table options"

    opt = get_table_option_by_label(
        "Sched 40 Steel - Natural, <2 psi, 0.5\" w.c.  [402.4(2)]")
    assert opt["table_id"] == "402.4(2)", "Label lookup failed"
    print("Label lookup -> " + opt["table_id"])

    print("All assertions passed.")


if __name__ == "__main__":
    _self_test()
