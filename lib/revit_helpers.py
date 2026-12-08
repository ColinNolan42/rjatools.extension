# revit_helpers.py
# Safe Revit API wrapper functions with null handling and logging.
# ALL Revit API calls in this codebase shall go through these functions.
# No module shall call the Revit API directly  -  use these wrappers instead.
#
# Every function:
#   - Handles null/missing values without crashing
#   - Logs what it found or did not find
#   - Returns None on failure rather than raising unhandled exceptions
#
# IronPython 2.7  -  Revit API via Autodesk.Revit.DB

import os
import sys
from Autodesk.Revit.DB import (
    BuiltInParameter,
    ElementId,
    FilteredElementCollector,
    BuiltInCategory,
)

# Connector flow direction  -  MEP specific
# Note: FlowDirectionType lives in Autodesk.Revit.DB (not a sub-namespace in all versions).
# If this import fails in your Revit version, please report the exact error so we can
# adjust the namespace. Verified against Revit 2024 API.
try:
    from Autodesk.Revit.DB import FlowDirectionType
    FLOW_DIRECTION_AVAILABLE = True
except ImportError:
    FLOW_DIRECTION_AVAILABLE = False

# MEPSystem is the base class of PipingSystem / MechanicalSystem. Connector.AllRefs
# returns these SYSTEM elements alongside the physical neighbour (verified live in
# Revit 2024: a water heater's inlet reported "3608712:Pipes | 3608700:Piping
# Systems"). They are not physical neighbours and must never be traversed into.
try:
    from Autodesk.Revit.DB import MEPSystem
    MEP_SYSTEM_AVAILABLE = True
except ImportError:
    MEP_SYSTEM_AVAILABLE = False

import shared_params

from pyrevit import HOST_APP

# Checked once at module load. Drives every version-dependent API choice
# below instead of relying purely on try/except at each call site, so any
# new version branch (e.g. a future API break in Revit 2027+) has one place
# to update. HOST_APP.version is a string like "2026"; if it can't be
# parsed, REVIT_VERSION stays None and callers fall back to attribute
# detection instead of guessing a version number.
try:
    REVIT_VERSION = int(HOST_APP.version)
except Exception:
    REVIT_VERSION = None


def eid_int(element_id):
    """Version-safe ElementId -> int/long.

    Revit 2024+ replaced ElementId.IntegerValue (int) with ElementId.Value
    (long); Revit 2025/2026 removed IntegerValue entirely. Revit 2022/2023
    only have IntegerValue. Always call this instead of .IntegerValue or
    .Value directly so the same code works across every Revit version this
    firm uses (2022 through 2026+).
    """
    if REVIT_VERSION is not None:
        return element_id.Value if REVIT_VERSION >= 2024 else element_id.IntegerValue
    try:
        return element_id.Value
    except AttributeError:
        return element_id.IntegerValue


def make_element_id(value):
    """Version-safe int -> ElementId.

    Revit 2024+ builds an ElementId from a 64 bit integer. On Revit 2027 a
    plain IronPython int is ambiguous between the Int64, BuiltInParameter
    and BuiltInCategory constructors and raises, so every lookup by id
    failed (gas bench session, 2026-12-02: run_headless refused
    "Could not retrieve selected element"; System.Int64(id) worked). Revit
    2022/2023 only take the 32 bit int. REVIT_VERSION picks the branch,
    as eid_int() does. Raises on a bad value; get_element_by_id logs it.
    """
    if REVIT_VERSION is not None and REVIT_VERSION < 2024:
        return ElementId(int(value))
    try:
        from System import Int64
    except ImportError:          # CPython tests: no .NET
        return ElementId(int(value))
    return ElementId(Int64(int(value)))


def param_is_yes_no(param):
    """Version-safe YesNo/Boolean parameter detection.

    Revit 2022+ deprecated Definition.ParameterType in favor of
    Definition.GetDataType() -> ForgeTypeId, compared against
    SpecTypeId.Boolean.YesNo. Revit 2025/2026 removed ParameterType
    entirely (same deprecation timeline as ElementId.IntegerValue, and
    confirmed the same way: it fails to even compile against the live
    2026 API). REVIT_VERSION (detected once at module load, see above)
    picks the branch explicitly instead of guessing from a bare
    try/except, matching the eid_int() pattern above. The old
    Revit-2022-era behavior (this firm's oldest supported version) is
    preserved unchanged in the else branch, not replaced by a shim that
    could subtly behave differently on the version that already worked.
    """
    from Autodesk.Revit.DB import SpecTypeId

    if REVIT_VERSION is not None:
        if REVIT_VERSION >= 2022:
            try:
                return param.Definition.GetDataType() == SpecTypeId.Boolean.YesNo
            except Exception:
                return False
        param_type = str(param.Definition.ParameterType)
        return "YesNo" in param_type or param_type == "Invalid"

    # REVIT_VERSION undetermined - try modern API first, then the old enum.
    try:
        return param.Definition.GetDataType() == SpecTypeId.Boolean.YesNo
    except Exception:
        pass
    try:
        param_type = str(param.Definition.ParameterType)
        return "YesNo" in param_type or param_type == "Invalid"
    except Exception:
        return False


# =============================================================================
# MODULE-LEVEL LOG
# All functions append to this list. The diagnostic report reads it.
# Call get_log() to retrieve all entries. Call clear_log() before each run.
# =============================================================================

_log = []

def get_log():
    """Return all log entries accumulated during this run."""
    return list(_log)

def clear_log():
    """Clear the log. Call this at the start of each Diagnose run."""
    global _log
    _log = []

def _log_entry(level, function_name, element_id, message):
    """Append a structured log entry.
    
    Args:
        level: "INFO", "WARNING", or "ERROR"
        function_name: Name of the calling function
        element_id: Revit element ID (int) or None
        message: Description of what was found or not found
    """
    _log.append({
        "level": level,
        "function": function_name,
        "element_id": element_id,
        "message": message
    })


# =============================================================================
# PARAMETER READING
# =============================================================================

def get_parameter_value(element, param_name):
    """Read a shared or family parameter value from an element.
    
    Attempts LookupParameter by name. Handles all Revit storage types:
    Double, Integer, String, ElementId, YesNo (stored as Integer 0/1).
    
    Args:
        element: A Revit Element object.
        param_name: Parameter name string  -  use constants from shared_params.py.
        
    Returns:
        The parameter value in a Python-native type, or None if not found.
        - Double parameters -> float
        - Integer parameters -> int
        - YesNo parameters -> bool (True/False)
        - String parameters -> str
        - ElementId parameters -> int (the element ID integer value)
    """
    fn = "get_parameter_value"
    
    if element is None:
        _log_entry("ERROR", fn, None, 
                   "Element is None. Cannot read parameter '{}'.".format(param_name))
        return None
    
    try:
        eid = eid_int(element.Id)
    except Exception:
        eid = None

    try:
        param = element.LookupParameter(param_name)
    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "LookupParameter('{}') threw exception: {}".format(param_name, str(e)))
        return None

    if param is None:
        _log_entry("WARNING", fn, eid,
                   "Parameter '{}' NOT FOUND on element.".format(param_name))
        return None

    if not param.HasValue:
        _log_entry("WARNING", fn, eid,
                   "Parameter '{}' found but has no value.".format(param_name))
        return None

    try:
        storage_type = str(param.StorageType)

        if storage_type == "Double":
            value = param.AsDouble()
            _log_entry("INFO", fn, eid,
                       "Parameter '{}' = {} (Double/float).".format(param_name, value))
            return value

        elif storage_type == "Integer":
            value = param.AsInteger()
            # Yes/No parameters are stored as Integer (1 = Yes, 0 = No)
            if param_is_yes_no(param):
                bool_value = (value == 1)
                _log_entry("INFO", fn, eid,
                           "Parameter '{}' = {} (YesNo -> bool {}).".format(
                               param_name, value, bool_value))
                return bool_value
            _log_entry("INFO", fn, eid,
                       "Parameter '{}' = {} (Integer).".format(param_name, value))
            return value

        elif storage_type == "String":
            value = param.AsString()
            _log_entry("INFO", fn, eid,
                       "Parameter '{}' = '{}' (String).".format(param_name, value))
            return value

        elif storage_type == "ElementId":
            value = eid_int(param.AsElementId())
            _log_entry("INFO", fn, eid,
                       "Parameter '{}' = {} (ElementId).".format(param_name, value))
            return value

        else:
            _log_entry("WARNING", fn, eid,
                       "Parameter '{}' has unhandled StorageType: {}.".format(
                           param_name, storage_type))
            return None

    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "Failed to read value of parameter '{}': {}".format(param_name, str(e)))
        return None


def get_element_type_name(element):
    """Return an element's family TYPE name, or None.

    Do NOT use element.Symbol.Name for this. Under pyRevit's IronPython 2.7,
    reading .Name off a Revit element frequently raises AttributeError because
    the property is ambiguous across the class hierarchy, even though the
    identical call works in C#. Verified 2026-09-24: Symbol.Name returned
    "Water Closet, Flush Tank" through the C# MCP bridge on the same elements
    where the IronPython tool fell through to its "UNKNOWN TYPE" fallback for
    all 18 fixtures.

    BuiltInParameter is read first because it is immune to that ambiguity.
    """
    fn = "get_element_type_name"

    try:
        eid = eid_int(element.Id)
    except Exception:
        eid = None

    # 1. The instance's own type parameter. Most reliable under IronPython.
    try:
        param = element.get_Parameter(BuiltInParameter.ELEM_TYPE_PARAM)
        if param is not None:
            value = param.AsValueString()
            if value:
                return value
    except Exception:
        pass

    # 2. The symbol's name parameter.
    try:
        symbol = element.Symbol
        param = symbol.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        if param is not None:
            value = param.AsString()
            if value:
                return value
    except Exception:
        pass

    # 3. Static accessor, which sidesteps the instance-property ambiguity.
    try:
        from Autodesk.Revit.DB import Element
        return Element.Name.GetValue(element.Symbol)
    except Exception:
        pass

    # 4. Plain attribute access, last because this is the one that throws.
    try:
        return element.Symbol.Name
    except Exception:
        pass

    _log_entry("WARNING", fn, eid, "Could not read the type name by any path.")
    return None


def get_category_name(element):
    """The element's Category name ("Pipe Fittings", "Mechanical
    Equipment"), or None. Category.Name is read off the Category object,
    not the element, so the IronPython .Name hazard does not apply."""
    try:
        category = element.Category
        return category.Name if category is not None else None
    except Exception:
        return None


def get_element_family_name(element):
    """Return an element's FAMILY name, or None. Same .Name hazard as above."""
    fn = "get_element_family_name"

    try:
        eid = eid_int(element.Id)
    except Exception:
        eid = None

    try:
        param = element.get_Parameter(BuiltInParameter.ELEM_FAMILY_PARAM)
        if param is not None:
            value = param.AsValueString()
            if value:
                return value
    except Exception:
        pass

    try:
        from Autodesk.Revit.DB import Element
        return Element.Name.GetValue(element.Symbol.Family)
    except Exception:
        pass

    try:
        return element.Symbol.Family.Name
    except Exception:
        pass

    _log_entry("WARNING", fn, eid, "Could not read the family name by any path.")
    return None


def fixture_override_param_name(system_type, direction):
    """Size Override parameter of the RJA water fixture connector, or None.

    Cold connector -> CW, hot connector flowing In -> HW In, flowing Out ->
    HW Out. Any other connector (a third-party fixture, a heater) has none.
    """
    if system_type == shared_params.SYSTEM_DOMESTIC_COLD_WATER:
        return shared_params.PARAM_CW_SIZE_OVERRIDE
    if system_type == shared_params.SYSTEM_DOMESTIC_HOT_WATER:
        if direction == "In":
            return shared_params.PARAM_HW_IN_SIZE_OVERRIDE
        if direction == "Out":
            return shared_params.PARAM_HW_OUT_SIZE_OVERRIDE
    return None


def set_fixture_connection_override(fixture, system_type, direction, size_feet):
    """Write a fixture connector's Size Override (feet, 0 = follow the Type).

    Needs an open transaction. A fixture family without the parameter is not an
    error, it just keeps its Type size, so this logs and returns False.

    Returns:
        (success: bool, parameter name or None).
    """
    fn = "set_fixture_connection_override"
    name = fixture_override_param_name(system_type, direction)
    eid = None
    try:
        eid = eid_int(fixture.Id)
    except Exception:
        pass
    if name is None:
        _log_entry("INFO", fn, eid,
                   "No override parameter for system '{}' direction '{}'."
                   .format(system_type, direction))
        return False, None
    try:
        param = fixture.LookupParameter(name)
        if param is None or param.IsReadOnly:
            _log_entry("WARNING", fn, eid,
                       "Parameter '{}' NOT FOUND or read only.".format(name))
            return False, name
        ok = param.Set(float(size_feet))
        _log_entry("INFO", fn, eid,
                   "Parameter '{}' set to {:.4f} ft ({}).".format(
                       name, float(size_feet), "ok" if ok else "REJECTED"))
        return bool(ok), name
    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "Could not set '{}': {}".format(name, str(e)))
        return False, name


def get_type_parameter_value(element, param_name):
    """Read a TYPE parameter from a family instance.

    LookupParameter on an instance only reaches instance parameters, so Type
    parameters (for example the water fixture family's 'Has CW' / 'Has HW')
    have to be read off the instance's Symbol. Falls back to the instance
    itself, because some families expose the same name in both places.

    Returns the value in a Python-native type, or None if not found.
    """
    fn = "get_type_parameter_value"

    if element is None:
        _log_entry("ERROR", fn, None,
                   "Element is None. Cannot read type parameter '{}'.".format(param_name))
        return None

    symbol = _element_type(element)
    if symbol is not None:
        value = get_parameter_value(symbol, param_name)
        if value is not None:
            return value

    return get_parameter_value(element, param_name)


def _element_type(element):
    """The element's Type (FamilySymbol for a family instance), or None.
    Logged when it cannot be read."""
    try:
        symbol = element.Symbol
        if symbol is not None:
            return symbol
    except Exception:
        pass
    try:
        type_id = element.GetTypeId()
        if type_id is not None and eid_int(type_id) > 0:
            return element.Document.GetElement(type_id)
    except Exception as e:
        _log_entry("INFO", "_element_type", _safe_eid(element),
                   "Type NOT FOUND ({}).".format(str(e)))
        return None
    _log_entry("INFO", "_element_type", _safe_eid(element),
               "Type NOT FOUND (no Symbol and no type id).")
    return None


def get_instance_or_type_parameter_value(element, param_name):
    """Read a parameter from the INSTANCE first, then from its Type.

    For the gas fixture parameters (GAS_LOAD_MBH,
    FIXTURE_NAME): RJA families carry them on the instance, a manufacturer
    family may bind them to the Type (review n=28, Colin 2026-11-20). An
    instance value, even False or 0, wins; the Type is read only when the
    instance has no such parameter or no value.

    Returns the value in a Python-native type (see get_parameter_value), or
    None when neither has it.
    """
    value = get_parameter_value(element, param_name)
    if value is not None or element is None:
        return value
    symbol = _element_type(element)
    if symbol is None:
        return None
    value = get_parameter_value(symbol, param_name)
    if value is not None:
        _log_entry("INFO", "get_instance_or_type_parameter_value",
                   _safe_eid(element),
                   "Parameter '{}' read from the Type: {}.".format(
                       param_name, value))
    return value


def has_instance_or_type_parameter(element, param_name):
    """True when the instance or its Type carries the parameter, with or
    without a value. A blank GAS_LOAD_MBH reads None from
    get_instance_or_type_parameter_value; this tells a blank load (the
    element is a gas fixture, data error) from no parameter at all (not a
    gas fixture). Never raises."""
    if element is None:
        return False
    owners = [element]
    try:
        owners.append(_element_type(element))
    except Exception:
        pass
    for owner in owners:
        if owner is None:
            continue
        try:
            if owner.LookupParameter(param_name) is not None:
                return True
        except Exception:
            continue
    return False


def _lookup_instance_or_type(element, param_name):
    """The Parameter object on the instance, else on its Type, or None."""
    for owner in (element, _element_type(element)):
        if owner is None:
            continue
        try:
            param = owner.LookupParameter(param_name)
        except Exception:
            param = None
        if param is not None and param.HasValue:
            return param
    return None


def parameter_is_plain_number(element, param_name):
    """True when the parameter's spec is a plain Number (no units), False
    when it has another spec (HVAC Power, Length...), None when it cannot be
    told. Instance first, then Type.

    A Double parameter with units reads AsDouble() in Revit internal units,
    so a GAS_LOAD_MBH defined as HVAC Power would read about 10.76 times the
    watts (review n=57). UNVERIFIED Revit API: Definition.GetDataType() and
    SpecTypeId.Number are the Revit 2022+ spec API as documented; the first
    live run shall confirm a Number shared parameter compares equal.
    """
    fn = "parameter_is_plain_number"
    eid = _safe_eid(element)
    if element is None:
        return None
    param = _lookup_instance_or_type(element, param_name)
    if param is None:
        _log_entry("INFO", fn, eid,
                   "Parameter '{}' NOT FOUND, spec not checked.".format(
                       param_name))
        return None
    try:
        if str(param.StorageType) != "Double":
            return None
    except Exception:
        return None
    try:
        from Autodesk.Revit.DB import SpecTypeId
        result = bool(param.Definition.GetDataType() == SpecTypeId.Number)
    except Exception as e:
        _log_entry("INFO", fn, eid,
                   "Spec of '{}' could not be read ({}).".format(
                       param_name, str(e)))
        return None
    _log_entry("INFO" if result else "WARNING", fn, eid,
               "Parameter '{}' spec is {}.".format(
                   param_name, "Number" if result else "NOT a plain Number"))
    return result


def get_piping_system_type_name(element):
    """The piping System Type name of a pipe or fitting (for example
    "Natural Gas"), or None. Read from RBS_PIPING_SYSTEM_TYPE_PARAM with
    AsValueString(), the read check_gas_pipe already used."""
    fn = "get_piping_system_type_name"
    eid = _safe_eid(element)
    if element is None:
        return None
    try:
        param = element.get_Parameter(
            BuiltInParameter.RBS_PIPING_SYSTEM_TYPE_PARAM)
        name = param.AsValueString() if param is not None else None
    except Exception as e:
        _log_entry("WARNING", fn, eid,
                   "System Type could not be read ({}).".format(str(e)))
        return None
    if not name:
        _log_entry("WARNING", fn, eid, "System Type name NOT FOUND.")
        return None
    _log_entry("INFO", fn, eid, "System Type '{}'.".format(name))
    return name


# =============================================================================
# PIPE GEOMETRY
# =============================================================================

def get_pipe_length_feet(pipe):
    """Read pipe length from Location.Curve.Length.
    
    Revit internal units are decimal feet. No conversion needed.
    
    Args:
        pipe: A Revit Pipe element.
        
    Returns:
        Length in feet as float, or None on failure.
    """
    fn = "get_pipe_length_feet"

    if pipe is None:
        _log_entry("ERROR", fn, None, "Pipe element is None.")
        return None

    eid = eid_int(pipe.Id)

    try:
        length = pipe.Location.Curve.Length
        _log_entry("INFO", fn, eid,
                   "Pipe length = {:.4f} ft (from Location.Curve.Length).".format(length))
        return length
    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "Failed to read pipe length: {}".format(str(e)))
        return None


def get_pipe_diameter_inches(pipe):
    """Read pipe nominal diameter and convert to inches.
    
    Reads RBS_PIPE_DIAMETER_PARAM which returns decimal feet in Revit internal units.
    Multiplies by 12 to convert to inches.
    
    Args:
        pipe: A Revit Pipe element.
        
    Returns:
        Diameter in inches as float, or None on failure.
    """
    fn = "get_pipe_diameter_inches"

    if pipe is None:
        _log_entry("ERROR", fn, None, "Pipe element is None.")
        return None

    eid = eid_int(pipe.Id)

    try:
        param = pipe.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM)
        if param is None:
            _log_entry("ERROR", fn, eid,
                       "RBS_PIPE_DIAMETER_PARAM not found on pipe.")
            return None

        diameter_feet = param.AsDouble()
        diameter_inches = diameter_feet * shared_params.INCHES_PER_FOOT
        _log_entry("INFO", fn, eid,
                   "Pipe diameter = {:.4f} ft = {:.4f} in.".format(
                       diameter_feet, diameter_inches))
        return diameter_inches

    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "Failed to read pipe diameter: {}".format(str(e)))
        return None


# =============================================================================
# CONNECTOR INSPECTION
# =============================================================================

def _is_mep_system(element):
    """True if the element is an MEPSystem (a Piping/Mechanical System object).

    Connector.AllRefs returns the owning system element alongside the physical
    neighbour, so every caller that walks AllRefs must skip these. Falls back to
    a class-name test if the MEPSystem type could not be imported.
    """
    if element is None:
        return False
    if MEP_SYSTEM_AVAILABLE:
        try:
            return isinstance(element, MEPSystem)
        except Exception:
            pass
    try:
        return "System" in element.GetType().Name
    except Exception:
        return False


def _get_connector_manager(element):
    """Return the ConnectorManager for any MEP element.

    Tries two access paths:
      1. element.ConnectorManager         - pipes, fittings, most elements
      2. element.MEPModel.ConnectorManager - mechanical/plumbing equipment families

    Returns ConnectorManager or None.
    """
    if element is None:
        return None

    eid = eid_int(element.Id)

    # Path 1 - direct access (pipes, fittings, most elements)
    try:
        cm = element.ConnectorManager
        if cm is not None:
            _log_entry("INFO", "_get_connector_manager", eid,
                       "ConnectorManager found via element.ConnectorManager.")
            return cm
    except Exception:
        pass

    # Path 2 - via MEPModel (mechanical equipment, plumbing fixture families)
    try:
        cm = element.MEPModel.ConnectorManager
        if cm is not None:
            _log_entry("INFO", "_get_connector_manager", eid,
                       "ConnectorManager found via element.MEPModel.ConnectorManager.")
            return cm
    except Exception:
        pass

    _log_entry("WARNING", "_get_connector_manager", eid,
               "No ConnectorManager found via any access path.")
    return None


def get_connectors(element):
    """Return all connectors on an element as a list of dicts.
    
    Each dict contains:
        - connector_index: int
        - direction: str ("In", "Out", "Bidirectional", or "Unknown")
        - is_connected: bool
        - connected_element_id: int or None
        - connected_element_type: str or None (e.g. "Pipe", "FamilyInstance")
        - origin_xyz: [x, y, z] in decimal feet
    
    Args:
        element: Any Revit element with a ConnectorManager.
        
    Returns:
        List of connector dicts. Empty list if element has no connectors.
    """
    fn = "get_connectors"

    if element is None:
        _log_entry("ERROR", fn, None, "Element is None.")
        return []

    eid = eid_int(element.Id)

    connector_manager = _get_connector_manager(element)

    if connector_manager is None:
        _log_entry("WARNING", fn, eid,
                   "No ConnectorManager found on element via any access path.")
        return []

    results = []

    try:
        connectors = connector_manager.Connectors
    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "Failed to access Connectors collection: {}".format(str(e)))
        return []

    for i, connector in enumerate(connectors):
        entry = {
            "connector_index": i,
            "direction": "Unknown",
            "is_connected": False,
            "connected_element_id": None,
            "connected_element_type": None,
            "origin_xyz": None,
            # Added for the water tools. Gas callers ignore these; existing keys
            # above are unchanged so pipe_graph.py behaves exactly as before.
            "connected_system_element_id": None,   # MEPSystem ref, never traversed
            "system_type": None,                   # e.g. "DomesticColdWater"
            "diameter_in": None,                   # connector size, inches
            # Revit's own connector Id, fixed per element. The position in
            # the set is not: two reads can enumerate it in different orders.
            "connector_id": None,
            # "End" at a pipe end, "Curve" for the connector a tap adds
            # along a pipe (str(Connector.ConnectorType), the read
            # reconnect_open_ends already uses). None when not readable.
            "connector_type": None,
            # str(Connector.Domain): "DomainPiping", "DomainElectrical",
            # "DomainHvac"... None when not readable (then treated as piping,
            # see piping_connectors).
            "domain": None
        }

        try:
            entry["connector_id"] = int(connector.Id)
        except Exception:
            pass

        try:
            entry["connector_type"] = str(connector.ConnectorType)
        except Exception as e:
            _log_entry("INFO", fn, eid,
                       "Connector {}: no ConnectorType ({}).".format(i, str(e)))

        # UNVERIFIED Revit API: Connector.Domain is assumed to return the
        # Domain enum (DomainPiping, DomainElectrical, DomainHvac,
        # DomainCableTrayConduit, DomainUndefined). An unreadable domain is
        # left None and counts as piping (review n=30).
        try:
            entry["domain"] = str(connector.Domain)
        except Exception as e:
            _log_entry("INFO", fn, eid,
                       "Connector {}: no Domain ({}), counted as piping.".format(
                           i, str(e)))

        # --- Flow direction ---
        try:
            if FLOW_DIRECTION_AVAILABLE:
                dir_val = connector.Direction
                if dir_val == FlowDirectionType.Out:
                    entry["direction"] = "Out"
                elif dir_val == FlowDirectionType.In:
                    entry["direction"] = "In"
                elif dir_val == FlowDirectionType.Bidirectional:
                    entry["direction"] = "Bidirectional"
                else:
                    entry["direction"] = str(dir_val)
            else:
                # FlowDirectionType not available  -  read as string
                entry["direction"] = str(connector.Direction)
        except Exception as e:
            _log_entry("WARNING", fn, eid,
                       "Connector {}: could not read Direction: {}".format(i, str(e)))

        # --- Connection status and connected element ---
        # AllRefs mixes the physical neighbour with the MEPSystem element that
        # owns the run, and the order is not guaranteed. Prefer a physical
        # neighbour; never hand an MEPSystem back as connected_element_id,
        # because traversal would then try to walk into the system object.
        try:
            entry["is_connected"] = connector.IsConnected
            if connector.IsConnected:
                refs = connector.AllRefs
                for ref in refs:
                    try:
                        owner = ref.Owner
                        owner_eid = eid_int(owner.Id)
                        if owner_eid == eid:
                            continue
                        if _is_mep_system(owner):
                            if entry["connected_system_element_id"] is None:
                                entry["connected_system_element_id"] = owner_eid
                            continue
                        entry["connected_element_id"] = owner_eid
                        entry["connected_element_type"] = owner.GetType().Name
                        break
                    except Exception:
                        continue
        except Exception as e:
            _log_entry("WARNING", fn, eid,
                       "Connector {}: could not read connection refs: {}".format(i, str(e)))

        # --- Piping system type (water traversal needs this; gas ignores it) ---
        # Verified live in Revit 2024: returns DomesticColdWater / DomesticHotWater /
        # Sanitary / Vent / OtherPipe. NOTE a hot-water RECIRC connector also reports
        # DomesticHotWater, so this enum alone cannot separate supply from return -
        # callers must compare the owning PipingSystemType element for that.
        try:
            entry["system_type"] = str(connector.PipeSystemType)
        except Exception as e:
            _log_entry("INFO", fn, eid,
                       "Connector {}: no PipeSystemType ({}).".format(i, str(e)))

        # --- Connector diameter in inches ---
        try:
            entry["diameter_in"] = connector.Radius * 2.0 * shared_params.INCHES_PER_FOOT
        except Exception as e:
            _log_entry("INFO", fn, eid,
                       "Connector {}: no Radius ({}).".format(i, str(e)))

        # --- Connector origin (location) ---
        try:
            origin = connector.Origin
            entry["origin_xyz"] = [
                round(origin.X, 4),
                round(origin.Y, 4),
                round(origin.Z, 4)
            ]
        except Exception as e:
            _log_entry("WARNING", fn, eid,
                       "Connector {}: could not read Origin: {}".format(i, str(e)))

        results.append(entry)
        _log_entry("INFO", fn, eid,
                   "Connector {}: direction={}, is_connected={}, connected_to={} ({})".format(
                       i,
                       entry["direction"],
                       entry["is_connected"],
                       entry["connected_element_id"],
                       entry["connected_element_type"]
                   ))

    return results


# =============================================================================
# PIPE DIAMETER WRITE-BACK
# Shared by Size Gas and Size Water. Lives here, not in a pushbutton, so both
# tools inherit the same fixes - a local re-definition of a shared helper is
# exactly what broke the takeoff tools on Revit 2026.
# =============================================================================

# Which API approach worked, remembered after the first success so the other
# approaches are not retried for every pipe in the run.
_confirmed_diameter_approach = [None]


def reset_pipe_diameter_approach():
    """Forget the cached approach. Call once at the start of a sizing run."""
    _confirmed_diameter_approach[0] = None


def _apply_diameter_approach(approach_name, pipe, nominal_feet):
    """Apply one specific write approach. Returns (success, approach_name)."""
    try:
        if approach_name == "RBS_PIPE_NOMINAL_DIAMETER":
            param = pipe.get_Parameter(BuiltInParameter.RBS_PIPE_NOMINAL_DIAMETER)
        elif approach_name == "RBS_PIPE_DIAMETER_PARAM":
            param = pipe.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM)
        elif approach_name == "LookupParameter":
            param = pipe.LookupParameter("Diameter")
        else:
            return False, approach_name

        if param is None:
            _log_entry("INFO", "_apply_diameter_approach", _safe_eid(pipe),
                       "{}: parameter NOT FOUND.".format(approach_name))
            return False, approach_name
        if param.IsReadOnly:
            _log_entry("INFO", "_apply_diameter_approach", _safe_eid(pipe),
                       "{}: parameter is read only.".format(approach_name))
            return False, approach_name

        # Parameter.Set returns False when Revit rejects the value, without
        # raising (Colin, 2026-11-02: a rejected write is a failure, not a
        # success).
        ok = bool(param.Set(nominal_feet))
        _log_entry("INFO" if ok else "WARNING", "_apply_diameter_approach",
                   _safe_eid(pipe),
                   "{}: Set({:.5f} ft) {}.".format(
                       approach_name, float(nominal_feet),
                       "accepted" if ok else "REJECTED"))
        return ok, approach_name

    except Exception as e:
        _log_entry("WARNING", "_apply_diameter_approach", _safe_eid(pipe),
                   "{}: Set raised: {}".format(approach_name, str(e)))
        return False, approach_name


def _safe_eid(element):
    """eid_int(element.Id), or None when the element has no readable id."""
    try:
        return eid_int(element.Id)
    except Exception:
        return None


def set_pipe_diameter(pipe, nominal_inches):
    """Set a pipe's nominal diameter, trying three API approaches in order.

    Revit exposes pipe diameter differently depending on version and pipe type,
    so the three known-working parameters are tried in order and the first one
    that succeeds is cached for the rest of the run.

    Args:
        pipe:           Revit Pipe element.
        nominal_inches: float, nominal diameter in inches.

    Returns:
        (success: bool, approach_name: str). approach_name is "FAILED" when
        every approach was rejected.
    """
    fn = "set_pipe_diameter"
    nominal_feet = nominal_inches / shared_params.INCHES_PER_FOOT

    try:
        pipe_id = eid_int(pipe.Id)
    except Exception:
        pipe_id = None

    # Try the remembered approach first. If it fails, fall through and retry
    # all of them rather than giving up: this module stays loaded between
    # pyRevit runs, so the cached approach can be stale (different Revit
    # version, different pipe type) and must never become a dead end.
    if _confirmed_diameter_approach[0] is not None:
        ok, name = _apply_diameter_approach(
            _confirmed_diameter_approach[0], pipe, nominal_feet)
        if ok:
            return True, name
        _log_entry("WARNING", fn, pipe_id,
                   "Cached approach '{}' failed, retrying all approaches.".format(name))
        _confirmed_diameter_approach[0] = None

    for approach in ("RBS_PIPE_NOMINAL_DIAMETER",
                     "RBS_PIPE_DIAMETER_PARAM",
                     "LookupParameter"):
        ok, name = _apply_diameter_approach(approach, pipe, nominal_feet)
        if ok:
            _confirmed_diameter_approach[0] = name
            _log_entry("INFO", fn, pipe_id,
                       "API approach confirmed: {}.".format(name))
            return True, name

    _log_entry("ERROR", fn, pipe_id,
               "All three diameter API approaches failed.")
    return False, "FAILED"


def set_fitting_size(element, nominal_inches, size_by_neighbour_id=None,
                     piping_only=False):
    """Resize a fitting (elbow, tee, coupling) or accessory.

    Revit fittings do not follow their pipes automatically, so an elbow or a
    tee keeps whatever size it was drawn at until it is set explicitly.

    Two approaches, in order:
      1. The 'Nominal Radius' instance parameter, set to nominal_inches, which
         the caller passes as the LARGEST pipe touching the fitting. A tee is
         sized on the greater pipe size (Colin, 2026-10-13). This is the
         approach the gas tool has been using in real projects.
      2. Per-connector radius, only when the family has no usable 'Nominal
         Radius'. Each connector takes the size of the pipe on it, from
         size_by_neighbour_id.

    The order matters. Per-connector used to run first, to let a reducing tee
    keep three sizes. On a standard tee, which is one size driven by one
    parameter, those connector writes raised nothing and changed nothing, so
    the function reported success and never reached the parameter that
    works. Tees were left at their drawn size.

    Args:
        element: the fitting or accessory.
        nominal_inches: the size for the whole fitting, the largest connected
            pipe.
        size_by_neighbour_id: optional {connected element id: nominal inches},
            used only by the fallback.
        piping_only: passed to swap_to_sized_type (gas: True).

    Returns:
        (success: bool, approach: str)
    """
    fn = "set_fitting_size"
    _LAST_FIT_FAILURE[0] = None
    try:
        eid = eid_int(element.Id)
    except Exception:
        eid = None

    # --- 1. One size for the whole fitting: the greater pipe size ---
    try:
        param = element.LookupParameter("Nominal Radius")
        if param is not None and not param.IsReadOnly:
            if param.Set((nominal_inches / 2.0) / INCHES_PER_FOOT):
                _log_entry("INFO", fn, eid,
                           "Resized via Nominal Radius to {} in.".format(
                               nominal_inches))
                return True, "Nominal Radius"
            _log_entry("WARNING", fn, eid,
                       "Nominal Radius Set({} in.) REJECTED, trying the "
                       "connectors.".format(nominal_inches))
        else:
            _log_entry("INFO", fn, eid,
                       "No writable 'Nominal Radius' parameter, trying the "
                       "connectors.")
    except Exception as exc:
        _log_entry("WARNING", fn, eid,
                   "Nominal Radius resize failed: {}".format(str(exc)))

    # --- 2. Fallback: per connector, for a family with no Nominal Radius ---
    if size_by_neighbour_id:
        set_any = False
        try:
            manager = _get_connector_manager(element)
            if manager is not None:
                for connector in manager.Connectors:
                    try:
                        neighbour = None
                        if connector.IsConnected:
                            for ref in connector.AllRefs:
                                owner = ref.Owner
                                if owner is None:
                                    continue
                                owner_eid = eid_int(owner.Id)
                                if owner_eid == eid or _is_mep_system(owner):
                                    continue
                                neighbour = owner_eid
                                break
                        if neighbour is None:
                            continue
                        inches = size_by_neighbour_id.get(neighbour)
                        if not inches:
                            continue
                        connector.Radius = (inches / 2.0) / INCHES_PER_FOOT
                        set_any = True
                    except Exception as exc:
                        _log_entry("WARNING", fn, eid,
                                   "Connector radius write failed: {}".format(
                                       str(exc)))
                        continue
        except Exception as exc:
            _log_entry("WARNING", fn, eid,
                       "Per-connector resize failed: {}".format(str(exc)))
        if set_any:
            _log_entry("INFO", fn, eid, "Resized per connector.")
            return True, "connector.Radius"

    # --- 3. A family sized by Type (one Type per size, RJA - Ball Valve -
    # .25 thru 3, Horse Creek 2026-11-19): switch to its Type at this size ---
    swapped, note = swap_to_sized_type(element, nominal_inches,
                                       piping_only=piping_only)
    if swapped:
        _log_entry("INFO", fn, eid, note)
        return True, "Type swap"

    _log_entry("WARNING", fn, eid, "Could not resize by any approach. "
               + (note or ""))
    _LAST_FIT_FAILURE[0] = note
    return False, "FAILED"


# why the last set_fitting_size failed (the Type swap's reason), for the
# console row (G10 2026-12-02: "its family has no Type at 1.25 in.")
_LAST_FIT_FAILURE = [None]


def last_fitting_failure():
    """The reason the last set_fitting_size call failed, or None."""
    return _LAST_FIT_FAILURE[0]


# Module-level so set_fitting_size does not depend on shared_params import
# ordering at call time.
INCHES_PER_FOOT = 12.0

# Type parameters that carry a size-per-Type family's nominal size, in order.
TYPE_SIZE_PARAMS = ("Nominal Pipe Size", "Nominal Diameter", "Nominal Size")


def parse_size_inches(text):
    """Nominal inches from a size text: '1 1/2"', '0 3/4"', '1-1/2"', '2"',
    '3/4 in'. None when it is not a size."""
    import re
    if text is None:
        return None
    t = str(text).replace('"', " ").replace("in", " ").replace("-", " ")
    m = re.match(r"^\s*(\d+(?:\.\d+)?)?\s*(?:(\d+)\s*/\s*(\d+))?\s*$", t)
    if not m or (m.group(1) is None and m.group(2) is None):
        return None
    value = float(m.group(1) or 0.0)
    if m.group(2):
        den = float(m.group(3))
        if den == 0:
            return None
        value += float(m.group(2)) / den
    return value if value > 0 else None


def pick_sized_type(candidates, nominal_inches, tol=0.01):
    """candidates: [(key, size inches or None)]. The key whose size matches
    nominal_inches within tol, else None."""
    for key, size in candidates:
        if size is not None and abs(size - nominal_inches) <= tol:
            return key
    return None


# A size written in a Type name: '1 1/2"', '1-1/2"', '0 3/4"', '3/8"', '2"',
# '2.5 in', '1 inch'. Removed to compare two Type names apart from the size.
_SIZE_TEXT_RE = (r'(?:\d+(?:\.\d+)?\s*[- ]\s*\d+\s*/\s*\d+|\d+\s*/\s*\d+|'
                 r'\d+(?:\.\d+)?)\s*(?:"|inch(?:es)?\b|in\b)')


def type_name_stem(name):
    """A Type name with its size text removed, lower case, spaces collapsed:
    '1" Press' and '1-1/2" Press' both give 'press'. '' for None."""
    import re
    if not name:
        return ""
    text = re.sub(_SIZE_TEXT_RE, " ", str(name), flags=re.IGNORECASE)
    return " ".join(text.lower().split())


def choose_sized_type(current, candidates, nominal_inches, tol=0.01):
    """The Type a sized-by-Type family instance shall take (n=50).

    current:    (key, size inches or None, Type name) of the instance's Type.
    candidates: [(key, size inches or None, Type name)] of its family.

    The current Type is kept when it is already at nominal_inches. Otherwise
    a matching Type whose name differs from the current one only by the size
    text is preferred ('1" Press' -> '1-1/2" Press', never '1-1/2"
    Threaded'), then the first matching Type. None when no Type matches.
    """
    cur_key, cur_size, cur_name = current
    if cur_size is not None and abs(cur_size - nominal_inches) <= tol:
        return cur_key
    matches = [c for c in candidates
               if c[1] is not None and abs(c[1] - nominal_inches) <= tol]
    if not matches:
        return None
    stem = type_name_stem(cur_name)
    for key, _size, name in matches:
        if type_name_stem(name) == stem:
            return key
    return matches[0][0]


def _type_name(symbol):
    """A Type's name through Element.Name.GetValue (never .Name in pyRevit),
    or None when it cannot be read (logged)."""
    try:
        from Autodesk.Revit.DB import Element as _E
        return _E.Name.GetValue(symbol)
    except Exception as exc:
        _log_entry("WARNING", "_type_name", _safe_eid(symbol),
                   "Type name NOT READABLE: {}".format(exc))
        return None


def _type_size_inches(symbol):
    """Nominal inches of one family Type: a size Type parameter, else
    2 x 'Nominal Radius', else the Type name ('1 1/2"')."""
    from Autodesk.Revit.DB import StorageType
    for name in TYPE_SIZE_PARAMS:
        try:
            p = symbol.LookupParameter(name)
        except Exception:
            p = None
        if p is None:
            continue
        try:
            if p.StorageType == StorageType.Double:
                v = p.AsDouble() * INCHES_PER_FOOT
                if v > 0:
                    return v
            else:
                v = parse_size_inches(p.AsString() or p.AsValueString())
                if v:
                    return v
        except Exception:
            continue
    try:
        p = symbol.LookupParameter("Nominal Radius")
        if p is not None and p.StorageType == StorageType.Double:
            v = p.AsDouble() * 2.0 * INCHES_PER_FOOT
            if v > 0:
                return v
    except Exception:
        pass
    try:
        from Autodesk.Revit.DB import Element as _E
        return parse_size_inches(_E.Name.GetValue(symbol))
    except Exception:
        return None


def swap_to_sized_type(element, nominal_inches, piping_only=False):
    """Switch a family instance to the Type of its own family whose size is
    nominal_inches. For valves and accessories made with one Type per size,
    where no instance size parameter exists. Call inside a transaction.

    piping_only is passed to reconnect_open_ends (gas: True, water: False).

    Returns (True, note) when the instance is now at that size, else
    (False, reason)."""
    try:
        symbol = element.Symbol
        family = symbol.Family
        doc = element.Document
    except Exception:
        return False, "not a family instance with Types."
    cands = []
    for sid in family.GetFamilySymbolIds():
        s = doc.GetElement(sid)
        if s is not None:
            cands.append((s, _type_size_inches(s), _type_name(s)))
    # The current Type stays when it is already this size; otherwise the
    # Type named like it apart from the size (n=50, Colin 2026-11-20).
    target = choose_sized_type(
        (symbol, _type_size_inches(symbol), _type_name(symbol)),
        cands, nominal_inches)
    if target is None:
        return False, "its family has no Type at {} in.".format(nominal_inches)
    if _safe_eid(target) == _safe_eid(symbol):
        return True, "Already the {} in. Type.".format(nominal_inches)
    # The System Types of the pipes on it now, before the swap loosens its
    # ends: only pipes on those may be rejoined (n=58).
    system_type_ids = connected_pipe_system_type_ids(element)
    # A new Type changes the body length: Revit drops the reducers that sat
    # on each end and leaves the valve loose (Horse Creek, 2026-11-19). The
    # swap runs in a SubTransaction and is undone unless every end that was
    # connected before is connected again.
    from Autodesk.Revit.DB import SubTransaction
    was_connected = _connected_count(element)
    st = SubTransaction(doc)
    st.Start()
    try:
        if not target.IsActive:
            target.Activate()
        element.ChangeTypeId(target.Id)
        doc.Regenerate()
        joined = reconnect_open_ends(doc, element,
                                     system_type_ids=system_type_ids,
                                     piping_only=piping_only)
        doc.Regenerate()
        if _connected_count(element) < was_connected:
            st.RollBack()
            return False, ("the {} in. Type left an end loose that could not "
                           "be reconnected; left at its Type.".format(
                               nominal_inches))
        st.Commit()
    except Exception as exc:
        try:
            st.RollBack()
        except Exception:
            pass
        return False, "Type swap failed: {}".format(exc)
    return True, "Switched to its {} in. Type{}.".format(
        nominal_inches, ", {} end(s) rejoined".format(joined) if joined else "")


def _connected_count(element):
    n = 0
    manager = _get_connector_manager(element)
    if manager is None:
        return 0
    for c in manager.Connectors:
        try:
            if c.IsConnected:
                n += 1
        except Exception:
            continue
    return n


def pipe_system_type_id(pipe):
    """Integer id of a pipe's piping System Type (RBS_PIPING_SYSTEM_TYPE_PARAM),
    or None when it cannot be read (logged)."""
    pid = _safe_eid(pipe)
    try:
        param = pipe.get_Parameter(BuiltInParameter.RBS_PIPING_SYSTEM_TYPE_PARAM)
        if param is None:
            _log_entry("WARNING", "pipe_system_type_id", pid,
                       "System Type parameter NOT FOUND.")
            return None
        return eid_int(param.AsElementId())
    except Exception as exc:
        _log_entry("WARNING", "pipe_system_type_id", pid,
                   "System Type NOT READABLE: {}".format(exc))
        return None


def connected_pipe_system_type_ids(element):
    """System Type ids of the pipes connected to element's connectors now.
    Read before a Type swap, which can leave the ends loose."""
    ids = set()
    manager = _get_connector_manager(element)
    if manager is None:
        return ids
    own = _safe_eid(element)
    for c in manager.Connectors:
        try:
            if not c.IsConnected:
                continue
            for ref in c.AllRefs:
                owner = ref.Owner
                if (owner is None or _safe_eid(owner) == own
                        or _is_mep_system(owner)):
                    continue
                if is_pipe(owner):
                    pipes = [owner]
                elif is_transition(owner):
                    # Revit put a reducer between the valve and its pipe
                    # when the pipe was resized first (G10, 2026-12-02):
                    # read the pipe beyond it
                    pipes = _pipes_beyond(owner, own)
                else:
                    continue
                for pipe in pipes:
                    sid = pipe_system_type_id(pipe)
                    if sid is not None:
                        ids.add(sid)
        except Exception as exc:
            _log_entry("WARNING", "connected_pipe_system_type_ids", own,
                       "Connector read failed: {}".format(exc))
    _log_entry("INFO", "connected_pipe_system_type_ids", own,
               "Pipe System Type ids on it: {}".format(sorted(ids)))
    return ids


def _pipes_beyond(fitting, skip_id):
    """The pipes on a fitting's other connectors (not skip_id)."""
    out = []
    manager = _get_connector_manager(fitting)
    if manager is None:
        return out
    own = _safe_eid(fitting)
    for c in manager.Connectors:
        try:
            if not c.IsConnected:
                continue
            for ref in c.AllRefs:
                owner = ref.Owner
                if owner is None or _is_mep_system(owner):
                    continue
                oid = _safe_eid(owner)
                if oid in (own, skip_id) or not is_pipe(owner):
                    continue
                out.append(owner)
        except Exception:
            continue
    return out


def reconnect_candidate_reason(doc, pipe, system_type_ids):
    """Why an open pipe end shall NOT be moved onto a valve connector, or
    None when it may be (n=58): the pipe shall be new construction and on
    one of system_type_ids, the piping System Types the valve was joined to
    before its Type swap."""
    if not system_type_ids:
        return "the valve's piping system could not be read"
    if not is_new_construction(pipe, doc):
        return "existing phase (or phase unreadable)"
    sid = pipe_system_type_id(pipe)
    if sid is None or sid not in system_type_ids:
        return "on another piping system ({})".format(sid)
    return None


def reconnect_open_ends(doc, element, max_gap_ft=1.5, system_type_ids=None,
                        piping_only=False):
    """Rejoin each open connector of element to the open pipe end lined up
    with it within max_gap_ft: the pipe end is moved onto the connector and
    connected. Returns the number of ends joined. Call inside a transaction.

    Only NEW construction pipes on the same piping System Type as the valve
    are moved or connected (n=58, Colin 2026-11-20); every move and connect
    is logged with the pipe id. system_type_ids are the System Types read
    before the swap (connected_pipe_system_type_ids); None reads them now.
    With none readable nothing is moved.

    piping_only (gas): an open connector that is not piping (for example an
    electrical connector on a gas solenoid valve, review n=30) is skipped.
    Water passes False and keeps its behavior.
    """
    from Autodesk.Revit.DB import (BoundingBoxIntersectsFilter, Line,
                                   Outline, XYZ)
    fn = "reconnect_open_ends"
    eid = _safe_eid(element)
    manager = _get_connector_manager(element)
    if manager is None:
        return 0
    if system_type_ids is None:
        system_type_ids = connected_pipe_system_type_ids(element)
    if not system_type_ids:
        _log_entry("WARNING", fn, eid,
                   "Piping system NOT READABLE, no pipe end moved.")
        return 0
    joined = 0
    for vc in manager.Connectors:
        if piping_only and not _is_piping_connector(vc):
            _log_entry("INFO", fn, eid,
                       "Open connector is not piping: skipped.")
            continue
        try:
            if vc.IsConnected:
                continue
            o = vc.Origin
            axis = vc.CoordinateSystem.BasisZ
        except Exception:
            continue
        m = max_gap_ft
        box = Outline(XYZ(o.X - m, o.Y - m, o.Z - m),
                      XYZ(o.X + m, o.Y + m, o.Z + m))
        best, best_d = None, None
        pipes = (FilteredElementCollector(doc)
                 .OfCategory(BuiltInCategory.OST_PipeCurves)
                 .WherePasses(BoundingBoxIntersectsFilter(box))
                 .WhereElementIsNotElementType())
        for pipe in pipes:
            why_not = reconnect_candidate_reason(doc, pipe, system_type_ids)
            if why_not is not None:
                _log_entry("INFO", fn, _safe_eid(pipe),
                           "Not moved onto valve {}: {}.".format(eid, why_not))
                continue
            for pc in pipe.ConnectorManager.Connectors:
                try:
                    if pc.IsConnected or str(pc.ConnectorType) != "End":
                        continue
                    d = pc.Origin.DistanceTo(o)
                    if d > max_gap_ft:
                        continue
                    if d > 1e-6:
                        gap = (pc.Origin - o).Normalize()
                        if abs(gap.DotProduct(axis)) < 0.99:
                            continue      # not in line with the valve end
                    if best_d is None or d < best_d:
                        best, best_d = (pipe, pc), d
                except Exception:
                    continue
        if best is None:
            continue
        pipe, pc = best
        pid = _safe_eid(pipe)
        curve = pipe.Location.Curve
        a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
        if a.DistanceTo(pc.Origin) < b.DistanceTo(pc.Origin):
            pipe.Location.Curve = Line.CreateBound(o, b)
        else:
            pipe.Location.Curve = Line.CreateBound(a, o)
        _log_entry("INFO", fn, pid,
                   "Pipe end moved {:.3f} ft onto valve {}.".format(
                       float(best_d), eid))
        doc.Regenerate()
        connected = False
        for c in pipe.ConnectorManager.Connectors:
            if not c.IsConnected and c.Origin.DistanceTo(o) < 1e-3:
                c.ConnectTo(vc)
                joined += 1
                connected = True
                _log_entry("INFO", fn, pid,
                           "Pipe end connected to valve {}.".format(eid))
                break
        if not connected:
            _log_entry("WARNING", fn, pid,
                       "Pipe end moved onto valve {} but NOT connected."
                       .format(eid))
    return joined


# =============================================================================
# ELEMENT LOCATION
# =============================================================================

def is_pipe(element):
    """Return True if the element is a Revit pipe."""
    try:
        return element.GetType().Name == "Pipe"
    except Exception:
        return False


def get_element_by_id(doc, element_id_int):
    """Retrieve a Revit element by integer id (make_element_id, every
    Revit version). Returns None on failure."""
    try:
        return doc.GetElement(make_element_id(element_id_int))
    except Exception as e:
        _log_entry("ERROR", "get_element_by_id", element_id_int,
                   "doc.GetElement failed: {}".format(str(e)))
        return None


def lib_folder():
    """The folder this lib was loaded from, for the console header, so a
    stale second copy of the extension shows at once (G7C, 2026-11-04)."""
    return os.path.dirname(os.path.abspath(__file__))


def is_valid_element(element):
    """False when element is None or Revit has deleted it.

    Element.IsValidObject turns False when the element is deleted, for
    example a fitting Revit replaces when the pipes on it change size. Every
    other property read on such an element raises.
    """
    if element is None:
        return False
    try:
        return bool(getattr(element, "IsValidObject", True))
    except Exception:
        return False


def current_element(doc, element_id_int):
    """The element now in the model under this id, or None when it is gone."""
    element = get_element_by_id(doc, element_id_int)
    return element if is_valid_element(element) else None


def _distance(xyz, point):
    return ((xyz.X - point[0]) ** 2 + (xyz.Y - point[1]) ** 2 +
            (xyz.Z - point[2]) ** 2) ** 0.5


def find_replacement_fitting(pipes, location_xyz, known_ids):
    """The fitting Revit placed where a deleted one was.

    When pipes are resized Revit may delete a fitting and place another
    (a coupling between two pipes that now differ becomes a transition, or
    the routing preferences pick another family for the new size). The
    replacement sits on the end of the same pipes. For each pipe that still
    exists, the connector nearest the old fitting's location is read and the
    first element on it that is not a pipe, not a system and not already in
    the graph is returned.

    Args:
        pipes:        the pipes that touched the deleted fitting.
        location_xyz: [x, y, z] of the deleted fitting, in feet.
        known_ids:    set of element ids already in the graph (never
                      returned, so a fitting is not sized twice).

    Returns:
        (element, distance_ft) or (None, None).
    """
    fn = "find_replacement_fitting"
    if not location_xyz:
        _log_entry("WARNING", fn, None, "No location for the old fitting.")
        return None, None
    best, best_d = None, None
    for pipe in pipes:
        if not is_valid_element(pipe):
            continue
        manager = _get_connector_manager(pipe)
        if manager is None:
            continue
        nearest, nearest_d = None, None
        for connector in manager.Connectors:
            try:
                d = _distance(connector.Origin, location_xyz)
            except Exception:
                continue
            if nearest_d is None or d < nearest_d:
                nearest, nearest_d = connector, d
        if nearest is None or not nearest.IsConnected:
            continue
        for ref in nearest.AllRefs:
            owner = ref.Owner
            if owner is None or not is_valid_element(owner):
                continue
            if _is_mep_system(owner) or is_pipe(owner):
                continue
            oid = _safe_eid(owner)
            if oid is None or oid == _safe_eid(pipe) or oid in known_ids:
                continue
            if best_d is None or nearest_d < best_d:
                best, best_d = owner, nearest_d
    _log_entry("INFO", fn, _safe_eid(best) if best is not None else None,
               "Replacement fitting {}.".format(
                   "found" if best is not None else "NOT FOUND"))
    return best, best_d


_PART_UNDEFINED = ("", "Undefined", "UndefinedPartType")


def _part_type_text(element):
    """The fitting's MEPModel.PartType as text ("Transition", "Elbow"...),
    or None when it cannot be read or is Undefined."""
    try:
        text = str(element.MEPModel.PartType)
    except Exception:
        return None
    return None if text in _PART_UNDEFINED else text


def _family_part_type_text(element):
    """The family's FAMILY_CONTENT_PART_TYPE parameter (Family level, so it
    is read from element.Symbol.Family) as the PartType name, or None."""
    try:
        from Autodesk.Revit.DB import PartType
        param = element.Symbol.Family.get_Parameter(
            BuiltInParameter.FAMILY_CONTENT_PART_TYPE)
        if param is None:
            return None
        value = int(param.AsInteger())
        for name in ("Transition", "Elbow", "Tee", "Cross", "Union", "Cap",
                     "Valve", "Wye", "Coupling"):
            member = getattr(PartType, name, None)
            if member is not None and int(member) == value:
                return name
    except Exception:
        return None
    return None


def is_transition(element):
    """True when a fitting is a transition (reducer), whose two sizes come
    from its pipes and which Revit updates or removes itself when they change.

    Read in order: the fitting's MEPModel.PartType, then the family's
    FAMILY_CONTENT_PART_TYPE parameter, and only when neither reads a defined
    part type, "transition" in the family name (case insensitive). A part
    type that reads as anything else is trusted (an elbow named
    "Transition Elbow" is an elbow). Never raises.

    Not verified live in Revit yet (2026-11-19): MEPModel.PartType and
    PartType.Transition are the documented API; the first Size Gas run shall
    confirm which of the three reads answers (the log line says which).
    """
    fn = "is_transition"
    eid = _safe_eid(element)
    if element is None or not is_valid_element(element):
        return False
    text = _part_type_text(element)
    source = "MEPModel.PartType"
    if text is None:
        text = _family_part_type_text(element)
        source = "FAMILY_CONTENT_PART_TYPE"
    if text is not None:
        result = (text == "Transition")
        _log_entry("INFO", fn, eid, "Part type {} (read from {}): {}.".format(
            text, source, "transition" if result else "not a transition"))
        return result
    name = get_element_family_name(element) or ""
    result = "transition" in name.lower()
    _log_entry("INFO", fn, eid,
               "No part type readable; family name '{}': {}.".format(
                   name, "transition" if result else "not a transition"))
    return result


_NOT_PIPING_DOMAINS = ("DomainElectrical", "DomainHvac",
                       "DomainCableTrayConduit")


def piping_connectors(connectors, element_id=None):
    """The connector dicts from get_connectors() that are piping connectors.

    A gas solenoid or Ansul valve family with an electrical connector read
    as 3 connectors, so it was typed a tee, lost its valve symbol and failed
    the One-Line gate as an open fitting (review n=30). Only a connector whose
    domain reads electrical, HVAC or cable tray/conduit is dropped; an
    unreadable (None) or undefined domain still counts as piping, so a read
    failure never loses a pipe connection. Pure, logs each one dropped.
    """
    kept = []
    for c in connectors or []:
        if c.get("domain") in _NOT_PIPING_DOMAINS:
            _log_entry("INFO", "piping_connectors", element_id,
                       "Connector {} is {}: not counted as piping.".format(
                           c.get("connector_index"), c.get("domain")))
            continue
        kept.append(c)
    return kept


def get_piping_connectors(element):
    """get_connectors(element) keeping only its piping connectors
    (piping_connectors). For the gas paths: an electrical connector on a
    meter or valve family is never counted or listed (review n=30). Water
    keeps get_connectors()."""
    return piping_connectors(get_connectors(element), _safe_eid(element))


def _is_piping_connector(connector):
    """A raw Revit Connector is piping unless its Domain reads electrical,
    HVAC or cable tray/conduit. An unreadable Domain counts as piping, as in
    piping_connectors(), so a read failure never loses a pipe end."""
    try:
        return str(connector.Domain) not in _NOT_PIPING_DOMAINS
    except Exception as e:
        _log_entry("INFO", "_is_piping_connector", None,
                   "Connector Domain not readable ({}), counted as "
                   "piping.".format(str(e)))
        return True


def is_elbow(element):
    """True when a fitting is an elbow (adds the elbow equivalent length).

    Read in order, like is_transition: the fitting's MEPModel.PartType, then
    the family's FAMILY_CONTENT_PART_TYPE parameter (mapped to the PartType
    enum by _family_part_type_text), and only when neither reads a defined
    part type, the family name keywords (shared_params.ELBOW_FAMILY_KEYWORDS
    as substrings, ELBOW_FAMILY_WORDS as whole words, any case). So "90 Ell -
    Threaded" or "Pipe Bend" content still counts its 5 ft (review n=56).
    Never raises.

    UNVERIFIED Revit API: MEPModel.PartType and the PartType.Elbow member are
    the documented API, and FAMILY_CONTENT_PART_TYPE.AsInteger() is assumed
    to hold the PartType enum value. The first live run shall confirm which
    read answers (the log line says which).
    """
    fn = "is_elbow"
    eid = _safe_eid(element)
    if element is None:
        return False
    text = _part_type_text(element)
    source = "MEPModel.PartType"
    if text is None:
        text = _family_part_type_text(element)
        source = "FAMILY_CONTENT_PART_TYPE"
    if text is not None:
        result = (text == "Elbow")
        _log_entry("INFO", fn, eid, "Part type {} (read from {}): {}.".format(
            text, source, "elbow" if result else "not an elbow"))
        return result
    name = get_element_family_name(element) or ""
    result = elbow_by_name(name)
    _log_entry("INFO", fn, eid,
               "No part type readable; family name '{}': {}.".format(
                   name, "elbow" if result else "not an elbow"))
    return result


def elbow_by_name(name):
    """The family name fallback of is_elbow. Pure, no Revit."""
    lowered = (name or "").lower()
    if any(kw in lowered for kw in shared_params.ELBOW_FAMILY_KEYWORDS):
        return True
    words = "".join(ch if ch.isalnum() else " " for ch in lowered).split()
    return any(w in shared_params.ELBOW_FAMILY_WORDS for w in words)


def pipes_joined(pipes):
    """True when two of the given pipes now connect to each other.

    Used after a resize: a transition Revit removed (its pipes are now the
    same size) leaves its two pipes joined end to end. Deleted pipes are
    ignored. Never raises.
    """
    live = [p for p in pipes if is_valid_element(p)]
    for i, a in enumerate(live):
        ida = _safe_eid(a)
        manager = _get_connector_manager(a)
        if manager is None:
            continue
        for b in live[i + 1:]:
            idb = _safe_eid(b)
            try:
                for connector in manager.Connectors:
                    if not connector.IsConnected:
                        continue
                    for ref in connector.AllRefs:
                        owner = ref.Owner
                        if (owner is not None and is_valid_element(owner)
                                and _safe_eid(owner) == idb and idb != ida):
                            return True
            except Exception:
                continue
    return False


def ends_connected(pipes, location_xyz):
    """True when every live pipe's end nearest location_xyz is connected to
    another element, and at least one pipe is live.

    Used for a transition Revit removed or replaced while the pipes were
    resized (Horse Creek, 2026-11-19): the pipe end where it sat now joins a
    tee, a valve, another pipe or a new transition, so nothing is open. A
    pipe end left open means a real break. Never raises.
    """
    if not location_xyz:
        return False
    live = [p for p in pipes if is_valid_element(p)]
    if not live:
        return False
    for pipe in live:
        manager = _get_connector_manager(pipe)
        if manager is None:
            return False
        nearest, nearest_d = None, None
        try:
            for connector in manager.Connectors:
                d = _distance(connector.Origin, location_xyz)
                if nearest_d is None or d < nearest_d:
                    nearest, nearest_d = connector, d
        except Exception:
            return False
        if nearest is None or not nearest.IsConnected:
            return False
        pid = _safe_eid(pipe)
        others = 0
        try:
            for ref in nearest.AllRefs:
                owner = ref.Owner
                if (owner is None or _is_mep_system(owner)
                        or _safe_eid(owner) == pid):
                    continue
                others += 1
        except Exception:
            return False
        if others == 0:
            return False
    return True


def get_last_phase_id(doc):
    """Id of the project's LAST phase (normally New Construction), as an int.

    doc.Phases is in phase order, oldest first. Returns None if it cannot be
    read.
    """
    try:
        phases = doc.Phases
        if phases.Size == 0:
            return None
        return eid_int(phases.get_Item(phases.Size - 1).Id)
    except Exception as e:
        _log_entry("WARNING", "get_last_phase_id", None,
                   "Could not read the project phases: {}".format(str(e)))
        return None


def get_created_phase_id(element):
    """Return the id of the phase an element was created in, as an int.

    Used to tell new construction from existing: two connected elements whose
    created phases differ sit on opposite sides of an existing tie-in.

    Returns:
        int phase id, or None if the element has no phase or it cannot be read.
    """
    fn = "get_created_phase_id"

    if element is None:
        _log_entry("ERROR", fn, None, "Element is None.")
        return None

    # _safe_eid: an element Revit deleted (a fitting replaced when its pipes
    # were resized) raises on .Id, and that once rolled back every fitting
    # in Size Gas (G7C, 2026-11-04).
    eid = _safe_eid(element)
    try:
        phase_id = eid_int(element.CreatedPhaseId)
    except Exception as e:
        _log_entry("INFO", fn, eid,
                   "No readable CreatedPhaseId ({}).".format(str(e)))
        return None

    if phase_id is None or phase_id < 0:
        _log_entry("INFO", fn, eid, "Element has no created phase.")
        return None
    _log_entry("INFO", fn, eid, "Created phase id {}.".format(phase_id))
    return phase_id


def is_new_construction(element, doc):
    """True when the element was created in the project's LAST phase.

    The one test for "new construction" (Colin, 2026-11-02). It fails
    CLOSED: when either phase cannot be read the element is treated as
    existing, logged, and is never resized.
    """
    fn = "is_new_construction"
    eid = _safe_eid(element)
    created = get_created_phase_id(element)
    last = get_last_phase_id(doc)
    if created is None or last is None:
        _log_entry("WARNING", fn, eid,
                   "Phase not readable (created {}, last {}). Treated as "
                   "EXISTING, not resized.".format(created, last))
        return False
    is_new = (created == last)
    _log_entry("INFO", fn, eid,
               "Created phase {}, last phase {}: {}.".format(
                   created, last, "new construction" if is_new else "existing"))
    return is_new


def get_element_location(element):
    """Return the XYZ location of an element as a [x, y, z] list in decimal feet.
    
    For point-located elements (families, fittings): reads Location.Point.
    For curve-located elements (pipes): reads Location.Curve.GetEndPoint(0).
    
    Args:
        element: Any Revit element with a Location.
        
    Returns:
        [x, y, z] list of floats in decimal feet, or None on failure.
    """
    fn = "get_element_location"

    if element is None:
        _log_entry("ERROR", fn, None, "Element is None.")
        return None

    eid = eid_int(element.Id)

    try:
        location = element.Location

        # Try point location first (families, fittings, equipment)
        try:
            point = location.Point
            xyz = [round(point.X, 4), round(point.Y, 4), round(point.Z, 4)]
            _log_entry("INFO", fn, eid,
                       "Location (Point) = [{}, {}, {}] ft.".format(*xyz))
            return xyz
        except Exception:
            pass

        # Try curve location (pipes)
        try:
            pt = location.Curve.GetEndPoint(0)
            xyz = [round(pt.X, 4), round(pt.Y, 4), round(pt.Z, 4)]
            _log_entry("INFO", fn, eid,
                       "Location (Curve start) = [{}, {}, {}] ft.".format(*xyz))
            return xyz
        except Exception:
            pass

        _log_entry("WARNING", fn, eid,
                   "Could not read location  -  not a point or curve element.")
        return None

    except Exception as e:
        _log_entry("ERROR", fn, eid,
                   "Failed to read element location: {}".format(str(e)))
        return None


# =============================================================================
# METER VALIDATION
# =============================================================================

def validate_selected_element(element):
    """Validate that the selected element is suitable as a gas meter start point.
    
    Checks:
        1. Element is not None
        2. Element has a ConnectorManager (has MEP connectors)
        3. Element has at least one connector with Direction = Out (building side)
        4. The Out connector is connected to something (not floating)
    
    Args:
        element: The user-selected Revit element.
        
    Returns:
        Dict with keys:
            - is_valid: bool
            - reason: str describing pass or first failure found
            - connector_summary: list of connector direction strings
    """
    fn = "validate_selected_element"

    if element is None:
        _log_entry("ERROR", fn, None, "Selected element is None.")
        return {
            "is_valid": False,
            "reason": "No element selected. Please select the gas meter.",
            "connector_summary": []
        }

    eid = eid_int(element.Id)

    # Check ConnectorManager exists - tries element.ConnectorManager
    # and element.MEPModel.ConnectorManager for equipment families
    cm = _get_connector_manager(element)
    if cm is None:
        _log_entry("ERROR", fn, eid,
                   "No ConnectorManager found via any access path.")
        return {
            "is_valid": False,
            "reason": "Selected element has no MEP connectors. Please select the gas meter.",
            "connector_summary": []
        }

    # Piping connectors only (n=30): an electrical connector on the meter
    # family never stands in for its gas outlet.
    connectors = get_piping_connectors(element)
    connector_summary = [c["direction"] for c in connectors]

    if not connectors:
        _log_entry("ERROR", fn, eid, "No connectors found on selected element.")
        return {
            "is_valid": False,
            "reason": "Selected element has no connectors.",
            "connector_summary": connector_summary
        }

    # Check for at least one Out connector
    out_connectors = [c for c in connectors if c["direction"] == "Out"]
    if not out_connectors:
        _log_entry("ERROR", fn, eid,
                   "No Out connector found. Directions found: {}".format(connector_summary))
        return {
            "is_valid": False,
            "reason": (
                "Selected element has no Out connector. "
                "The meter family shall have its building-side connector set to Flow = Out. "
                "Connector directions found: {}".format(connector_summary)
            ),
            "connector_summary": connector_summary
        }

    # Check that the Out connector is actually connected to piping
    out_connector = out_connectors[0]
    if not out_connector["is_connected"]:
        _log_entry("ERROR", fn, eid,
                   "Out connector is not connected to any piping.")
        return {
            "is_valid": False,
            "reason": (
                "The meter's Out connector is not connected to any piping. "
                "Please connect the meter to the gas distribution piping."
            ),
            "connector_summary": connector_summary
        }

    _log_entry("INFO", fn, eid,
               "Validation PASSED. Out connector connected to element {}.".format(
                   out_connector["connected_element_id"]))

    return {
        "is_valid": True,
        "reason": "PASS",
        "connector_summary": connector_summary
    }


# =============================================================================
# SHEETS
# =============================================================================

def sheet_hosting_view(doc, view):
    """The ViewSheet the view is placed on, or None."""
    from Autodesk.Revit.DB import ViewSheet
    target = eid_int(view.Id)
    for sheet in FilteredElementCollector(doc).OfClass(ViewSheet):
        for vpid in sheet.GetAllViewports():
            vp = doc.GetElement(vpid)
            if vp is not None and eid_int(vp.ViewId) == target:
                return sheet
    return None


def file_like_source_sheet(doc, new_sheet, source_sheet):
    """Put a new sheet in the same Project Browser folder as its source sheet
    by copying each parameter the sheet browser organization groups by
    (Colin, 2026-10-16: every new sheet goes into the sheet organization).

    Best effort. Returns None on success, or the error text so the caller can
    report it. Never raises.
    """
    if source_sheet is None:
        return None
    from Autodesk.Revit.DB import BrowserOrganization, StorageType
    try:
        bo = BrowserOrganization.GetCurrentBrowserOrganizationForSheets(doc)
        for info in bo.GetFolderItems(source_sheet.Id):
            # FolderItemInfo.ElementId is the grouping parameter's id
            # (confirmed via Revit MCP 2026-10-16: 'Category' on OLMC).
            pid = info.ElementId
            if eid_int(pid) in (int(BuiltInParameter.SHEET_NUMBER),
                                int(BuiltInParameter.SHEET_NAME)):
                continue
            src = None
            for p in source_sheet.Parameters:
                if p.Id == pid:
                    src = p
                    break
            if src is None:
                continue
            for p in new_sheet.Parameters:
                if p.Id == pid and not p.IsReadOnly:
                    if src.StorageType == StorageType.String:
                        p.Set(src.AsString() or '')
                    elif src.StorageType == StorageType.Integer:
                        p.Set(src.AsInteger())
                    elif src.StorageType == StorageType.Double:
                        p.Set(src.AsDouble())
                    elif src.StorageType == StorageType.ElementId:
                        p.Set(src.AsElementId())
                    break
    except Exception as ex:
        return str(ex)
    return None


# ---------------------------------------------------------------------------
# One element per transaction, no Revit dialogs (moved from duct_size_run,
# 2026-11-13, shared by every sizer and the headless entry points)
# ---------------------------------------------------------------------------

_PREPROCESSOR_CLASS = []


def rollback_on_error_preprocessor():
    """New IFailuresPreprocessor that deletes warnings and, on an error, rolls
    back its transaction and keeps the message in .errors. Never shows a Revit
    dialog. The class is built on first use so the CPython test stubs of
    Autodesk.Revit.DB need none of the failure API names."""
    if not _PREPROCESSOR_CLASS:
        from Autodesk.Revit.DB import (
            FailureProcessingResult, FailureSeverity, IFailuresPreprocessor)

        class RollbackOnErrorPreprocessor(IFailuresPreprocessor):
            def __init__(self):
                self.errors = []

            def PreprocessFailures(self, accessor):
                rollback = False
                for message in accessor.GetFailureMessages():
                    if message.GetSeverity() == FailureSeverity.Warning:
                        accessor.DeleteWarning(message)
                    else:
                        rollback = True
                        try:
                            self.errors.append(message.GetDescriptionText())
                        except Exception:
                            self.errors.append("Revit error")
                if rollback:
                    return FailureProcessingResult.ProceedWithRollBack
                return FailureProcessingResult.Continue

        _PREPROCESSOR_CLASS.append(RollbackOnErrorPreprocessor)
    return _PREPROCESSOR_CLASS[0]()


def exc_text(exc):
    """Exception text that never raises (IronPython .NET exceptions)."""
    try:
        return str(exc)
    except Exception:
        return repr(exc)


def run_in_transaction(doc, name, action):
    """Run action() in its own transaction with rollback_on_error_preprocessor().
    Returns None when committed, else the error text (nothing kept)."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    t = Transaction(doc, name)
    handler = rollback_on_error_preprocessor()
    options = t.GetFailureHandlingOptions()
    options.SetFailuresPreprocessor(handler)
    options.SetClearAfterRollback(True)
    t.SetFailureHandlingOptions(options)
    t.Start()
    try:
        action()
        doc.Regenerate()
    except Exception as exc:
        t.RollBack()
        return exc_text(exc)
    try:
        status = t.Commit()
    except Exception as exc:
        try:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
        except Exception:
            pass
        return exc_text(exc)
    if status != TransactionStatus.Committed:
        return "; ".join(handler.errors) or "rolled back by Revit"
    return None


def quiet_transaction_factory():
    """(factory, check) for tools that take a transaction_factory(doc, name).

    Each Transaction the factory makes carries rollback_on_error_preprocessor()
    so a Revit warning never opens a dialog (headless runs). check() returns
    one error text per transaction that did not commit, empty when all did."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    made = []

    def factory(doc, name):
        t = Transaction(doc, name)
        handler = rollback_on_error_preprocessor()
        options = t.GetFailureHandlingOptions()
        options.SetFailuresPreprocessor(handler)
        options.SetClearAfterRollback(True)
        t.SetFailureHandlingOptions(options)
        made.append((name, t, handler))
        return t

    def check():
        errors = []
        for name, t, handler in made:
            try:
                status = t.GetStatus()
            except Exception as exc:
                errors.append("{}: {}".format(name, exc_text(exc)))
                continue
            if status != TransactionStatus.Committed:
                errors.append("{}: rolled back by Revit ({})".format(
                    name, "; ".join(handler.errors) or str(status)))
        return errors

    return factory, check


# =============================================================================
# FITTINGS: one element per transaction, one undo, joint check
# (Gas Sizer plan section 2, Colin 2026-12-02)
# =============================================================================
# A sizer writes every pipe, fitting and stub in its own transaction
# (run_each) inside one TransactionGroup (run_group), so one bad element is
# one row, never a Revit dialog, and the whole size write is one undo. After
# a fitting is resized, the joints it had before are compared with the ones
# it has now (neighbour_ids, lost_neighbours); a joint that came apart is
# held by sliding the fitting at most 6 in. along a pipe still joined to it
# (hold_joint), else that one fitting is rolled back and named.

SLIDE_MAX_FT = 0.5          # Colin, 2026-12-02: RJA piping is never over 3 in.
SLIDE_AXIS_TOL_FT = 0.005   # the loose end shall lie on the slide line


def neighbour_ids(element, through_transitions=False):
    """Ids of the pipes and fittings joined to element's piping connectors,
    skipping itself, MEP systems and deleted elements. Never raises.

    through_transitions: a reducer (is_transition) counts as the pipes
    beyond it. Revit puts reducers on a valve sized by Type when its pipes
    are resized first and removes them when the valve takes the pipe size
    (G10, 2026-12-02), so the valve is still joined to the same pipes."""
    ids = set()
    own = _safe_eid(element)
    manager = _get_connector_manager(element)
    if manager is None:
        return ids
    try:
        connectors = list(manager.Connectors)
    except Exception:
        return ids
    for c in connectors:
        try:
            if not _is_piping_connector(c) or not c.IsConnected:
                continue
            for ref in c.AllRefs:
                owner = ref.Owner
                if (owner is None or not is_valid_element(owner)
                        or _is_mep_system(owner)):
                    continue
                oid = _safe_eid(owner)
                if oid is None or oid == own:
                    continue
                if through_transitions and not is_pipe(owner) and \
                        is_transition(owner):
                    beyond = [_safe_eid(p) for p in _pipes_beyond(owner, own)]
                    if beyond:
                        ids.update(beyond)
                        continue
                ids.add(oid)
        except Exception as exc:
            _log_entry("WARNING", "neighbour_ids", own,
                       "Connector read failed: {}".format(exc_text(exc)))
    return ids


def lost_neighbours(before, after):
    """The neighbour ids joined before a resize and not after. Pure.
    Compared by element id, so it does not depend on Connector.Id
    surviving the resize."""
    return set(before or ()) - set(after or ())


def slide_vector(fit_xyz, end_xyz, axis_xyz, max_ft=SLIDE_MAX_FT,
                 tol_ft=SLIDE_AXIS_TOL_FT):
    """The move (x, y, z) in feet that puts a fitting connector at fit_xyz
    onto a loose pipe end at end_xyz, sliding along axis_xyz only. Pure.

    None when the end is off the slide line by more than tol_ft (a tee
    branch or the second leg of an elbow cannot be closed by a slide) or
    the slide is longer than max_ft. (0, 0, 0) when already there."""
    ax = [float(v) for v in axis_xyz]
    n = (ax[0] ** 2 + ax[1] ** 2 + ax[2] ** 2) ** 0.5
    if n < 1e-9:
        return None
    ax = [v / n for v in ax]
    gap = [float(end_xyz[i]) - float(fit_xyz[i]) for i in range(3)]
    along = gap[0] * ax[0] + gap[1] * ax[1] + gap[2] * ax[2]
    off = [gap[i] - along * ax[i] for i in range(3)]
    if (off[0] ** 2 + off[1] ** 2 + off[2] ** 2) ** 0.5 > tol_ft:
        return None
    if abs(along) > max_ft + 1e-9:
        return None
    if abs(along) < 1e-9:
        return (0.0, 0.0, 0.0)
    return tuple(along * v for v in ax)


def _xyz_tuple(p):
    return (p.X, p.Y, p.Z)


def _pipe_axis(pipe):
    """Direction of a straight pipe as a tuple, or None."""
    try:
        curve = pipe.Location.Curve
        a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
        return (b.X - a.X, b.Y - a.Y, b.Z - a.Z)
    except Exception:
        return None


def _pipe_ends(pipe):
    """The two end points of a pipe as tuples, or None."""
    try:
        curve = pipe.Location.Curve
        return (_xyz_tuple(curve.GetEndPoint(0)),
                _xyz_tuple(curve.GetEndPoint(1)))
    except Exception:
        return None


def _same_ends(a, b, tol=1e-4):
    """Both end points within tol (feet). Pure."""
    if a is None or b is None:
        return a is b
    for p, q in zip(a, b):
        if sum((p[i] - q[i]) ** 2 for i in range(3)) ** 0.5 > tol:
            return False
    return True


def _open_piping_connectors(element):
    manager = _get_connector_manager(element)
    out = []
    if manager is None:
        return out
    try:
        connectors = list(manager.Connectors)
    except Exception:
        return out
    for c in connectors:
        try:
            if _is_piping_connector(c) and not c.IsConnected:
                out.append(c)
        except Exception:
            continue
    return out


def _connector_joined_to(element, other_id):
    """element's piping connector joined to other_id, or None."""
    manager = _get_connector_manager(element)
    if manager is None:
        return None
    for c in manager.Connectors:
        try:
            if not _is_piping_connector(c) or not c.IsConnected:
                continue
            if any(_safe_eid(r.Owner) == other_id for r in c.AllRefs):
                return c
        except Exception:
            continue
    return None


def hold_joint(doc, fitting, lost_ids, max_ft=SLIDE_MAX_FT):
    """Rejoin the pipe a resize pulled off fitting, by sliding the fitting.
    Call inside the fitting's own transaction. Returns (held, note).

    The loose end is the lost pipe's open end nearest an open fitting
    connector. The fitting may slide only along a NEW construction,
    unpinned pipe still joined to it, and only when the loose end lies on
    that pipe's line within max_ft (slide_vector). After the move the still
    joined pipe end is checked and, if Revit did not drag it, stretched
    onto its connector and joined again; then the loose end is connected.
    Only one lost joint can be held.

    UNVERIFIED Revit API (live check, plan section 8): whether
    ElementTransformUtils.MoveElement drags joined pipe ends with a
    fitting. Both outcomes are handled; the joints are read back after the
    move, never assumed.
    """
    from Autodesk.Revit.DB import ElementTransformUtils, Line, XYZ
    fn = "hold_joint"
    fid = _safe_eid(fitting)
    lost_ids = set(lost_ids or ())
    if not lost_ids:
        return True, None
    if len(lost_ids) > 1:
        return False, "{} joints came apart; only one can be held".format(
            len(lost_ids))
    lost_id = list(lost_ids)[0]
    lost = get_element_by_id(doc, lost_id)
    if not is_valid_element(lost) or not is_pipe(lost):
        return False, "element {} that came off is not a pipe".format(lost_id)
    if not is_new_construction(lost, doc):
        return False, "pipe {} is existing phase".format(lost_id)
    best = None
    for fc in _open_piping_connectors(fitting):
        for pc in _open_piping_connectors(lost):
            try:
                d = fc.Origin.DistanceTo(pc.Origin)
            except Exception:
                continue
            if best is None or d < best[2]:
                best = (fc, pc, d)
    if best is None:
        return False, "no open connector pair between the fitting and " \
                      "pipe {}".format(lost_id)
    fc, pc, _ = best
    still = neighbour_ids(fitting)
    # Every element still joined to the fitting may be dragged by the move,
    # so all of them shall be new construction, unpinned pipes (a tee
    # branch on an existing main is never touched; code review 2026-12-02)
    ends_before = {}
    for nid in still:
        el = get_element_by_id(doc, nid)
        if not is_pipe(el) or not is_new_construction(el, doc):
            return False, ("element {} joined to the fitting is not a new "
                           "construction pipe, so the fitting is not "
                           "moved".format(nid))
        try:
            if el.Pinned:
                return False, "pipe {} is pinned".format(nid)
        except Exception:
            pass
        ends_before[nid] = _pipe_ends(el)
    for other_id in sorted(still):
        other = get_element_by_id(doc, other_id)
        axis = _pipe_axis(other)
        if axis is None:
            continue
        move = slide_vector(_xyz_tuple(fc.Origin), _xyz_tuple(pc.Origin),
                            axis, max_ft)
        if move is None:
            continue
        joined = _connector_joined_to(fitting, other_id)
        try:
            ElementTransformUtils.MoveElement(doc, fitting.Id, XYZ(*move))
            doc.Regenerate()
        except Exception as exc:
            return False, "slide failed: {}".format(exc_text(exc))
        if joined is not None and other_id not in neighbour_ids(fitting):
            # Revit did not drag the pipe: stretch its end onto the fitting
            o = joined.Origin
            curve = other.Location.Curve
            a, b = curve.GetEndPoint(0), curve.GetEndPoint(1)
            if a.DistanceTo(o) < b.DistanceTo(o):
                other.Location.Curve = Line.CreateBound(o, b)
            else:
                other.Location.Curve = Line.CreateBound(a, o)
            doc.Regenerate()
            for c in other.ConnectorManager.Connectors:
                if not c.IsConnected and c.Origin.DistanceTo(o) < 1e-3:
                    c.ConnectTo(joined)
                    break
        try:
            if not fc.IsConnected and fc.Origin.DistanceTo(pc.Origin) < 1e-3:
                fc.ConnectTo(pc)
        except Exception as exc:
            return False, "rejoin failed: {}".format(exc_text(exc))
        doc.Regenerate()
        now = neighbour_ids(fitting)
        # every joint the fitting had is back, and no pipe other than the
        # slide pipe and the rejoined one moved
        moved = [nid for nid in still if nid != other_id
                 and not _same_ends(ends_before[nid],
                                    _pipe_ends(get_element_by_id(doc, nid)))]
        if moved:
            return False, ("the slide moved pipe {} as well".format(
                ", ".join(str(i) for i in moved)))
        if lost_id in now and still <= now:
            inches = 12.0 * (sum(v * v for v in move) ** 0.5)
            note = "joint held, moved {:.2f} in. along pipe {}".format(
                inches, other_id)
            _log_entry("INFO", fn, fid, note)
            return True, note
        return False, "slid along pipe {} but the joint did not " \
                      "close".format(other_id)
    return False, ("the loose end of pipe {} is not on the line of a pipe "
                   "still joined to the fitting, or is more than {:g} in. "
                   "away".format(lost_id, 12.0 * max_ft))


class Rollback(Exception):
    """Raise inside a run_each item to roll that one item back with a
    reason (for example a joint that could not be held)."""


def run_each(doc, label, items, one_fn, item_id=None, stop_on_failure=False,
             runner=None):
    """one_fn(item) for each item, each in its own run_in_transaction
    (warnings deleted, an error rolls back that item only, no Revit dialog).

    one_fn may return a note string (kept in 'notes'). item_id(item) names
    the row (default: the item). stop_on_failure: the first failure ends
    the loop and sets 'stopped' (Gas Sizer pipes, Colin 2026-12-02: a pipe
    Revit rolls back undoes the whole run). runner(doc, name, action) in
    place of run_in_transaction (tests).

    Returns {'done': n, 'failed': [{'id', 'reason'}], 'notes': [{'id',
    'note'}], 'stopped': bool}."""
    result = {"done": 0, "failed": [], "notes": [], "stopped": False}
    for item in items:
        iid = item_id(item) if item_id is not None else item
        box = {}

        def action(item=item, box=box):
            box["note"] = one_fn(item)

        error = (runner or run_in_transaction)(
            doc, "{} {}".format(label, iid), action)
        if error is None:
            result["done"] += 1
            if box.get("note"):
                result["notes"].append({"id": iid, "note": box["note"]})
            continue
        result["failed"].append({"id": iid, "reason": error})
        _log_entry("WARNING", "run_each", iid,
                   "{}: rolled back ({}).".format(label, error))
        if stop_on_failure:
            result["stopped"] = True
            break
    return result


def run_group(doc, name, fn):
    """fn() inside one TransactionGroup: Assimilate (one undo) when it
    returns, RollBack when it raises or returns a dict with 'rollback'
    True. Returns (kept, result, error_text)."""
    from Autodesk.Revit.DB import TransactionGroup
    group = TransactionGroup(doc, name)
    group.Start()
    try:
        result = fn()
    except Exception as exc:
        group.RollBack()
        _log_entry("WARNING", "run_group", None,
                   "{} rolled back: {}".format(name, exc_text(exc)))
        return False, None, exc_text(exc)
    if isinstance(result, dict) and result.get("rollback"):
        group.RollBack()
        return False, result, result.get("reason") or "rolled back"
    try:
        group.Assimilate()
    except Exception as exc:
        try:
            group.RollBack()
        except Exception:
            pass
        _log_entry("ERROR", "run_group", None,
                   "{} could not be kept: {}".format(name, exc_text(exc)))
        return False, result, exc_text(exc)
    return True, result, None
