# pipe_graph.py
# Connector traversal engine. Walks the gas piping network from the meter
# through every pipe, fitting, and fixture to build a network graph.
#
# Implements:
#   - build_network(origin_element, doc) -> NetworkGraph
#
# IronPython 2.7  -  Revit API via Autodesk.Revit.DB

import math

from Autodesk.Revit.DB import ElementId

import shared_params
import revit_helpers
import tie_in


# =============================================================================
# NETWORK GRAPH DATA STRUCTURES
# =============================================================================

class NetworkNode(object):
    """A node in the piping network  -  meter, fitting, or fixture."""

    def __init__(self, element_id, element, node_type):
        """
        Args:
            element_id: int  -  Revit element ID
            element: Revit Element object
            node_type: str  -  "meter", "tee", "fitting", "fixture", "unknown"
        """
        self.element_id         = element_id
        self.element            = element
        self.node_type          = node_type
        self.family_name        = _get_family_name(element)
        self.location_xyz       = revit_helpers.get_element_location(element)
        self.connector_count    = 0
        self.connectors         = []

        # Fixture-specific  -  populated during traversal (gas_end_kind)
        self.gas_load_mbh       = 0.0
        self.fixture_name       = ""
        self.is_gas_fixture     = False

        # Elbow detection  -  the fitting's part type first, then the family
        # name keywords, any case (F3; review n=56: "90 Ell" and "Pipe Bend"
        # content lost its 5 ft). Used by _find_longest_run to add the 5 ft
        # equivalent length.
        self.is_elbow           = revit_helpers.is_elbow(element)

        # Transition (reducer): Revit places one where a resized tee meets a
        # smaller pipe, and shortens that pipe by the reducer's length. Its
        # length counts as pipe in the developed length (Colin, 2026-12-07:
        # "count reducers as continuous pipes"), no elbow or tee equivalent.
        # _process_family_instance also checks the part type and sets
        # transition_length_ft (straight distance between its two connector
        # origins, 0.0 when not a transition or unreadable).
        self.is_transition      = "transition" in (self.family_name or "").lower()
        self.transition_length_ft = 0.0

        # Cumulative load at this node  -  sum of all downstream fixture loads
        self.cumulative_load_mbh = 0.0

        # Pressure regulating valve  -  auto-detected by family name
        # (shared_params.PRV_FAMILY_KEYWORDS), no custom parameters.
        # is_midstream_prv is True only when the pipe run downstream of it is
        # longer than shared_params.PRV_MIDSTREAM_MIN_DOWNSTREAM_FT. A PRV
        # closer to its equipment than that is the equipment's own regulator
        # and is ignored for sizing. downstream_pipe_ft is that run length.
        self.is_prv             = False
        self.is_midstream_prv   = False
        self.downstream_pipe_ft = None

        # Pressure zone  -  number of PRVs between the meter and this node
        # (a PRV itself is still in the zone it regulates FROM). run_key is
        # the element ID of the meter or PRV whose downstream system this
        # node belongs to. Set by _assign_pressure_zones().
        self.zone               = 0
        self.run_key            = None


class NetworkEdge(object):
    """An edge in the piping network  -  a single pipe segment."""

    def __init__(self, element_id, pipe, from_node_id, to_node_id):
        """
        Args:
            element_id: int  -  Revit element ID of the pipe
            pipe: Revit Pipe element
            from_node_id: int  -  upstream node element ID
            to_node_id: int  -  downstream node element ID
        """
        self.element_id         = element_id
        self.pipe               = pipe
        self.from_node_id       = from_node_id
        self.to_node_id         = to_node_id
        self.length_feet        = revit_helpers.get_pipe_length_feet(pipe) or 0.0
        self.diameter_inches    = revit_helpers.get_pipe_diameter_inches(pipe) or 0.0

        # Start and end XYZ captured for one-line diagram layout (Phase 2).
        # The pipe's two END connectors: a tap adds a Curve connector along
        # the pipe, which is not an end (review n=21). A connector whose type
        # could not be read is kept, so older reads behave as before.
        connectors = [c for c in revit_helpers.get_connectors(pipe)
                      if c.get("connector_type") in (None, "End")]
        self.start_xyz = connectors[0]["origin_xyz"] if len(connectors) > 0 else None
        self.end_xyz   = connectors[1]["origin_xyz"] if len(connectors) > 1 else None

        # Cumulative load carried by this segment  -  set after traversal
        self.cumulative_load_mbh = 0.0

        # Pressure zone of this segment (0 = meter side of every PRV, 1 =
        # after one PRV) and the meter/PRV element ID whose longest run
        # governs its sizing. Set by _assign_pressure_zones().
        self.zone               = 0
        self.run_key            = None


class NetworkGraph(object):
    """The complete piping network graph."""

    def __init__(self):
        self.nodes              = {}    # element_id (int) -> NetworkNode
        self.edges              = {}    # element_id (int) -> NetworkEdge
        self.origin_id          = None  # meter element ID
        self.traversal_log      = []    # step-by-step traversal decisions
        self.disconnected       = []    # element IDs the traversal could not reach
        self.longest_run        = None  # populated by _find_longest_run()
        self.node_children      = {}    # node_id -> [child_node_id, ...]
                                        # Records direct fitting-to-fitting connections
                                        # where no pipe exists between them in the model
        self.prv_ids            = []    # element IDs of every PRV reached
        self.midstream_prv_ids  = []    # the PRVs that count as a step down
                                        # (downstream run over the threshold);
                                        # the rest are equipment PRVs, ignored
        self.nested_prv_ids     = []    # mid-stream PRVs downstream of another
                                        # (more than one step down - unsupported)
        self.origin_is_tie_in   = False # True when the run starts at a new pipe
                                        # on an existing building, not at a meter
        self.origin_phase_id    = None  # created phase of the picked new pipe
        self.existing_connections = []  # existing phase element ids the walk
                                        # reached and did not follow
        self.existing           = None  # the existing system the designer
                                        # entered, set by apply_existing_conditions()
        self.zone_runs          = {}    # meter/PRV element ID -> longest-run dict
                                        # for the system that node feeds. Only
                                        # filled when the graph has a mid-stream
                                        # PRV.
        self.non_gas_skipped    = []    # (element_id, classification) of each
                                        # pipe or element on a system that is
                                        # not gas, where the walk stopped (F1)
        self.non_gas_from       = {}    # element_id -> the gas side element
                                        # the walk reached it from (None when
                                        # not known)
        self.data_errors        = []    # dicts {"element_id", "name", "kind",
                                        # "message"}: a gas fixture whose
                                        # GAS_LOAD_MBH is 0, unreadable or
                                        # negative. It carries no load and
                                        # never ends a longest run (n=11, 57)
        self.existing_appliances = []   # existing phase gas appliances a
                                        # tie-in run reached on new piping;
                                        # their load IS counted (n=26)
        self.tapped_pipes       = []    # pipe ids carrying a tap (3+
                                        # connectors in use); each branch
                                        # is charged the whole pipe (n=21)

    def add_node(self, node):
        self.nodes[node.element_id] = node

    def add_edge(self, edge):
        self.edges[edge.element_id] = edge

    def log(self, message):
        self.traversal_log.append(message)


# =============================================================================
# MAIN ENTRY POINT
# =============================================================================

def build_network(origin_element, doc, upstream=None):
    """Walk the connector graph from the meter and build the network.

    Starting from origin_element (the gas meter), follows every connected
    pipe and fitting until all reachable elements are visited. Identifies
    fixtures by GAS_LOAD_MBH (gas_end_kind). Calculates cumulative loads and
    longest run.

    On an existing building origin_element may instead be the first NEW pipe
    at the connection to existing (Colin, 2026-10-13). The graph then starts
    at that connection, and the caller adds the existing system with
    apply_existing_conditions().

    Args:
        origin_element: The user-selected gas meter, or the first new pipe.
        doc: The active Revit Document (needed for GetElement calls).
        upstream: for a picked pipe, what tie_in.resolve_new_pipe_upstream()
            returned. Worked out here when not given.

    Returns:
        NetworkGraph  -  fully populated graph ready for report generation.

    Raises:
        ValueError: a pipe was picked and its upstream end cannot be told.
    """
    graph = NetworkGraph()

    if _is_pipe(origin_element):
        visited, queue = _start_at_new_pipe(graph, doc, origin_element,
                                            upstream)
    else:
        visited, queue = _start_at_meter(graph, doc, origin_element)

    _traverse(graph, doc, visited, queue)
    return graph


def _start_at_new_pipe(graph, doc, pipe, upstream):
    """Start the graph at the first new pipe on an existing building.

    The graph needs a node to start from, and there is no meter element. A
    stand-in origin node is placed at the upstream end of the picked pipe,
    which is the connection to existing. It carries the NEGATIVE of the pipe
    id so it can never collide with a real element. The picked pipe becomes
    the first edge, and the walk goes out of its downstream end only.
    """
    if upstream is None:
        upstream = tie_in.resolve_new_pipe_upstream(pipe, doc)
    if upstream.get("status") != "ok":
        raise ValueError(
            "Could not tell which end of the picked pipe connects to "
            "existing: {}.".format(upstream.get("reason", "unknown")))

    pipe_id = revit_helpers.eid_int(pipe.Id)
    origin_id = -pipe_id
    graph.origin_id = origin_id
    graph.origin_is_tie_in = True
    graph.origin_phase_id = revit_helpers.get_created_phase_id(pipe)

    origin_node = NetworkNode(origin_id, pipe, "meter")
    origin_node.element = None            # there is no element to resize
    origin_node.family_name = "EXISTING GAS CONNECTION"
    origin_node.is_elbow = False
    if upstream.get("upstream_xyz"):
        origin_node.location_xyz = list(upstream["upstream_xyz"])
    graph.add_node(origin_node)
    graph.log("START: existing connection at new pipe {}. Upstream end: "
              "{}".format(pipe_id, upstream.get("reason", "")))

    visited = set([origin_id, pipe_id])
    if upstream.get("upstream_neighbour_id") is not None:
        # Never walk back into the existing piping.
        visited.add(upstream["upstream_neighbour_id"])

    queue = []
    downstream = list(upstream.get("downstream_neighbour_ids") or [])
    if not downstream:
        graph.log("WARNING: Pipe {} has no new construction connected "
                  "downstream of the existing connection.".format(pipe_id))
        graph.disconnected.append(pipe_id)
        graph.add_edge(NetworkEdge(pipe_id, pipe, origin_id, None))
        return visited, queue

    far_id = downstream[0]
    far_element = _get_element(doc, far_id)
    to_id = far_id
    if far_element is not None and _is_pipe(far_element):
        # Pipe joined straight to pipe (n=5): the edge ends at a joint node.
        to_id = _add_joint(graph, pipe, pipe_id, [far_id])
    graph.add_edge(NetworkEdge(pipe_id, pipe, origin_id, to_id))
    if far_element is not None:
        queue.append((far_element, pipe_id))
    else:
        graph.log("WARNING: Could not retrieve far end element {} from pipe "
                  "{}.".format(far_id, pipe_id))
        graph.disconnected.append(far_id)

    for extra_id in downstream[1:]:
        # A tap on the picked pipe. An edge has one far end, so this branch
        # cannot be carried, and it is reported instead of silently dropped.
        graph.log("WARNING: Pipe {} has a second new connection ({}) that is "
                  "NOT included in sizing. Pick a pipe with no taps on "
                  "it.".format(pipe_id, extra_id))
        graph.disconnected.append(extra_id)
        visited.add(extra_id)
    return visited, queue


# System classifications that are never gas. Revit has no gas
# classification: the RJA template's "Natural Gas" System Type classifies as
# OtherPipe (read live 2026-10-13), so a gas pipe is recognised by NOT being
# one of these, never by its System Type name.
_NOT_GAS_CLASSIFICATIONS = (
    "DomesticColdWater", "DomesticHotWater", "Sanitary", "Vent",
    "SupplyHydronic", "ReturnHydronic", "FireProtectWet", "FireProtectDry",
    "FireProtectPreaction", "FireProtectOther", "Storm")


def _not_gas_classification(connector):
    """The connector's system classification when it is one that is never
    gas, else None. A connector with no readable classification is not
    rejected: gas itself reads OtherPipe, and some families report nothing.
    """
    system_type = connector.get("system_type")
    if system_type in _NOT_GAS_CLASSIFICATIONS:
        return system_type
    return None


def not_gas_system_name(name):
    """None when a piping System Type name reads as gas, else the reason it
    does not. A pipe counts as gas only when its System Type name contains
    one of shared_params.GAS_SYSTEM_TYPE_KEYWORDS ("gas", "propane") or has
    one of GAS_SYSTEM_TYPE_WORDS ("LP") as a whole word, any case (Colin,
    2026-11-20, review n=55). Pure."""
    if not name:
        return "its piping System Type name could not be read"
    lowered = name.lower()
    if any(kw in lowered for kw in shared_params.GAS_SYSTEM_TYPE_KEYWORDS):
        return None
    words = "".join(ch if ch.isalnum() else " " for ch in lowered).split()
    if any(w in shared_params.GAS_SYSTEM_TYPE_WORDS for w in words):
        return None
    return ("its piping System Type '{}' does not contain {} or the word "
            "{}".format(
                name,
                " or ".join("'{}'".format(k)
                            for k in shared_params.GAS_SYSTEM_TYPE_KEYWORDS),
                " or ".join("'{}'".format(w.upper())
                            for w in shared_params.GAS_SYSTEM_TYPE_WORDS)))


def _record_non_gas(graph, element_id, classification, from_id=None):
    """Note where the walk stopped at a system that is not gas (F1), once
    per element, and the gas side element it was reached from."""
    if any(eid == element_id for eid, _ in graph.non_gas_skipped):
        return
    graph.non_gas_skipped.append((element_id, classification))
    from_map = getattr(graph, "non_gas_from", None)
    if from_map is not None:
        from_map[element_id] = from_id


def parse_load_mbh(raw):
    """GAS_LOAD_MBH as read, to (load_mbh, problem). Pure.

    Double and Integer read as numbers. A Text parameter is parsed ("64.8",
    "64.8 MBH"). Not set reads 0 with no problem (the zero load data error
    is raised by the caller). A Yes/No, an unparseable text or a negative
    value is a problem: load 0 and a sentence for the data error, never an
    exception that stops the traversal (review n=57).
    """
    if raw is None:
        return 0.0, None
    if isinstance(raw, bool):
        return 0.0, "GAS_LOAD_MBH is a Yes/No parameter, not a number"
    if isinstance(raw, (int, float)):
        value = float(raw)
    else:
        text = str(raw).strip()
        lowered = text.lower()
        if lowered.endswith("mbh"):
            text = text[:-3].strip()
        try:
            value = float(text.replace(",", ""))
        except (TypeError, ValueError):
            return 0.0, "GAS_LOAD_MBH text '{}' is not a number".format(raw)
    if value != value or value in (float("inf"), float("-inf")):
        return 0.0, "GAS_LOAD_MBH '{}' is not a number".format(raw)
    if value < 0.0:
        return 0.0, "GAS_LOAD_MBH {} is negative".format(value)
    return value, None


EXISTING_PREFIX = "(E)"
EXISTING_NO_LOAD = "Existing gas fixture has no load"


def is_existing_name(name):
    """True when FIXTURE_NAME marks existing equipment with the (E) prefix.
    Most engineers model existing equipment as new construction and name it
    "(E) RTU-1" (Colin, 2026-12-02). Pure."""
    return _name_text(name).upper().startswith(EXISTING_PREFIX)


def gas_end_kind(load_raw, plain_number=None, name=None, existing=False,
                 has_load_param=False):
    """Is this element a gas fixture, and can its data be used? Pure.

    The one rule (Colin, 2026-12-02): an element that carries a GAS_LOAD_MBH
    value is a gas fixture, cap or appliance alike; IS_GAS_FIXTURE is
    retired (it was a guaranteed check from early development). A fixture
    needs a load above 0 and a FIXTURE_NAME, or the run stops before
    sizing (fixture_stop_message).

    load_raw: GAS_LOAD_MBH as read (None when the element has no value).
    plain_number: parameter_is_plain_number for a Double load (False means
    the value is in Revit internal units, n=57). existing: an existing phase
    appliance, or a name with the (E) prefix. has_load_param: the element
    carries GAS_LOAD_MBH even though it has no value (a blank load is a gas
    fixture at 0 MBH, not a plain end).

    Returns (kind, error_kind, message, load_mbh): kind "fixture", "bad"
    (a gas fixture whose data cannot be used) or "none" (not a gas fixture).
    """
    if load_raw is None:
        if not has_load_param:
            return "none", None, None, 0.0
        if existing or is_existing_name(name):
            return "bad", "zero_load", EXISTING_NO_LOAD, 0.0
        return "bad", "zero_load", "GAS_LOAD_MBH is blank", 0.0
    load, problem = parse_load_mbh(load_raw)
    if problem is None and isinstance(load_raw, float) and \
            plain_number is False:
        load, problem = 0.0, (
            "GAS_LOAD_MBH is not a plain Number parameter, so its value "
            "({}) is in Revit internal units, not MBH".format(load_raw))
    if problem is not None:
        return "bad", "bad_load", problem, 0.0
    if load <= 0.0:
        if existing or is_existing_name(name):
            return "bad", "zero_load", EXISTING_NO_LOAD, 0.0
        return "bad", "zero_load", "GAS_LOAD_MBH is 0", 0.0
    if not _name_text(name) or _name_text(name).upper() == "UNNAMED":
        return "bad", "no_name", (
            "No FIXTURE_NAME (load {:g} MBH)".format(load)), load
    return "fixture", None, None, load


def _name_text(name):
    """FIXTURE_NAME as stripped text, whatever its storage type (an Integer
    or Yes/No FIXTURE_NAME reads as int or bool)."""
    return ("" if name is None else str(name)).strip()


def has_gas_load_param(element, connector_count, load_raw):
    """Does the element carry GAS_LOAD_MBH as a gas fixture? A value always
    counts. A BLANK parameter counts only on a one connector element (a gas
    cap or a single connection appliance): a project parameter bound to the
    pipe fitting category would otherwise make every elbow and tee a 0 MBH
    fixture. Never raises."""
    if load_raw is not None:
        return True
    if connector_count != 1:
        return False
    return revit_helpers.has_instance_or_type_parameter(
        element, shared_params.PARAM_GAS_LOAD_MBH)


def carries_gas_load(element):
    """True when the element is a gas fixture by has_gas_load_param, the
    walk's own rule: an existing appliance on a tie in run is a gas fixture
    fed by new piping. A blank GAS_LOAD_MBH on a one connector appliance
    counts too, so it reaches the "Existing gas fixture has no load" stop
    instead of being dropped as an existing connection (architecture
    review 2026-12-02)."""
    load_raw = revit_helpers.get_instance_or_type_parameter_value(
        element, shared_params.PARAM_GAS_LOAD_MBH)
    count = len(revit_helpers.piping_connectors(
        revit_helpers.get_connectors(element)))
    return has_gas_load_param(element, count, load_raw)


STOP_ALERT_LINES = 12


def fixture_stop_message(graph, limit=None):
    """The stop text when any gas fixture or cap has 0 MBH, a load that
    cannot be read, or no name, else None (Colin, 2026-12-02). Every one is
    listed by id (limit: at most that many, then "and N more", for the
    popup; the console prints the full list). The engineer completes the
    system on plan and runs again, so the sizes and the diagram are
    accurate. Nothing is sized or drawn."""
    errors = list(getattr(graph, "data_errors", None) or [])
    if not errors:
        return None
    extra = 0
    if limit is not None and len(errors) > limit:
        extra = len(errors) - limit
        errors = errors[:limit]
    lines = ["Gas sizing stopped. Every gas fixture and cap needs a "
             "FIXTURE_NAME and a GAS_LOAD_MBH greater than 0.",
             "",
             "Fix these on plan, then run again. Nothing was sized or "
             "drawn.",
             ""]
    for d in errors:
        name = _name_text(d.get("name"))
        text = str(d.get("message") or d.get("kind") or "").rstrip(".")
        unnamed = not name or name.upper() == "UNNAMED"
        if unnamed and d.get("kind") != "no_name":
            # both faults on one line (Colin, 2026-12-02, G8-5)
            text = "no FIXTURE_NAME, " + text
        lines.append("  {0}  {1}: {2}.".format(
            d.get("element_id"), name or "UNNAMED", text))
    if extra:
        lines.append("  ... and {0} more, listed in the console.".format(
            extra))
    return "\n".join(lines)


def _record_data_error(graph, node, kind, message):
    """A gas fixture whose load cannot be used (n=11, n=57). Colin's rule:
    a 0 MBH fixture is a data error; it is skipped from sizing (it carries no
    load) and from the longest run (it never ends a path)."""
    graph.data_errors.append({"element_id": node.element_id,
                              "name": node.fixture_name,
                              "kind": kind,
                              "message": message})
    graph.log("WARNING: DATA ERROR fixture {} '{}': {}.".format(
        node.element_id, node.fixture_name, message))
    revit_helpers._log_entry("WARNING", "pipe_graph.fixture_load",
                             node.element_id, message)


def data_error_ids(graph):
    """Element ids of the gas fixtures the walk recorded as data errors
    (graph.data_errors, the one record of a 0, unreadable or negative
    GAS_LOAD_MBH). Readers use this, never a second load <= 0 test."""
    return set(d.get("element_id") for d in
               (getattr(graph, "data_errors", None) or []))


def gas_fixtures(graph):
    """The gas fixture nodes (carrying GAS_LOAD_MBH) the walk reached."""
    return [n for n in graph.nodes.values() if n.is_gas_fixture]


def total_connected_mbh(graph):
    """The total connected load of the walked gas fixtures, MBH (float).

    The existing load entered for Connect into Existing is not included:
    it is not a fixture the walk reached. A data error fixture carries 0
    (pipe_graph sets its load to 0), so it adds nothing. Float start: sum([])
    is int 0, and '{:.1f}'.format(0) raises in IronPython 2.7.
    """
    return sum((float(n.gas_load_mbh or 0.0) for n in gas_fixtures(graph)),
               0.0)


def zero_load_stop_message(graph):
    """The Size Gas stop message when the total connected load is 0 MBH,
    else None (n=10, Colin 2026-11-20): sizing a 0 MBH system would write
    the minimum size to every pipe."""
    if total_connected_mbh(graph) > 0:
        return None
    return ("The total connected load is 0 MBH ({} gas fixture(s), every "
            "GAS_LOAD_MBH is 0 or blank), so there is nothing to size.\n\n"
            "Nothing was changed. Enter GAS_LOAD_MBH on the appliances and "
            "run Diagnose before Gas Sizer.".format(len(gas_fixtures(graph))))


def midstream_prv_stop_message(graph, mid_stream_prv):
    """The stop message when Mid Stream PRV is ticked but the walk found no
    mid stream regulator, else None. Size Gas and One-Line both stop on it
    with this text (Colin, 2026-11-20). The PRV keywords named are built
    from shared_params.PRV_FAMILY_KEYWORDS."""
    if not mid_stream_prv or graph.midstream_prv_ids:
        return None
    prv_count = len(graph.prv_ids or [])
    if prv_count:
        why = ("{} regulator(s) were found, but each has {:g} ft of pipe "
               "or less downstream, so they are treated as equipment "
               "PRVs and ignored.".format(
                   prv_count, shared_params.PRV_MIDSTREAM_MIN_DOWNSTREAM_FT))
    else:
        why = ("No pressure regulating valve was found. A PRV is "
               "recognised by {} in its family name; check it is connected "
               "to the piping.".format(shared_params.prv_keywords_text()))
    return ("Mid Stream PRV is checked, but there is no mid-stream "
            "regulator in this system.\n\n{}\n\nUncheck Mid Stream PRV "
            "to size the system as one.".format(why))


def non_fixture_ends(graph):
    """Ends of the run that are not gas fixtures (F2): a cap or an appliance
    with no GAS_LOAD_MBH. They carry no load, so the pipe to them is
    sized at the minimum. Returns the nodes, by element id.

    A one connector node is always listed. So is any other node the walk
    could not go past (review n=20): no pipe leaves it and no fitting hangs
    off it, for example an RTU with a gas connector and an unconnected or
    condensate connector and no GAS_LOAD_MBH, typed "fitting". Not
    listed: gas fixtures, the origin, joints, and a node whose connector
    reaches existing phase piping on a tie-in run (that stop is reported as
    an existing connection).
    """
    out = set()
    for e in graph.edges.values():
        out.add(e.from_node_id)
    for parent, kids in graph.node_children.items():
        if kids:
            out.add(parent)
    existing = set(graph.existing_connections or [])
    ends = []
    for n in graph.nodes.values():
        if n.is_gas_fixture or n.element_id == graph.origin_id:
            continue
        if n.node_type == "joint":
            continue
        if n.node_type == "fixture":
            ends.append(n)
            continue
        if n.element_id in out:
            continue
        if any(c.get("connected_element_id") in existing
               for c in (n.connectors or [])):
            continue
        ends.append(n)
    return sorted(ends, key=lambda n: n.element_id)


_LOG_DIGEST_PREFIXES = ("SKIP", "WARNING", "TERMINAL", "EXISTING", "UNKNOWN")


def log_digest(graph, helper_log=None):
    """The traversal and helper log lines worth reading (F5, Rule 6).

    Traversal lines that start with SKIP, WARNING, TERMINAL, EXISTING or
    UNKNOWN, except the routine "already visited" SKIPs, and every WARNING or
    ERROR entry of revit_helpers.get_log(). Returns two lists of strings.
    """
    walk = [s for s in (graph.traversal_log or [])
            if s.startswith(_LOG_DIGEST_PREFIXES)
            and "already visited" not in s]
    # Every fitting is checked for the three gas fixture parameters and is
    # expected not to have them (G1: 11 fittings gave 33 lines of noise).
    # A missing one only matters on a one connector end.
    fixture_params = (shared_params.PARAM_GAS_LOAD_MBH,
                      shared_params.PARAM_FIXTURE_NAME)
    ends = set(n.element_id for n in graph.nodes.values()
               if n.node_type == "fixture")
    helpers = []
    for e in helper_log or []:
        msg = e.get("message") or ""
        if (e.get("element_id") not in ends and "NOT FOUND" in msg
                and any("'{}'".format(p) in msg for p in fixture_params)):
            continue
        if e.get("level") in ("WARNING", "ERROR"):
            helpers.append("{}: {} element {}: {}".format(
                e.get("level"), e.get("function"),
                e.get("element_id"), e.get("message")))
    return walk, helpers


def check_gas_pipe(pipe):
    """Is a picked pipe on a gas system? (Colin, 2026-10-13: reject a pipe
    that is not a gas piping system.)

    Returns:
        dict with "ok" (bool), "classification" (str or None),
        "system_type_name" (str or None) and "reason" (a sentence, when
        not ok).
    """
    classifications = set()
    for c in revit_helpers.get_connectors(pipe):
        if c.get("system_type"):
            classifications.add(c["system_type"])

    name = revit_helpers.get_piping_system_type_name(pipe)

    classification = ", ".join(sorted(classifications)) or None
    bad = sorted(classifications.intersection(_NOT_GAS_CLASSIFICATIONS))
    if bad:
        return {"ok": False, "classification": classification,
                "system_type_name": name,
                "reason": "the picked pipe is on '{}', classified as {}, "
                          "which is not a gas piping system".format(
                              name or "an unnamed system", ", ".join(bad))}
    if not classifications:
        return {"ok": False, "classification": None, "system_type_name": name,
                "reason": "the system of the picked pipe could not be read, "
                          "so it cannot be confirmed as gas piping"}
    # An OtherPipe system (compressed air, condensate, fuel oil) passes the
    # classification test, so the System Type name decides (n=55).
    name_problem = not_gas_system_name(name)
    if name_problem:
        return {"ok": False, "classification": classification,
                "system_type_name": name,
                "reason": "the picked pipe is classified as {} and {}, so "
                          "it is not a gas piping system".format(
                              classification, name_problem)}
    return {"ok": True, "classification": classification,
            "system_type_name": name, "reason": ""}


def apply_existing_conditions(graph, size_nominal, length_ft, load_mbh):
    """Add the existing system the designer entered to a tie-in graph.

    Colin, 2026-10-13: the existing piping is assumed not modeled, so the
    designer enters its size, its length from the meter to the new connection
    and its total load. The new piping is assumed to be the longest run, so
    the existing length is added to the developed length that picks the table
    row. Whether existing appliances farther away still get adequate gas is
    the engineer's check, not this tool's.

    The existing pipe is never sized. sizing_engine.check_existing_pipe()
    checks it and the caller warns.
    """
    length_ft = float(length_ft)
    graph.existing = {
        "size_nominal": size_nominal,
        "length_ft":    length_ft,
        "load_mbh":     float(load_mbh),
    }
    runs = [graph.longest_run, graph.zone_runs.get(graph.origin_id)]
    for run in runs:
        if run is None or run.get("existing_length_feet") is not None:
            continue
        if run["total_length_feet"] <= 0:
            continue    # no fixture reached: leave it at zero so sizing stops
        run["existing_length_feet"] = length_ft
        run["total_length_feet"] += length_ft
    graph.log("EXISTING: {} in. pipe, {:.1f} ft from the meter to the new "
              "connection, {:.1f} MBH existing load.".format(
                  size_nominal, length_ft, float(load_mbh)))


def _start_at_meter(graph, doc, origin_element):
    """Build the meter node and queue what its Out connector feeds."""
    # --- Build origin node (meter) ---
    origin_id = revit_helpers.eid_int(origin_element.Id)
    graph.origin_id = origin_id

    origin_node = NetworkNode(origin_id, origin_element, "meter")
    origin_node.connectors = revit_helpers.piping_connectors(
        revit_helpers.get_connectors(origin_element), origin_id)
    origin_node.connector_count = len(origin_node.connectors)
    graph.add_node(origin_node)
    graph.log("START: Meter element {} ({})".format(origin_id, origin_node.family_name))

    # --- Traversal ---
    # visited tracks element IDs we have already processed to prevent loops
    visited = set()
    visited.add(origin_id)

    # Queue entries are tuples: (current_element, parent_node_id)
    # Start by walking only the Out connector from the meter
    queue = []

    for connector in origin_node.connectors:
        if connector["direction"] == "Out" and connector["is_connected"]:
            connected_id = connector["connected_element_id"]
            if connected_id is not None:
                connected_element = _get_element(doc, connected_id)
                if connected_element is not None:
                    queue.append((connected_element, origin_id))
                    graph.log(
                        "METER Out connector -> queuing element {} to traverse".format(
                            connected_id))
        elif connector["direction"] == "In":
            graph.log(
                "METER In connector (street side)  -  skipping direction.")

    return visited, queue


def _traverse(graph, doc, visited, queue):
    """Breadth-first walk of everything queued, then the post-calculations."""
    while queue:
        current_element, parent_node_id = queue.pop(0)
        current_id = revit_helpers.eid_int(current_element.Id)

        if current_id in visited:
            graph.log("SKIP: Element {} already visited.".format(current_id))
            continue

        visited.add(current_id)

        # A run that started at a new pipe sizes new construction only.
        # Anything from another phase is existing: the connection to it is
        # assumed adequate for the new load, and the walk stops there
        # (Colin, 2026-10-13). A run from a meter still walks existing
        # piping, which Size Gas skips and audits.
        if graph.origin_is_tie_in and graph.origin_phase_id is not None:
            phase = revit_helpers.get_created_phase_id(current_element)
            if phase is not None and phase != graph.origin_phase_id:
                if (_is_family_instance(current_element) and
                        carries_gas_load(current_element)):
                    # An existing appliance fed by NEW piping (a reused
                    # water heater or range): its load is carried by the new
                    # pipes and its path counts toward the developed length
                    # (review n=26). It is a terminal, so nothing past it
                    # is walked, and it is never resized.
                    graph.existing_appliances.append(current_id)
                    graph.log("EXISTING APPLIANCE: element {} is existing "
                              "phase, fed by new piping. Its load is "
                              "counted.".format(current_id))
                else:
                    graph.existing_connections.append(current_id)
                    graph.log("EXISTING: element {} is existing phase. Not "
                              "followed.".format(current_id))
                    continue

        element_type = current_element.GetType().Name
        graph.log("VISIT: Element {} type={}".format(current_id, element_type))

        # --- Pipe ---
        if _is_pipe(current_element):
            _process_pipe(graph, doc, current_element, parent_node_id,
                          visited, queue)

        # --- Family instance (fitting, fixture, equipment) ---
        elif _is_family_instance(current_element):
            _process_family_instance(graph, doc, current_element, parent_node_id,
                                     visited, queue)

        else:
            graph.log(
                "UNKNOWN element type {} on element {}  -  skipping.".format(
                    element_type, current_id))

    # --- Post-traversal calculations ---
    _calculate_cumulative_loads(graph)
    _find_longest_run(graph)
    _classify_midstream_prvs(graph)
    _assign_pressure_zones(graph)
    _find_zone_runs(graph)

    graph.log("TRAVERSAL COMPLETE: {} nodes, {} edges.".format(
        len(graph.nodes), len(graph.edges)))


# =============================================================================
# ELEMENT PROCESSORS
# =============================================================================

def _process_pipe(graph, doc, pipe, parent_node_id, visited, queue):
    """Process a pipe element  -  create an edge and queue the far end."""
    pipe_id = revit_helpers.eid_int(pipe.Id)

    # Find the two connectors on the pipe
    connectors = revit_helpers.get_connectors(pipe)

    # A pipe on a system that is not gas is never part of the run: no edge,
    # so it is never sized, and nothing past it is walked (Colin, 2026-11-02).
    for c in connectors:
        not_gas = _not_gas_classification(c)
        if not_gas:
            graph.log(
                "SKIP: pipe {} is {}, not gas. Not sized, not "
                "followed.".format(pipe_id, not_gas))
            _record_non_gas(graph, pipe_id, not_gas, parent_node_id)
            return

    # OtherPipe is not proof of gas: compressed air, condensate and fuel oil
    # read OtherPipe too. A readable System Type name without "gas" stops
    # the walk (n=55). An unreadable name is logged and walked, as before,
    # so a read failure never drops load.
    system_name = revit_helpers.get_piping_system_type_name(pipe)
    if system_name is None:
        graph.log("WARNING: pipe {} System Type name could not be read; "
                  "walked as gas.".format(pipe_id))
    elif not_gas_system_name(system_name):
        graph.log(
            "SKIP: pipe {} is on System Type '{}', not gas. Not sized, not "
            "followed.".format(pipe_id, system_name))
        _record_non_gas(graph, pipe_id, system_name, parent_node_id)
        return

    # Every connected connector that does not lead back to the parent goes
    # forward. A plain pipe has one; a pipe with a tap on it (a Curve
    # connector) has two or more (n=21), and all are followed.
    far_ids = []
    for c in connectors:
        cid = c["connected_element_id"]
        if c["is_connected"] and cid is not None and cid != parent_node_id \
                and cid not in far_ids:
            far_ids.append(cid)

    graph.log(
        "PIPE {}: length={:.2f}ft, diameter={:.3f}in, far_end={}".format(
            pipe_id,
            revit_helpers.get_pipe_length_feet(pipe) or 0.0,
            revit_helpers.get_pipe_diameter_inches(pipe) or 0.0,
            ", ".join(str(i) for i in far_ids) or None
        ))

    # Open-ended pipe  -  far end has no connected element
    if not far_ids:
        graph.log(
            "WARNING: Pipe {} has an unconnected (open) far end.".format(pipe_id))
        graph.disconnected.append(pipe_id)
        edge = NetworkEdge(pipe_id, pipe, parent_node_id, None)
        graph.add_edge(edge)
        return

    far_elements = []
    for far_id in far_ids:
        if far_id in visited:
            far_elements.append((far_id, None))
            continue
        far_element = _get_element(doc, far_id)
        if far_element is None:
            graph.log(
                "WARNING: Could not retrieve far end element {} from pipe {}.".format(
                    far_id, pipe_id))
            graph.disconnected.append(far_id)
        far_elements.append((far_id, far_element))

    # A pipe joined straight to another pipe (a transition Revit removed,
    # n=5) or a pipe with a tap (n=21): the edge ends at a joint node keyed
    # by this pipe's id, and every far element hangs off the joint. Without
    # it, the next pipe's edge started at a pipe id that is not a node, and
    # its load and length were lost.
    single = far_elements[0][1] if len(far_elements) == 1 else None
    if len(far_ids) == 1 and not (single is not None and _is_pipe(single)):
        graph.add_edge(NetworkEdge(pipe_id, pipe, parent_node_id, far_ids[0]))
    else:
        if len(far_ids) > 1:
            graph.tapped_pipes.append(pipe_id)
            graph.log(
                "WARNING: Pipe {} has a tap: {} connections downstream ({}). "
                "Each branch is charged the whole pipe length and the pipe "
                "carries every branch's load (conservative).".format(
                    pipe_id, len(far_ids), ", ".join(str(i) for i in far_ids)))
        joint_id = _add_joint(graph, pipe, pipe_id, far_ids)
        graph.add_edge(NetworkEdge(pipe_id, pipe, parent_node_id, joint_id))

    for far_id, far_element in far_elements:
        if far_element is not None:
            queue.append((far_element, pipe_id))


def _add_joint(graph, pipe, pipe_id, far_ids):
    """Add the joint node a pipe ends at when its far side is another pipe
    or more than one element (n=5, n=21). Keyed by the pipe's own id (nodes
    and edges are separate dicts), so the next pipe, queued with this pipe
    as its parent, starts its edge at a node that exists. It has no element:
    nothing resizes it, it adds no equivalent length and it carries the sum
    of what hangs off it. Returns the joint id."""
    node = NetworkNode(pipe_id, pipe, "joint")
    node.element = None
    node.family_name = "PIPE JOINT"
    node.is_elbow = False
    node.is_transition = False
    node.location_xyz = None
    for c in revit_helpers.get_connectors(pipe):
        if c.get("connected_element_id") == far_ids[0]:
            node.location_xyz = c.get("origin_xyz")
            break
    graph.add_node(node)
    graph.log("JOINT: pipe {} ends at a joint to {}.".format(
        pipe_id, ", ".join(str(i) for i in far_ids)))
    return pipe_id


def transition_length_ft(connectors):
    """Length of a transition (reducer): the straight distance between its
    two connector origins, in feet. None when there are not exactly two
    readable origins. Pure (connector dicts from revit_helpers.get_connectors,
    "origin_xyz" [x, y, z] in decimal feet)."""
    pts = [c.get("origin_xyz") for c in (connectors or [])]
    if len(pts) != 2 or not pts[0] or not pts[1]:
        return None
    try:
        a = [float(v) for v in pts[0]]
        b = [float(v) for v in pts[1]]
    except (TypeError, ValueError):
        return None
    if len(a) != 3 or len(b) != 3:
        return None
    return math.sqrt((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2 +
                     (a[2] - b[2]) ** 2)


def _transition_length(graph, eid, connectors):
    """transition_length_ft for the walk, logged (rule 6). 0.0 when it
    cannot be read: the reducer then adds nothing, as before 2026-12-07."""
    length = transition_length_ft(connectors)
    if length is None:
        graph.log("WARNING: TRANSITION {}: length NOT FOUND (connector "
                  "origins not readable); 0 ft added to the developed "
                  "length.".format(eid))
        return 0.0
    graph.log("TRANSITION {}: {:.3f} ft between its connectors, counted as "
              "pipe in the developed length.".format(eid, float(length)))
    return float(length)


def _process_family_instance(graph, doc, element, parent_node_id, visited, queue):
    """Process a family instance  -  fitting, fixture, or equipment."""
    eid = revit_helpers.eid_int(element.Id)
    family_name = _get_family_name(element)
    # Piping connectors only: an electrical connector on a gas solenoid or
    # Ansul valve made it a "tee" (n=30). They set the node type and are the
    # only connectors walked.
    connectors = revit_helpers.piping_connectors(
        revit_helpers.get_connectors(element), eid)
    connector_count = len(connectors)

    # Determine node type
    if connector_count >= 3:
        node_type = "tee"
    elif connector_count == 1:
        node_type = "fixture"  # confirmed by gas_end_kind below
    else:
        node_type = "fitting"

    node = NetworkNode(eid, element, node_type)
    node.connectors = connectors
    node.connector_count = connector_count

    # --- Check if this is a gas fixture (gas_end_kind, the one rule) ---
    # Instance first, then the Type: a manufacturer family may bind these
    # as Type parameters (n=28). An element carrying GAS_LOAD_MBH is a gas
    # fixture; IS_GAS_FIXTURE is retired (Colin, 2026-12-02).
    gas_load_mbh = revit_helpers.get_instance_or_type_parameter_value(
        element, shared_params.PARAM_GAS_LOAD_MBH)
    fixture_name = revit_helpers.get_instance_or_type_parameter_value(
        element, shared_params.PARAM_FIXTURE_NAME)
    plain = None
    if isinstance(gas_load_mbh, float):
        # A Double with units (HVAC Power) reads in internal units (n=57)
        plain = revit_helpers.parameter_is_plain_number(
            element, shared_params.PARAM_GAS_LOAD_MBH)
    has_param = has_gas_load_param(element, connector_count, gas_load_mbh)
    existing = eid in (graph.existing_appliances or [])
    if has_param and not existing:
        # A meter run also walks existing piping: an existing phase
        # appliance at 0 MBH reads "Existing gas fixture has no load".
        # Wording only; is_new_construction fails closed.
        existing = not revit_helpers.is_new_construction(element, doc)
    kind, error_kind, problem, load = gas_end_kind(
        gas_load_mbh, plain, fixture_name, existing=existing,
        has_load_param=has_param)
    is_gas_fixture = kind != "none"

    if is_gas_fixture:
        node.node_type          = "fixture"
        node.is_gas_fixture     = True
        node.fixture_name       = fixture_name if fixture_name else "UNNAMED"
        node.gas_load_mbh       = load
        node.cumulative_load_mbh = node.gas_load_mbh
        if error_kind is not None:
            _record_data_error(graph, node, error_kind, problem)
        graph.log(
            "FIXTURE {}: name='{}', load={} MBH".format(
                eid, node.fixture_name, node.gas_load_mbh))
    else:
        graph.log(
            "FITTING/TEE {}: family='{}', connectors={}, type={}".format(
                eid, family_name, connector_count, node_type))

    # --- Transition (reducer): its length counts as pipe (2026-12-07) ---
    # The family name test in NetworkNode, or the part type
    # (revit_helpers.is_transition, the rule Size Gas uses). Two piping
    # connectors only: a reducer joins exactly two pipes or fittings.
    if not is_gas_fixture and connector_count == 2:
        if not node.is_transition and revit_helpers.is_transition(element):
            node.is_transition = True
        if node.is_transition:
            node.transition_length_ft = _transition_length(graph, eid, connectors)

    # --- Check if this is a pressure regulating valve ---
    # Auto-detected by family name; whether it is a mid-stream step down is
    # decided after traversal by _classify_midstream_prvs(). One classifier
    # (shared_params.accessory_kind) for the walk, Diagnose and One-Line.
    if (not is_gas_fixture and
            shared_params.accessory_kind(family_name) == "prv"):
        node.is_prv = True
        graph.prv_ids.append(eid)
        graph.log("PRV {}: family='{}'".format(eid, family_name))

    graph.add_node(node)

    # --- Record direct node-to-node connection if parent is also a node ---
    # This happens when a tee connects straight to a fitting with no pipe
    # between them. Without recording this, the load algorithm can't cross
    # the gap because it only walks edges (pipes).
    if parent_node_id in graph.nodes:
        if parent_node_id not in graph.node_children:
            graph.node_children[parent_node_id] = []
        graph.node_children[parent_node_id].append(eid)
        graph.log(
            "DIRECT CONNECTION: node {} -> node {} (no pipe between them)".format(
                parent_node_id, eid))

    # --- A gas appliance is a terminal (Colin, 2026-11-02) ---
    # A water heater also carries CW and HW, a boiler hydronic supply and
    # return, an RTU condensate. Walking those connectors took the run into
    # piping that is not gas, and Size Gas then resized it. The appliance is
    # recorded with its load and the walk ends here.
    if is_gas_fixture:
        for c in connectors:
            next_id = c["connected_element_id"]
            if (c["is_connected"] and next_id is not None
                    and next_id not in visited):
                graph.log(
                    "TERMINAL: appliance {} connector {} ({}) to element {} "
                    "not followed.".format(
                        eid, c.get("connector_index"),
                        c.get("system_type") or "unknown system", next_id))
        return

    # --- Queue all connected elements we haven't visited ---
    for c in connectors:
        if c["is_connected"] and c["connected_element_id"] is not None:
            next_id = c["connected_element_id"]
            not_gas = _not_gas_classification(c)
            if not_gas and next_id not in visited:
                graph.log(
                    "SKIP: element {} connector {} is {}, not gas. Element "
                    "{} not followed.".format(
                        eid, c.get("connector_index"), not_gas, next_id))
                _record_non_gas(graph, next_id, not_gas, eid)
                continue
            if next_id not in visited:
                next_element = _get_element(doc, next_id)
                if next_element is not None:
                    queue.append((next_element, eid))
                else:
                    graph.log(
                        "WARNING: Could not retrieve element {} connected to {}.".format(
                            next_id, eid))
                    graph.disconnected.append(next_id)


# =============================================================================
# CUMULATIVE LOAD CALCULATION
# =============================================================================

def _calculate_cumulative_loads(graph):
    """Calculate cumulative MBH loads at every node and edge.

    Works by summing loads from all fixture descendants at each node.
    Uses a bottom-up traversal from fixtures back toward the meter.
    """
    if graph.origin_id is None:
        return

    # Build adjacency: for each node, which edges connect downstream
    # We use a recursive DFS from the origin
    visited = set()

    def _sum_load(node_id):
        if node_id in visited:
            return 0.0
        visited.add(node_id)

        node = graph.nodes.get(node_id)
        if node is None:
            return 0.0

        # If this is a fixture, its load is its own gas_load_mbh
        if node.is_gas_fixture:
            return node.gas_load_mbh

        # Sum loads from downstream pipe edges
        total = 0.0
        for edge in graph.edges.values():
            if edge.from_node_id == node_id and edge.to_node_id is not None:
                downstream_load = _sum_load(edge.to_node_id)
                edge.cumulative_load_mbh = downstream_load
                total += downstream_load

        # Sum loads from direct node-to-node connections (no pipe between them)
        for child_id in graph.node_children.get(node_id, []):
            total += _sum_load(child_id)

        node.cumulative_load_mbh = total
        return total

    origin_load = _sum_load(graph.origin_id)
    origin_node = graph.nodes.get(graph.origin_id)
    if origin_node:
        origin_node.cumulative_load_mbh = origin_load


# =============================================================================
# LONGEST RUN CALCULATION
# =============================================================================

def _find_longest_run(graph):
    """Find the longest developed length from meter to any fixture.

    Per IFGC A103.1 - this single length is used to size ALL segments
    in Phase 2.

    Developed length for each path (Colin, 2026-11-19) =
        sum of pipe lengths along that path
        + the length of each transition (reducer) the path passes, counted
          as pipe (Colin, 2026-12-07)
        + (number of elbows the path passes x 5 ft)
        + (number of tees the path passes x 3 ft)

    A tee counts whether the run goes straight through it or turns into its
    branch. The length inside each fitting is NOT added; the 5 ft and 3 ft
    equivalents already account for the fittings (replaces the 2026-11-18
    centerline rule). Elbows and tees are counted per path - one only
    contributes to paths that physically pass through it.
    """
    if graph.origin_id is None:
        return

    graph.longest_run = _longest_run_from(graph, graph.origin_id, False)


def counts_as_tee(node, node_id, start_id):
    """True when a path passing node adds the tee equivalent length: a
    fitting with 3 or more connectors that is not a gas appliance, not the
    node the walk starts at and not a PRV."""
    return (node.node_type == "tee" and not node.is_gas_fixture
            and node_id != start_id and not node.is_prv)


def _longest_run_from(graph, start_id, stop_at_prv):
    """Longest developed length from start_id to any terminal, as the dict
    _find_longest_run() has always produced.

    Args:
        start_id:     element ID of the node to walk out from (the meter, or
                      a PRV when sizing the system downstream of it).
        stop_at_prv:  True to treat any MID-STREAM PRV other than start_id as
                      a terminal (the walk ends there, it does not continue
                      through the regulator). False walks straight through
                      every PRV, which is the whole-system length
                      _find_longest_run() reports.
    """
    ELBOW_EQUIV_FT = shared_params.ELBOW_EQUIV_LENGTH_FT
    TEE_EQUIV_FT = shared_params.TEE_EQUIV_LENGTH_FT

    longest = {
        "total_length_feet":        0.0,
        "pipe_length_feet":         0.0,
        # Kept at 0.0 so older readers do not break: the length inside
        # fittings is no longer part of developed length (2026-11-19).
        "fitting_length_feet":      0.0,
        "elbow_count":              0,
        "elbow_equiv_length_feet":  0.0,
        "tee_count":                0,
        "tee_equiv_length_feet":    0.0,
        # Reducer (transition) length on the longest path. Already inside
        # pipe_length_feet and total_length_feet (Colin, 2026-12-07);
        # listed on its own for the reports only.
        "transition_count":         0,
        "transition_length_feet":   0.0,
        "path_element_ids":         [],
        "farthest_fixture_id":      None,
        "farthest_fixture_name":    "",
        # The most actual pipe on ANY path to a terminal, not the pipe of
        # the longest developed path (n=23). The mid-stream PRV test reads
        # this.
        "max_pipe_length_feet":     0.0
    }

    def _dfs(node_id, pipe_length, elbow_count, tee_count, current_path,
             reducer_count=0, reducer_ft=0.0):
        """Walk one path. The length and counts are local to this path."""
        node = graph.nodes.get(node_id)
        if node is None:
            return

        # A reducer adds its own length as pipe (Colin, 2026-12-07): Revit
        # shortened the pipe beside it by that much. No equivalent length.
        t_ft = float(getattr(node, "transition_length_ft", 0.0) or 0.0)
        if getattr(node, "is_transition", False) and t_ft > 0.0:
            pipe_length = pipe_length + t_ft
            reducer_count += 1
            reducer_ft += t_ft

        # An elbow or tee adds its equivalent length to THIS path only
        local_elbow_count = elbow_count
        if node.is_elbow:
            local_elbow_count += 1
        local_tee_count = tee_count
        if counts_as_tee(node, node_id, start_id):
            local_tee_count += 1

        total_length = (pipe_length + (local_elbow_count * ELBOW_EQUIV_FT)
                        + (local_tee_count * TEE_EQUIV_FT))

        ends_at_prv = stop_at_prv and node.is_midstream_prv and node_id != start_id
        if node.is_gas_fixture and not ends_at_prv and node.gas_load_mbh <= 0.0:
            # A 0 MBH (or unreadable load) fixture is a data error: it is a
            # terminal but never sets the developed length (n=11).
            graph.log(
                "SKIP: PATH to fixture '{}' ({}) not a run end: 0 MBH data "
                "error.".format(node.fixture_name, node_id))
            return
        if node.is_gas_fixture or ends_at_prv:
            if pipe_length > longest["max_pipe_length_feet"]:
                longest["max_pipe_length_feet"] = pipe_length
            end_name = node.fixture_name if node.is_gas_fixture else "PRV {}".format(node_id)
            graph.log(
                "PATH to {} '{}': pipe={:.2f}ft, elbows={} ({:.0f}ft), "
                "tees={} ({:.0f}ft), total={:.2f}ft".format(
                    "fixture" if node.is_gas_fixture else "regulator",
                    end_name,
                    pipe_length,
                    local_elbow_count,
                    local_elbow_count * ELBOW_EQUIV_FT,
                    local_tee_count,
                    local_tee_count * TEE_EQUIV_FT,
                    total_length
                ))
            if total_length > longest["total_length_feet"]:
                longest["total_length_feet"]        = total_length
                longest["pipe_length_feet"]         = pipe_length
                longest["fitting_length_feet"]      = 0.0
                longest["elbow_count"]              = local_elbow_count
                longest["elbow_equiv_length_feet"]  = local_elbow_count * ELBOW_EQUIV_FT
                longest["tee_count"]                = local_tee_count
                longest["tee_equiv_length_feet"]    = local_tee_count * TEE_EQUIV_FT
                longest["transition_count"]         = reducer_count
                longest["transition_length_feet"]   = reducer_ft
                longest["path_element_ids"]         = list(current_path)
                longest["farthest_fixture_id"]      = node_id
                longest["farthest_fixture_name"]    = end_name
            return

        for edge in graph.edges.values():
            if edge.from_node_id == node_id and edge.to_node_id is not None:
                _dfs(
                    edge.to_node_id,
                    pipe_length + edge.length_feet,
                    local_elbow_count,
                    local_tee_count,
                    current_path + [edge.element_id, edge.to_node_id],
                    reducer_count, reducer_ft
                )

        # Traverse direct node-to-node connections (no pipe between them)
        for child_id in graph.node_children.get(node_id, []):
            _dfs(child_id, pipe_length, local_elbow_count, local_tee_count,
                 current_path + [child_id], reducer_count, reducer_ft)

    _dfs(start_id, 0.0, 0, 0, [start_id])
    return longest


# =============================================================================
# PRESSURE ZONES (gas regulators)
# =============================================================================

def _classify_midstream_prvs(graph):
    """Decide which PRVs are a mid-stream step down.

    A PRV is mid-stream when the actual pipe length from it to any fixture
    (the most pipe on any branch) is longer than
    shared_params.PRV_MIDSTREAM_MIN_DOWNSTREAM_FT.
    A regulator right at its equipment is that equipment's own and is ignored
    for sizing (it stays in graph.prv_ids for reporting). Pipe length only,
    no elbow equivalents: a regulator a few feet from the equipment with a
    couple of elbows is still "at the equipment".
    """
    graph.midstream_prv_ids = []
    for pid in graph.prv_ids:
        node = graph.nodes.get(pid)
        if node is None:
            continue
        run = _longest_run_from(graph, pid, False)
        # The most pipe on any branch after the regulator, not the pipe of
        # the branch with the longest developed length (n=23): a straight
        # 12 ft branch makes it mid-stream even when a shorter branch with
        # more elbows wins on developed length.
        node.downstream_pipe_ft = run["max_pipe_length_feet"]
        node.is_midstream_prv = (
            node.downstream_pipe_ft > shared_params.PRV_MIDSTREAM_MIN_DOWNSTREAM_FT)
        if node.is_midstream_prv:
            graph.midstream_prv_ids.append(pid)
        graph.log(
            "PRV {}: {:.1f} ft of pipe downstream -> {}".format(
                pid, node.downstream_pipe_ft,
                "MID-STREAM step down" if node.is_midstream_prv
                else "equipment PRV, ignored for sizing"))


def _assign_pressure_zones(graph):
    """Tag every node and edge with its pressure zone and governing run.

    The meter feeds zone 0. Each MID-STREAM PRV starts the next zone for
    everything downstream of it. Every node/edge also gets a run_key: the
    element ID of the meter or PRV whose downstream system it belongs to, so
    a segment can be sized on its own system's longest run. Equipment PRVs
    (see _classify_midstream_prvs) do not start a zone.

    A PRV is itself in the zone it regulates FROM (it is the far end of the
    upstream system), and its outgoing pipes are in the next zone. A
    mid-stream PRV reached while already downstream of another one is
    recorded in graph.nested_prv_ids - only a single step down is supported.

    With no mid-stream PRV in the graph every node and edge stays in zone 0
    with the meter as run_key, so behaviour is unchanged.
    """
    if graph.origin_id is None:
        return

    origin = graph.nodes.get(graph.origin_id)
    if origin is None:
        return
    origin.zone = 0
    origin.run_key = graph.origin_id

    out_edges = {}
    for edge in graph.edges.values():
        out_edges.setdefault(edge.from_node_id, []).append(edge)

    seen = set()
    stack = [graph.origin_id]
    while stack:
        nid = stack.pop()
        if nid in seen:
            continue
        seen.add(nid)
        node = graph.nodes.get(nid)
        if node is None:
            continue

        if node.is_midstream_prv:
            if node.zone >= 1 and nid not in graph.nested_prv_ids:
                graph.nested_prv_ids.append(nid)
            out_zone, out_key = node.zone + 1, nid
        else:
            out_zone, out_key = node.zone, node.run_key

        for edge in out_edges.get(nid, []):
            edge.zone = out_zone
            edge.run_key = out_key
            child = graph.nodes.get(edge.to_node_id)
            if child is not None and child.element_id not in seen:
                child.zone = out_zone
                child.run_key = out_key
                stack.append(child.element_id)

        for child_id in graph.node_children.get(nid, []):
            child = graph.nodes.get(child_id)
            if child is not None and child_id not in seen:
                child.zone = out_zone
                child.run_key = out_key
                stack.append(child_id)


def _find_zone_runs(graph):
    """Longest developed length for the system fed by the meter and by each
    mid-stream PRV, stored in graph.zone_runs keyed by that element's ID.

    The meter's system ends at the farthest fixture OR mid-stream PRV on its
    side of the regulator; each PRV's system runs from the PRV to its
    farthest fixture. Same developed-length rule as _find_longest_run() (pipe
    length plus 5 ft per elbow and 3 ft per tee along the path). Skipped when the graph has no
    mid-stream PRV.
    """
    graph.zone_runs = {}
    if graph.origin_id is None or not graph.midstream_prv_ids:
        return

    for start_id in [graph.origin_id] + list(graph.midstream_prv_ids):
        graph.zone_runs[start_id] = _longest_run_from(graph, start_id, True)


# =============================================================================
# HELPERS
# =============================================================================

def _get_element(doc, element_id_int):
    """Retrieve a Revit element by integer ID. Returns None on failure.
    The id goes through revit_helpers.make_element_id (Revit 2027 refuses
    a plain int)."""
    try:
        return doc.GetElement(revit_helpers.make_element_id(element_id_int))
    except Exception as e:
        revit_helpers._log_entry(
            "ERROR", "_get_element", element_id_int,
            "doc.GetElement({}) failed: {}".format(element_id_int, str(e)))
        return None


def _is_pipe(element):
    """Return True if the element is a Revit pipe."""
    try:
        return element.GetType().Name == "Pipe"
    except Exception:
        return False


def _is_family_instance(element):
    """Return True if the element is a FamilyInstance."""
    try:
        return element.GetType().Name == "FamilyInstance"
    except Exception:
        return False


def _get_family_name(element):
    """Return the family name string, the element class name, or 'Unknown'.

    The family name comes from revit_helpers.get_element_family_name, the one
    reader that avoids the IronPython .Name hazard.
    """
    name = revit_helpers.get_element_family_name(element)
    if name:
        return name
    try:
        return element.GetType().Name
    except Exception:
        return "Unknown"
