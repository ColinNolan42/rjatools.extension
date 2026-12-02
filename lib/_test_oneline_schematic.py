# -*- coding: ascii -*-
"""Tests for oneline_schematic.py (One-Line rebuild step 3, 2026-11-18).

Invariants on both bench fixtures (plan section 8):
  (a) the segments on the longest path sum to the longest run (unrounded);
  (b) every pipe id is in exactly one segment;
  (c) MBH never rises away from the meter;
  (d) one size per segment.
G3C expected labels (handoff visual pass items 1, 2, 3) and the Fraser
RTU cascade order on G2 are regression cases. Synthetic snapshots cover a
size change mid run, a bullhead tee, PRVs and isolation valves.

Run:  python -I _test_oneline_schematic.py
"""

import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import oneline_schematic as S   # noqa: E402


def _load(name):
    f = open(os.path.join(HERE, "_fixtures", name))
    try:
        return json.load(f)
    finally:
        f.close()


G3C = _load("oneline_g3c.json")
G2 = _load("oneline_g2.json")


class Invariants(unittest.TestCase):

    def _check(self, snap):
        sch = S.build(snap)
        self.assertEqual(sch["warnings"], [])
        self.assertAlmostEqual(S.trunk_sum_ft(sch), snap["longest_run_ft"],
                               places=2)
        counts = S.eid_counts(sch)
        self.assertEqual(sorted(counts.keys()),
                         sorted(int(k) for k in snap["edges"]))
        self.assertEqual([k for k, v in counts.items() if v != 1], [])
        self.assertEqual(S.mbh_violations(sch), [])
        for seg in sch["segments"].values():
            self.assertLessEqual(len(seg["sizes_seen"]), 1, seg["id"])
        return sch

    def test_g3c(self):
        self._check(G3C)

    def test_g2(self):
        self._check(G2)


class LabelsSumToTotal(unittest.TestCase):
    """Colin 2026-11-20: the longest run's labels showed 1 ft more than the
    notes TOTAL DEVELOPED LENGTH, each segment rounded on its own."""

    def test_g3c_numbers(self):
        # 26.17 + 13.44 + 35.60 + 22.56 + 26.50 = 124.27 -> 124; rounding
        # each gives 26 + 13 + 36 + 23 + 27 = 125. Largest remainder: floors
        # 26 13 35 22 26 = 122, the 2 ft left go to .60 and .56.
        self.assertEqual(
            S.balanced_feet([26.17, 13.44, 35.60, 22.56, 26.50], 124),
            [26, 13, 36, 23, 26])

    def test_one_foot_bump_taken_from_largest(self):
        # review n48: the bump of a 0.2 ft stub to 1 ft used to add a foot
        self.assertEqual(S.balanced_feet([0.2, 10.2], 10), [1, 9])
        self.assertEqual(S.balanced_feet([0.3, 0.3, 10.1], 11), [1, 1, 9])
        for lengths in ([0.2, 10.2], [0.3, 0.3, 10.1], [0.1, 5.4, 7.4, 0.2]):
            import gas_labels
            target = gas_labels.feet(sum(lengths))
            self.assertEqual(sum(S.balanced_feet(lengths, target)), target)

    def test_small_and_tie(self):
        self.assertEqual(S.balanced_feet([0.3, 10.2], 11), [1, 10])
        self.assertEqual(S.balanced_feet([2.5, 2.5], 5), [3, 2])
        self.assertEqual(S.balanced_feet([], 0), [])

    def _label_ft(self, seg):
        return int(seg["label"][0].split(", ")[-1].rstrip("'"))

    def _check(self, snap):
        import gas_labels
        sch = S.build(snap)
        total = gas_labels.feet(snap["longest_run_ft"])
        labels = [self._label_ft(s) for s in S.trunk_segments(sch)]
        self.assertEqual(sum(labels), total, labels)
        for s in S.trunk_segments(sch):
            self.assertLessEqual(abs(self._label_ft(s) - s["length_ft"]), 1.0)

    def test_g3c(self):
        self._check(G3C)

    def test_g2(self):
        self._check(G2)

    def test_g3c_manifold(self):
        self._check(_load("oneline_g3c_manifold.json"))

    # item I (2026-11-20): the target is the notes number,
    # feet(snap["longest_run_ft"]), not the rounded trunk sum
    def test_target_is_the_notes_total(self):
        import copy
        import gas_labels
        snap = copy.deepcopy(G3C)
        trunk = sum(x["length_ft"] for x in S.trunk_segments(S.build(snap)))
        snap["longest_run_ft"] = trunk + 1.4     # notes say a foot more
        sch = S.build(snap)
        labels = [self._label_ft(x) for x in S.trunk_segments(sch)]
        self.assertEqual(sum(labels), gas_labels.feet(snap["longest_run_ft"]))
        self.assertNotEqual(sum(labels), gas_labels.feet(trunk))
        self.assertEqual(sch["warnings"], [])

    def test_tie_in_existing_length_counted_on_both_sides(self):
        import copy
        import gas_labels
        snap = copy.deepcopy(G3C)
        trunk = sum(x["length_ft"] for x in S.trunk_segments(S.build(snap)))
        # apply_existing_conditions adds the existing length to the run the
        # notes print; the existing run is one of the balanced labels
        snap["existing"] = {"size_nominal": "2", "length_ft": 40.4,
                            "load_mbh": 100.0}
        snap["longest_run_ft"] = trunk + 40.4
        sch = S.build(snap)
        labels = [self._label_ft(x) for x in S.trunk_segments(sch)]
        labels.append(sch["existing"]["label_ft"])
        self.assertEqual(sum(labels), gas_labels.feet(snap["longest_run_ft"]))
        self.assertEqual(sch["warnings"], [])

    def test_unreachable_target_warns(self):
        import copy
        snap = copy.deepcopy(G3C)
        n = len(S.trunk_segments(S.build(snap)))
        snap["longest_run_ft"] = float(n - 1)    # every label is at least 1
        sch = S.build(snap)
        self.assertEqual(len(sch["warnings"]), 1)
        self.assertIn("TOTAL DEVELOPED LENGTH", sch["warnings"][0])


class G3CLabels(unittest.TestCase):
    """Handoff visual pass, G3C (402.4(2), heat 840, row 125)."""

    @classmethod
    def setUpClass(cls):
        cls.sch = S.build(G3C)

    def _drop(self, name):
        br = S.terminal_branch(self.sch, name)
        self.assertIsNotNone(br, name)
        segs = [self.sch["segments"][s] for s in br["segments"]]
        self.assertEqual(len(segs), 1, name)
        return segs[0], br

    def test_trunk_labels(self):
        # in order from the meter out, not dict order (G2 2026-11-19)
        # length = pipe + 5 ft per elbow + 3 ft per tee (Colin, 2026-11-19)
        # S1 13.17 + 2x5 + 3 = 26.17; S2 10.44 + 3 = 13.44;
        # S3 22.60 + 2x5 + 3 = 35.60; S5 19.56 + 3 = 22.56;
        # S6 21.50 + 5 = 26.50 (ends at RTU-1, no tee). Sum 124.26.
        trunk = [s["label"][0] for s in S.trunk_segments(self.sch)]
        self.assertEqual(trunk, [
            '3"G, 26\'', '3"G, 13\'', '2"G, 36\'', '1-1/2"G, 23\'',
            '1-1/4"G, 26\''])

    def test_item1_header_spans_are_short(self):
        # kitchen header between taps: 2.58 ft pipe + 3 ft for the tee it
        # arrives at = 5.58, reads 6 ft (2.56 + 3 = 5.56 on the 1-1/2 in.)
        spans = [s for s in self.sch["segments"].values()
                 if s["branch_kind"] == "run" and not s["on_longest"]
                 and s["mbh"] in (755.0, 665.0, 450.0, 330.0)]
        self.assertEqual(len(spans), 4)
        for s in spans:
            self.assertEqual(s["label"][0].split(", ")[1], "6'", s["label"])

    def test_item1_drop_lengths_own_pipes(self):
        seg, _br = self._drop("CB-1")
        self.assertEqual(seg["elbows"], 2)
        self.assertAlmostEqual(seg["pipe_ft"], 5.10 + 7.22 + 1.06, places=1)
        # 13.38 ft pipe + 2 elbows x 5 ft = 23.38, no tee on a drop
        self.assertEqual(seg["label"], ['1"G, 23\'', "100 MBH"])

    def test_item2_drop_sizes(self):
        want = {"OVEN-1": "3/4", "CB-1": "1", "GRIDDLE-1": "1",
                "RANGE-1": "1-1/4", "FRY-2": "1", "FRY-1": "1", "SP-1": "1",
                "WH-1": "1-1/4", "MAU-1": "1-1/2", "RTU-2": "1"}
        for name, size in want.items():
            seg, _br = self._drop(name)
            self.assertEqual(seg["size"], size, name)

    def test_item3_future_last_and_inline(self):
        order = [t["name"] for t in S.terminals_in_order(self.sch)]
        self.assertEqual(order[-1], "FUTURE")
        self.assertEqual(order[-2], "SP-1")
        seg, br = self._drop("FUTURE")
        self.assertEqual(br["kind"], "run")
        self.assertEqual(seg["label"], ['1"G, 6\'', "120 MBH"])
        self.assertTrue(br["end"]["inline"])
        self.assertEqual(br["end"]["kind"], "cap")
        sp, spbr = self._drop("SP-1")
        self.assertEqual(spbr["kind"], "tap")
        # 13.45 ft pipe + 2 elbows x 5 ft = 23.45
        self.assertEqual(sp["label"], ['1"G, 23\'', "90 MBH"])

    def test_kitchen_header_order(self):
        order = [t["name"] for t in S.terminals_in_order(self.sch)]
        k = order.index("OVEN-1")
        self.assertEqual(order[k:], ["OVEN-1", "CB-1", "GRIDDLE-1", "RANGE-1",
                                     "FRY-2", "FRY-1", "SP-1", "FUTURE"])

    def test_header_mbh_sequence(self):
        mbh = []

        def _v(br, _d):
            if br["kind"] == "run" or br["kind"] == "root":
                for sid in br["segments"]:
                    mbh.append(self.sch["segments"][sid]["mbh"])
        S.walk(self.sch["root"], _v)
        for seq in ([915.0, 855.0, 755.0, 665.0, 450.0, 330.0, 210.0, 120.0],):
            i = mbh.index(seq[0])
            self.assertEqual(mbh[i:i + len(seq)], seq)

    def test_rtu1_inline_equipment_with_prv(self):
        _seg, br = self._drop("RTU-1")
        self.assertTrue(br["end"]["inline"])
        self.assertTrue(br["end"]["equipment_prv"])

    def test_every_equipment_shows_prv(self):
        for t in S.terminals_in_order(self.sch):
            self.assertEqual(t["equipment_prv"], t["kind"] == "equipment",
                             t["name"])


class Fraser(unittest.TestCase):
    """G2 RTU cascade: taps along the header, then the run (Colin)."""

    @classmethod
    def setUpClass(cls):
        cls.sch = S.build(G2)

    def test_order(self):
        order = [t["name"] for t in S.terminals_in_order(self.sch)]
        rtus = [n for n in order if n.startswith("RTU")]
        self.assertEqual(rtus, ["RTU-6", "RTU-4", "RTU-3", "RTU-1", "RTU-2",
                                "RTU-5"])

    def test_spine(self):
        spine = [s for s in S.trunk_segments(self.sch)]
        mbh = [s["mbh"] for s in spine]
        for v in (630.0, 505.0, 405.0, 315.0, 190.0, 90.0):
            self.assertIn(v, mbh)
        taps = {}
        for t in ("RTU-6", "RTU-4", "RTU-3", "RTU-1", "RTU-2"):
            br = S.terminal_branch(self.sch, t)
            taps[t] = self.sch["segments"][br["segments"][0]]["label"][0]
        hops = [s["label"][0] for s in spine if s["mbh"] in
                (505.0, 405.0, 315.0, 190.0)]
        for h in hops:
            # 7.82 ft pipe + 3 ft for the tee it arrives at = 10.82
            self.assertEqual(h, '1"G, 11\'')   # K&L stripped from the label
            self.assertNotIn(h, taps.values())

    def test_equipment_prvs_fold_into_terminals(self):
        for t in S.terminals_in_order(self.sch):
            if t["name"].startswith("RTU"):
                self.assertIsNotNone(t["modeled_prv_id"], t["name"])
        for s in self.sch["segments"].values():
            self.assertEqual([v for v in s["valves"] if v["kind"] == "prv"],
                             [], s["id"])

    def test_no_collinear_fork_takes_longest(self):
        # tee 3593357: riser up, AHU-1 one way, ERV-1/AHU-2 the other
        found = []

        def _v(br, _d):
            e = br["end"]
            if e and e["type"] == "junction" and e["node_id"] == 3593357:
                found.append(e)
        S.walk(self.sch["root"], _v)
        j = found[0]
        self.assertEqual(j["run"]["end"]["type"], "junction")   # to ERV/AHU-2
        self.assertEqual(j["taps"][0]["end"]["name"], "AHU-1")


# ---------------------------------------------------------------------------
# synthetic snapshots
# ---------------------------------------------------------------------------

def _snap(nodes, edges, children=None, path=None, run=0.0):
    nd = {}
    for n in nodes:
        d = {"id": n[0], "kind": n[1], "xyz": n[2], "family": "",
             "is_elbow": False, "is_transition": False, "is_prv": False,
             "is_midstream_prv": False, "is_gas_fixture": n[1] == "fixture",
             "load_mbh": 0.0, "name": "", "cum_mbh": 0.0, "connectors": [],
             "phase": None}
        d.update(n[3] if len(n) > 3 else {})
        nd[str(n[0])] = d
    ed = {}
    for e in edges:
        ed[str(e[0])] = {"id": e[0], "from": e[1], "to": e[2],
                         "length_ft": e[3], "size": e[4], "cum_mbh": e[5],
                         "start": nd[str(e[1])]["xyz"],
                         "end": nd[str(e[2])]["xyz"], "phase": None}
    return {"origin_id": nodes[0][0], "nodes": nd, "edges": ed,
            "children": children or {}, "longest_path": path or [],
            "longest_run_ft": run, "elbow_equiv_ft": 5.0, "tee_equiv_ft": 3.0,
            "origin_phase": None}


class Synthetic(unittest.TestCase):

    def test_breakdown_names_the_mid_stream_prv(self):
        # G4 / G5C 2026-12-02: the break at a mid stream PRV read REDUCER
        def run(kw):
            s = _snap([(1, "meter", [0, 0, 0]), (2, "fitting", [10, 0, 0], kw),
                       (3, "fixture", [20, 0, 0],
                        {"name": "RTU-1", "load_mbh": 100.0})],
                      [(10, 1, 2, 9.8, "2", 100.0),
                       (11, 2, 3, 9.7, "1-1/2", 100.0)],
                      path=[1, 10, 2, 11, 3], run=19.5)
            b = S.developed_breakdown(S.build(s), longest_run_ft=19.5)
            return [x["item"] for x in b["segments"]]
        self.assertEqual(run({"is_prv": True, "is_midstream_prv": True}),
                         ['METER TO PRV, 2"G', 'PRV TO RTU-1, 1-1/2"G'])
        self.assertEqual(run({"is_transition": True}),
                         ['METER TO REDUCER, 2"G', 'REDUCER TO RTU-1, 1-1/2"G'])

    def test_regulator_on_the_meter_segment_has_no_label(self):
        # G13-MA (Colin, 2026-12-02): no pipe between the meter and the
        # regulator; the empty Segment drew "0'" and read as a 0 ft pipe
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fitting", [0.5, 0, 0],
                    {"is_prv": True, "is_midstream_prv": True}),
                   (3, "fixture", [20, 0, 0],
                    {"name": "RTU-1", "load_mbh": 400.0})],
                  [(11, 2, 3, 19.5, "1-1/4", 400.0)],
                  children={"1": [2]}, path=[1, 2, 11, 3], run=19.5)
        sch = S.build(s)
        segs = list(sch["segments"].values())
        empty = [x for x in segs if not x["eids"]]
        self.assertEqual(len(empty), 1)
        self.assertEqual(empty[0]["label"], [])
        piped = [x for x in segs if x["eids"]]
        self.assertTrue(piped[0]["label"][0].startswith('1-1/4"G'))
        import oneline_layout as L
        out = L.layout(sch)
        self.assertFalse(L.failed(out["log"]))
        texts = [q["lines"] for q in out["prims"] if q["t"] == "text"]
        self.assertNotIn(["0'", "400 MBH"], texts)

    def test_size_change_mid_run_splits(self):
        # meter 1 -> coupling 2 -> fixture 3; pipe 2" then 1-1/2"
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fitting", [10, 0, 0], {"is_transition": True}),
                   (3, "fixture", [20, 0, 0], {"name": "RTU-1", "load_mbh": 100.0})],
                  [(10, 1, 2, 9.8, "2", 100.0), (11, 2, 3, 9.7, "1-1/2", 100.0)])
        sch = S.build(s)
        segs = [sch["segments"][x] for x in sch["root"]["segments"]]
        self.assertEqual([x["size"] for x in segs], ["2", "1-1/2"])
        # pipe only: a transition adds no length of its own
        self.assertAlmostEqual(segs[0]["length_ft"], 9.8)
        self.assertAlmostEqual(segs[1]["length_ft"], 9.7)

    def test_tee_three_feet_on_the_arriving_segment(self):
        # meter 1 -10 ft-> tee 2 -> L (5 ft) / R (9 ft). The 3 ft sits on the
        # segment that arrives at the tee, so the trunk is 10 + 3 + 9 = 22.
        s = self._bullhead(5, 9)
        s["longest_path"] = [1, 10, 2, 12, 4]
        sch = S.build(s)
        first = sch["segments"][sch["root"]["segments"][0]]
        self.assertEqual((first["tees"], first["elbows"]), (1, 0))
        self.assertAlmostEqual(first["length_ft"], 13.0)
        legs = [sch["segments"][x] for x in
                sch["root"]["end"]["run"]["segments"]]
        self.assertEqual([x["tees"] for x in legs], [0])
        self.assertAlmostEqual(S.trunk_sum_ft(sch), 22.0)
        for seg in sch["segments"].values():
            if seg is not first:
                self.assertEqual(seg["tees"], 0, seg["id"])

    def _tee_trunk(self, branch_longest):
        # meter 1 -10-> tee 2 (kind tee, riser at [10,0,0])
        #   straight: tee 2 -12 ft-> fixture 3
        #   branch:   tee 2 -> elbow 4 -> fixture 5 (6 + 8 ft)
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "tee", [10, 0, 0]),
                   (3, "fixture", [22, 0, 0], {"name": "S", "load_mbh": 50.0}),
                   (4, "fitting", [10, 6, 0], {"is_elbow": True}),
                   (5, "fixture", [18, 6, 0], {"name": "B", "load_mbh": 50.0})],
                  [(10, 1, 2, 10.0, "1", 100.0),
                   (11, 2, 3, 12.0 if not branch_longest else 2.0, "3/4", 50.0),
                   (12, 2, 4, 6.0, "3/4", 50.0),
                   (13, 4, 5, 8.0, "3/4", 50.0)])
        s["longest_path"] = ([1, 10, 2, 12, 4, 13, 5] if branch_longest
                             else [1, 10, 2, 11, 3])
        return s

    def test_trunk_sums_through_a_tee_straight_on(self):
        # 10 + 12 ft pipe + 3 ft tee = 25
        sch = S.build(self._tee_trunk(False))
        self.assertAlmostEqual(S.trunk_sum_ft(sch), 25.0)

    def test_trunk_sums_through_a_tee_into_the_branch(self):
        # 10 + 6 + 8 ft pipe + 5 ft elbow + 3 ft tee = 32
        sch = S.build(self._tee_trunk(True))
        self.assertAlmostEqual(S.trunk_sum_ft(sch), 32.0)
        trunk = S.trunk_segments(sch)
        self.assertEqual(sum(x["tees"] for x in trunk), 1)
        self.assertEqual(sum(x["elbows"] for x in trunk), 1)

    def test_trunk_matches_pipe_graph_longest_run(self):
        # The same tee graph the PRV zone tests use, run through the real
        # snapshot: 50 + 30 + 20 ft of pipe + 3 ft for tee 2 = 103.
        import oneline_snapshot
        from _test_prv_zones import _build as build_graph
        g = build_graph(with_prv=True, prv_to_fixture_ft=20.0)
        snap = oneline_snapshot.snapshot(g, None, "402.4(2)")
        self.assertAlmostEqual(snap["longest_run_ft"], 103.0)
        sch = S.build(snap)
        self.assertAlmostEqual(S.trunk_sum_ft(sch), snap["longest_run_ft"])

    def _bullhead(self, left_len, right_len):
        # meter 1 -> tee 2 (riser) -> left fixture 3 / right fixture 4
        return _snap([(1, "meter", [0, 0, 0]),
                      (2, "tee", [0, 0, 10]),
                      (3, "fixture", [-left_len, 0, 10], {"name": "L", "load_mbh": 50.0}),
                      (4, "fixture", [right_len, 0, 10], {"name": "R", "load_mbh": 50.0})],
                     [(10, 1, 2, 10.0, "1", 100.0),
                      (11, 2, 3, float(left_len), "3/4", 50.0),
                      (12, 2, 4, float(right_len), "3/4", 50.0)])

    def test_bullhead_longest_leg_is_run(self):
        sch = S.build(self._bullhead(5, 9))
        order = [t["name"] for t in S.terminals_in_order(sch)]
        self.assertEqual(order, ["L", "R"])
        sch = S.build(self._bullhead(9, 5))
        order = [t["name"] for t in S.terminals_in_order(sch)]
        self.assertEqual(order, ["R", "L"])

    def test_midstream_prv_stays_on_segment(self):
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fitting", [10, 0, 0], {"is_prv": True,
                                               "is_midstream_prv": True,
                                               "family": "RJA - Pressure Regulating Valve"}),
                   (3, "fixture", [40, 0, 0], {"name": "RTU-1", "load_mbh": 100.0})],
                  [(10, 1, 2, 10.0, "1", 100.0), (11, 2, 3, 30.0, "1", 100.0)])
        sch = S.build(s)
        # the mid stream PRV is the zone boundary: the run splits there
        # and the PRV starts the downstream Segment, even at the same size,
        # so it is drawn between the two labels (G4, Colin 2026-12-02)
        segs = [sch["segments"][i] for i in sch["root"]["segments"]]
        self.assertEqual([[v["kind"] for v in g["valves"]] for g in segs],
                         [[], ["prv"]])
        self.assertEqual(segs[1]["start_node"], 2)
        self.assertIsNone(sch["root"]["end"]["modeled_prv_id"])

    def test_isolation_valve_recorded(self):
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fitting", [10, 0, 0], {"family": "RJA - Ball Valve - Gas"}),
                   (3, "fixture", [20, 0, 0], {"name": "WH-1", "load_mbh": 100.0})],
                  [(10, 1, 2, 10.0, "1", 100.0), (11, 2, 3, 10.0, "1", 100.0)])
        sch = S.build(s)
        seg = sch["segments"][sch["root"]["segments"][0]]
        self.assertEqual(seg["valves"], [{"kind": "iso", "node_id": 2,
                                          "midstream": False}])

    def test_ansul_valve_recorded(self):
        # Colin 2026-11-19: the hood's Ansul gas shutoff, interlocked with
        # the fire suppression, ahead of the cookline
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fitting", [10, 0, 0],
                    {"family": "RJA - Gas Shutoff Valve (Ansul)"}),
                   (3, "fixture", [20, 0, 0], {"name": "FRY-1", "load_mbh": 100.0})],
                  [(10, 1, 2, 10.0, "1", 100.0), (11, 2, 3, 10.0, "1", 100.0)])
        sch = S.build(s)
        seg = sch["segments"][sch["root"]["segments"][0]]
        self.assertEqual([v["kind"] for v in seg["valves"]], ["ansul"])

    # --- review n16: existing = not the project's last phase ----------------
    def _phased(self):
        s = _snap([(1, "meter", [0, 0, 0], {"phase": "Existing"}),
                   (2, "fixture", [20, 0, 0], {"name": "RTU-1", "load_mbh": 100.0})],
                  [(10, 1, 2, 20.0, "1", 100.0)])
        s["origin_phase"] = "Existing"
        s["edges"]["10"]["phase"] = "New Construction"
        return s

    def test_existing_meter_new_pipe_is_new(self):
        s = self._phased()
        s["edges"]["10"]["is_new"] = True
        seg = S.build(s)["segments"]["S1"]
        self.assertFalse(seg["is_existing"])
        self.assertFalse(seg["label"][0].startswith("(E)"))

    def test_existing_phase_pipe_is_existing(self):
        s = self._phased()
        s["edges"]["10"]["is_new"] = False
        s["origin_phase"] = "New Construction"     # meter phase is ignored
        seg = S.build(s)["segments"]["S1"]
        self.assertTrue(seg["is_existing"])
        self.assertTrue(seg["label"][0].startswith("(E) "))

    # --- review n2: label shows Size Gas's name when the diameter matches ---
    def test_csst_label_uses_required_name(self):
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fixture", [20, 0, 0], {"name": "WH-1", "load_mbh": 50.0})],
                  [(10, 1, 2, 20.0, "EHD-23", 50.0)])
        e = s["edges"]["10"]
        e["required_size"], e["diameter_in"] = "EHD-25", 0.75
        self.assertEqual(S.build(s)["segments"]["S1"]["size"], "EHD-25")
        e["is_new"] = False                         # existing: as modeled
        self.assertEqual(S.build(s)["segments"]["S1"]["size"], "EHD-23")

    # --- review n47: an elbow straight into a tee sets the incoming way -----
    def test_elbow_into_tee_run_direction(self):
        # pipe north 20 ft into elbow 3, which turns east into tee 4 0.3 ft
        # away; the true run is east (fixture 5), the branch north (6)
        s = _snap([(1, "meter", [0, -20, 0]),
                   (3, "fitting", [0, 0, 0], {"is_elbow": True}),
                   (4, "tee", [0.3, 0, 0]),
                   (5, "fixture", [10.3, 0, 0], {"name": "RUN", "load_mbh": 50.0}),
                   (6, "fixture", [0.3, 4, 0], {"name": "BR", "load_mbh": 50.0})],
                  [(10, 1, 3, 20.0, "1", 100.0),
                   (11, 4, 5, 10.0, "3/4", 50.0), (12, 4, 6, 4.0, "3/4", 50.0)],
                  children={"3": [4]})
        sch = S.build(s)
        j = sch["root"]["end"]
        self.assertEqual(j["type"], "junction")
        self.assertEqual(j["run"]["end"]["name"], "RUN")
        self.assertEqual([t["end"]["name"] for t in j["taps"]], ["BR"])

    # --- pipe_graph joints (2026-11-20): no element, maybe no location ---
    def test_joint_mid_run_passes_through(self):
        s = _snap([(1, "meter", [0, 0, 0]), (10, "joint", None),
                   (3, "fixture", [30, 0, 0], {"name": "RTU-1", "load_mbh": 90.0})],
                  [(10, 1, 10, 12.0, "1", 90.0), (11, 10, 3, 18.0, "1", 90.0)])
        s["longest_path"] = [1, 10, 10, 11, 3]
        sch = S.build(s)
        self.assertEqual(sch["warnings"], [])
        segs = [sch["segments"][x] for x in sch["root"]["segments"]]
        self.assertEqual(len(segs), 1)
        self.assertEqual(segs[0]["eids"], [10, 11])
        self.assertAlmostEqual(segs[0]["length_ft"], 30.0)   # no equivalent
        self.assertEqual(sch["root"]["end"]["name"], "RTU-1")

    def test_tapped_joint_without_location_is_a_junction(self):
        s = _snap([(1, "meter", [0, 0, 0]), (10, "joint", None),
                   (3, "fixture", [30, 0, 0], {"name": "A", "load_mbh": 50.0}),
                   (4, "fixture", [12, 9, 0], {"name": "B", "load_mbh": 40.0})],
                  [(10, 1, 10, 12.0, "1", 90.0), (11, 10, 3, 18.0, "1", 50.0),
                   (12, 10, 4, 9.0, "3/4", 40.0)])
        sch = S.build(s)
        j = sch["root"]["end"]
        self.assertEqual(j["type"], "junction")
        self.assertEqual(j["run"]["end"]["name"], "A")       # longest leg
        self.assertEqual(sch["segments"][sch["root"]["segments"][0]]["tees"], 0)

    def test_unnamed_zero_cap_label(self):
        s = _snap([(1, "meter", [0, 0, 0]), (2, "fixture", [10, 0, 0])],
                  [(10, 1, 2, 10.0, "1", 0.0)])
        end = S.build(s)["root"]["end"]
        self.assertEqual(end["kind"], "cap")
        self.assertEqual(end["label"], ["FUTURE", "0 MBH"])   # Colin 2026-11-20
        self.assertFalse(end["equipment_prv"])


class DevelopedBreakdown(unittest.TestCase):
    """The Developed Length Breakdown rows (Colin, 2026-11-20): segment pipe
    lengths, total pipe, elbows x 5, tees x 3, developed length; every figure
    adds exactly and the whole feet agree with the notes block."""

    def _bd(self, snap):
        sch = S.build(snap)
        return sch, S.developed_breakdown(sch, snap["longest_run_ft"])

    def _check_sums(self, bd, snap):
        import gas_labels
        pipe10 = sum(s["tenths"] for s in bd["segments"])
        self.assertEqual(pipe10, int(round(bd["total_pipe_ft"] * 10)))
        dev10 = pipe10 + int(round((bd["elbow_ft"] + bd["tee_ft"]) * 10))
        self.assertEqual(dev10, int(round(bd["developed_ft"] * 10)))
        self.assertEqual(bd["elbow_ft"], bd["elbows"] * 5.0)
        self.assertEqual(bd["tee_ft"], bd["tees"] * 3.0)
        self.assertEqual(bd["developed_whole"],
                         gas_labels.feet(snap["longest_run_ft"]))
        self.assertFalse(bd["mismatch"])

    def test_bench_fixtures_add_exactly(self):
        for snap in (G3C, G2):
            sch, bd = self._bd(snap)
            self._check_sums(bd, snap)
            # one row per trunk segment, in order from the meter
            self.assertEqual(len(bd["segments"]), len(S.trunk_segments(sch)))
            self.assertTrue(bd["segments"][0]["item"].startswith("METER TO "))

    def test_g3c_numbers(self):
        sch, bd = self._bd(G3C)
        self.assertEqual(bd["elbows"], 5)
        self.assertEqual(bd["tees"], 4)
        self.assertEqual(bd["farthest"], "RTU-1")
        self.assertEqual(bd["developed_whole"], 124)
        self.assertEqual([r["length"] for r in bd["summary"]],
                         ["87.3'", "25.0'", "12.0'", "124.3' (124')"])
        self.assertEqual([r["qty"] for r in bd["summary"]],
                         ["", "5", "4", ""])
        self.assertEqual([r["each"] for r in bd["summary"]],
                         ["", "5'", "3'", ""])

    def test_rows_are_named_from_and_to_with_size(self):
        sch, bd = self._bd(G3C)
        items = [s["item"] for s in bd["segments"]]
        self.assertEqual(items[0], 'METER TO TEE 1, 3"G')
        self.assertEqual(items[1], 'TEE 1 TO TEE 2, 3"G')
        self.assertEqual(items[-1], 'TEE 4 TO RTU-1, 1-1/4"G')

    def test_rounding_holds_the_tenth_below_when_notes_block_reads_lower(self):
        # one pipe of 124.46 ft: plain tenths read 124.5, the notes block
        # (gas_labels.feet) reads 124, so the table shows 124.4
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fixture", [124, 0, 0], {"name": "RTU-1",
                                                "load_mbh": 100.0})],
                  [(10, 1, 2, 124.46, "1", 100.0)], run=124.46)
        s["longest_path"] = [1, 10, 2]
        sch, bd = self._bd(s)
        self.assertEqual(bd["summary"][-1]["length"], "124.4' (124')")
        self.assertEqual(bd["segments"][0]["pipe_text"], "124.4'")
        self._check_sums(bd, s)

    def test_rounding_without_hold_back(self):
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fixture", [124, 0, 0], {"name": "RTU-1",
                                                "load_mbh": 100.0})],
                  [(10, 1, 2, 124.54, "1", 100.0)], run=124.54)
        s["longest_path"] = [1, 10, 2]
        sch, bd = self._bd(s)
        self.assertEqual(bd["summary"][-1]["length"], "124.5' (125')")
        self._check_sums(bd, s)

    def test_tie_in_has_its_own_existing_row(self):
        s = _snap([(1, "meter", [0, 0, 0]),
                   (2, "fixture", [20, 0, 0], {"name": "RTU-1",
                                              "load_mbh": 100.0})],
                  [(10, 1, 2, 19.7, "1", 100.0)], run=49.7)
        s["longest_path"] = [1, 10, 2]
        s["existing"] = {"size_nominal": "2", "length_ft": 30.0,
                         "load_mbh": 400.0}
        sch, bd = self._bd(s)
        first = bd["segments"][0]
        self.assertEqual(first["item"],
                         'METER TO NEW CONNECTION, EXISTING, 2"G')
        self.assertEqual(first["pipe_text"], "30.0'")
        self.assertEqual(bd["segments"][1]["item"],
                         'NEW CONNECTION TO RTU-1, 1"G')
        self.assertEqual(bd["summary"][0]["length"], "49.7'")
        self._check_sums(bd, s)

    def test_zero_length_stays_zero_and_ties_go_to_the_earlier(self):
        self.assertEqual(S._tenths_split([0.0, 5.0], 50), [0, 50])
        # 0.05 + 0.05 + 0.05 = 0.15 -> 2 tenths: earlier two take the extra
        self.assertEqual(S._tenths_split([0.05, 0.05, 0.05], 2), [1, 1, 0])
        self.assertEqual(sum(S._tenths_split([1.26, 2.26, 3.28], 68)), 68)

    def test_table_rows_and_no_dashes(self):
        sch, bd = self._bd(G3C)
        headers, rows = S.breakdown_table(bd)
        self.assertEqual(headers, ["ITEM", "QTY", "EQUIV EACH", "LENGTH"])
        self.assertEqual(len(rows), len(bd["segments"]) + 4)
        self.assertEqual(rows[-1][0], "DEVELOPED LENGTH")
        for row in rows:
            for cell in row:
                self.assertNotIn(" - ", cell)
                self.assertNotIn(chr(0x2014), cell)

    def test_mismatch_is_flagged(self):
        sch = S.build(G3C)
        bd = S.developed_breakdown(sch, G3C["longest_run_ft"] + 3.0)
        self.assertTrue(bd["mismatch"])


if __name__ == "__main__":
    unittest.main()
