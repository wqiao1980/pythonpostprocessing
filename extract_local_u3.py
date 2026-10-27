# -*- coding: utf-8 -*-
"""
extract_local_u3.py
Extract the vertical displacement U3 of the pipeline along KP from an Abaqus
ODB, for the steps or step ranges you give (companion of extract_local_u1.py
and extract_local_u2.py).

Two directions are available (--direction):
  vertical (default)  the global vertical axis (--vertical-axis, default z),
                      positive up, i.e. opposite to the pipe weight. This is
                      the stored global U3 when the vertical axis is z.
  normal              the local axis normal to the pipe in the vertical plane
                      through the pipe axis (axial x lateral), positive
                      upwards. It differs from the vertical by the seabed /
                      pipe slope angle: on a 5 degree slope by about 0.4 %.
The pipe axis is the original mesh, or the deformed shape at the step given
with --aslaid-step. With --relative-to STEP the U3 of that step is subtracted.

Run with Abaqus Python, in the folder that also holds extract_stress_ranges.py,
extract_tension_depth.py and extract_local_u1.py (this script uses them):

    abaqus python extract_local_u3.py --odb model.odb --list
    abaqus python extract_local_u3.py --odb model.odb --step 22 23
    abaqus python extract_local_u3.py --odb model.odb --step 22 23 --aslaid-step 5 --relative-to 5
    abaqus python extract_local_u3.py --odb model.odb --step 22 23 --direction normal
    abaqus python extract_local_u3.py -h          # all options

Output, in the output folder (default pipeline_reports):
    LOCALU3.rpt   U3 along KP (nodes), one column per step
"""
from __future__ import print_function
import argparse
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import extract_stress_ranges as es
import extract_tension_depth as et
import extract_local_u1 as u1

OUT_DIR = "pipeline_reports"


def parse_args(argv):
    ap = argparse.ArgumentParser(description="U3 (vertical) along pipeline KP from an Abaqus ODB.")
    ap.add_argument("--odb", required=True, help="ODB file")
    ap.add_argument("--step-range", nargs="+", type=int, metavar="N",
                    help="step numbers in pairs FIRST LAST (inclusive); several ranges allowed")
    ap.add_argument("--step", nargs="+", metavar="STEP",
                    help="single steps: number in the ODB (see --list) or a unique part "
                         "of the name. Default if no step is given: the last step")
    ap.add_argument("--direction", choices=["vertical", "normal"], default="vertical",
                    help="vertical = global vertical axis, positive up (default); normal = "
                         "local axis normal to the pipe in the vertical plane, positive up")
    ap.add_argument("--vertical-axis", choices=["x", "y", "z"], default="z",
                    help="global vertical axis (default z)")
    ap.add_argument("--relative-to", metavar="STEP",
                    help="subtract the U3 of this step (number or part of the name), e.g. "
                         "the as-laid step")
    ap.add_argument("--aslaid-step", metavar="STEP",
                    help="as-laid step (number or part of the name): for --direction normal "
                         "the pipe axis is taken from the deformed shape at this step. "
                         "Default: the original mesh")
    ap.add_argument("--frame", type=int, default=-1,
                    help="frame used in each step (default -1 = last)")
    ap.add_argument("--elset", help="pipeline element set (default %s)" % es.ELSET)
    ap.add_argument("--instance", help="pipeline instance, if the ODB has more than one")
    ap.add_argument("--kp-start", type=float,
                    help="KP [m] at the start of the first pipeline element (default 0)")
    ap.add_argument("--out-dir", default=OUT_DIR,
                    help="output folder (default %s)" % OUT_DIR)
    ap.add_argument("--list", action="store_true",
                    help="print the steps and whether U is in the ODB, then stop")
    return ap.parse_args(argv)


def u3_directions(nodes, axis_xyz, direction, vertical):
    """{node: unit vector} of the U3 direction, positive up."""
    ez = [0.0, 0.0, 0.0]
    ez[vertical] = 1.0
    if direction == "vertical":
        return dict((n, ez) for n in nodes)
    axial = u1.axial_directions(nodes, axis_xyz)
    out = {}
    for n in nodes:
        t = axial[n]
        # lateral = vertical x tangent (horizontal); normal = tangent x lateral
        lat = [ez[1] * t[2] - ez[2] * t[1], ez[2] * t[0] - ez[0] * t[2], ez[0] * t[1] - ez[1] * t[0]]
        nrm = [t[1] * lat[2] - t[2] * lat[1], t[2] * lat[0] - t[0] * lat[2], t[0] * lat[1] - t[1] * lat[0]]
        length = math.sqrt(sum(c * c for c in nrm))
        if length == 0.0:                       # vertical pipe: fall back to the vertical
            out[n] = ez
            continue
        nrm = [c / length for c in nrm]
        if nrm[vertical] < 0.0:
            nrm = [-c for c in nrm]
        out[n] = nrm
    return out


def read_u3(frame, inst_name, nodes, dirs):
    vec = es.read_nodal_vector(frame, "U", inst_name, set(nodes))
    return dict((n, sum(u[k] * dirs[n][k] for k in range(3))) for n, u in vec.items())


def main():
    args = parse_args(sys.argv[1:])
    if args.elset:
        es.ELSET = args.elset
    if args.instance:
        es.INSTANCE = args.instance
    if args.kp_start is not None:
        es.KP_START = args.kp_start
    vertical = {"x": 0, "y": 1, "z": 2}[args.vertical_axis]
    from odbAccess import openOdb
    odb = openOdb(path=args.odb, readOnly=True)
    try:
        names = list(odb.steps.keys())
        if args.list:
            print("Steps in ODB:")
            for i, name in enumerate(names, 1):
                print("  %2d  %s  (%d frames)" % (i, name, len(odb.steps[name].frames)))
            keys = list(odb.steps[names[-1]].frames[args.frame].fieldOutputs.keys())
            print("  U    %s" % ("available" if "U" in keys else "NOT in the ODB"))
            return
        inst, _region, elems = es.get_region(odb)
        _order, _kp, node_kp, node_xyz = es.build_kp(inst, elems)
        steps = et.requested_steps(odb, args.step_range, args.step) or [names[-1]]
        nodes = sorted(node_kp, key=lambda n: node_kp[n])
        print("%d nodes, KP %.2f to %.2f m" % (len(nodes), node_kp[nodes[0]], node_kp[nodes[-1]]))
        if args.direction == "normal":
            axis_xyz, axis_text = u1.axis_coordinates(odb, args.aslaid_step, args.frame,
                                                      inst.name, nodes, node_xyz)
            print("  U3 normal to the pipe; pipe axis: %s" % axis_text)
            dir_text = ("Local axis normal to the pipe in the vertical plane through the pipe "
                        "axis (%s), positive up." % axis_text)
        else:
            axis_xyz = node_xyz
            dir_text = "Global %s axis (vertical), positive up." % args.vertical_axis.upper()
            if args.aslaid_step:
                print("  note: --aslaid-step only changes the result with --direction normal")
        dirs = u3_directions(nodes, axis_xyz, args.direction, vertical)
        ref, ref_name = None, None
        if args.relative_to:
            ref_name = es.resolve_step(odb, et.step_spec(args.relative_to))
            ref = read_u3(odb.steps[ref_name].frames[args.frame], inst.name, nodes, dirs)
            print("  U3 relative to %s" % ref_name)
        columns = []
        for name in steps:
            frame = odb.steps[name].frames[args.frame]
            if "U" not in frame.fieldOutputs.keys():
                print("  %s: no U output - skipped" % name)
                continue
            data = read_u3(frame, inst.name, nodes, dirs)
            if ref is not None:
                data = dict((n, v - ref[n]) for n, v in data.items() if n in ref)
            columns.append((name, data))
            if data:
                n1 = max(data, key=lambda n: data[n])
                n2 = min(data, key=lambda n: data[n])
                print("  %s: U3 max %.4g at KP %.2f m, min %.4g at KP %.2f m"
                      % (name, data[n1], node_kp[n1], data[n2], node_kp[n2]))
        if not columns:
            raise RuntimeError("No U field output in the requested steps.")
        if not os.path.isdir(args.out_dir):
            os.makedirs(args.out_dir)
        path = os.path.join(args.out_dir, "LOCALU3.rpt")
        es.write_node_table(
            path,
            ["LOCAL U3 along KP at frame %d of each step" % args.frame,
             "ODB: %s" % os.path.abspath(args.odb),
             dir_text,
             "Relative to step: %s (its U3 is subtracted)." % ref_name if ref_name else
             "Total displacement (not relative to another step).",
             "Units: KP in m, U3 in model length units."],
            columns, nodes, node_kp)
        print("  -> %s" % os.path.abspath(path))
    finally:
        odb.close()


if __name__ == "__main__":
    main()
