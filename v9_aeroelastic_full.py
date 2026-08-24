# ============================================================
# v9_aeroelastic_full.py
#
# Complete aeroelastic convergence loop in a single script -- no
# subprocess calls to separate files. Each iteration runs, in-process:
#   1. Geometry -> VSPAERO -> FEA structure/mesh -> Load transfer
#   2. CalculiX solve (with automatic bad-element cleanup + retry)
#   3. Read .frd displacements -> compute new deflected wing shape
#   4. Update Wing_Data with the new shape (under-relaxed) for the
#      next iteration
# Repeats until tip deflection stops changing meaningfully, or a
# maximum iteration count is reached.
# ============================================================

import os
import re
import glob
import math
import subprocess
import shutil
import json
import pandas as pd
import openpyxl
from openpyxl.styles import Font
import openvsp as vsp

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "Wing_Data_1.xlsx")
DEFLECTION_CSV = os.path.join(BASE_DIR, "deflected_station_results.csv")
ARCHIVE_DIR = os.path.join(BASE_DIR, "run_archive")
os.makedirs(ARCHIVE_DIR, exist_ok=True)

_run_counter = {"n": 0}  # mutable counter shared across calls, survives the whole sweep
_geom_counter = {"n": 0}  # separate counter for archived geometry files, one per iteration

# PERSISTENT COUNTER FILE: the in-memory counters above only survive as long
# as ONE Python process is running. If that process crashes and the outer
# retry loop launches a FRESH process, the counters silently reset to 0,
# causing new files to overwrite earlier ones under the same names (a real
# bug found and confirmed today: a repeat needing multiple internal retries
# had its geometry files overwritten each time it restarted). Persisting the
# counters to a small file on disk, read on startup and saved after every
# increment, fixes this for good -- numbering survives across restarts.
_COUNTER_FILE = os.path.join(BASE_DIR, "_archive_counters.json")


def _load_counters():
    if os.path.exists(_COUNTER_FILE):
        with open(_COUNTER_FILE) as f:
            data = json.load(f)
        _run_counter["n"] = data.get("run", 0)
        _geom_counter["n"] = data.get("geom", 0)


def _save_counters():
    with open(_COUNTER_FILE, "w") as f:
        json.dump({"run": _run_counter["n"], "geom": _geom_counter["n"]}, f)


_load_counters()  # restore counters immediately on import, before any archiving happens

_last_aero = {"CLtot": None, "CDtot": None}  # captured fresh each iteration in Section 7
cl_history = []  # CLtot per iteration, populated by run_convergence_loop
cd_history = []  # CDtot per iteration, populated by run_convergence_loop

MAX_ITERATIONS = 5
CONVERGENCE_TOL_M = 0.02  # stop when tip zLE changes by less than this between iterations
RELAXATION_FACTOR = 0.5   # only apply this fraction of each iteration's computed
                           # change, to stabilize the loop against overshoot/runaway


# ============================================================
# STAGE 1: GEOMETRY + VSPAERO + FEA STRUCTURE/MESH + LOAD TRANSFER
# (originally v5_full_pipeline.py, Sections 0-9)
# ============================================================

def run_geometry_aero_structure_loads():
    # ============================================================
    # SECTION 1: FILE PATHS
    # ============================================================

    GEOMETRY_OUTPUT_FILE = os.path.join(BASE_DIR, "SIMPLE_WING_GEOMETRY.vsp3")

    AIRFOIL_DIR = os.path.join(BASE_DIR, "Airfoils")
    TEMP_AIRFOIL_DIR = os.path.join(BASE_DIR, "_airfoil_tmp")

    AIRFOIL_FILES = [
        "uCRM-9_wr0_profile.dat",  "uCRM-9_wr10_profile.dat", "uCRM-9_wr15_profile.dat",
        "uCRM-9_wr20_profile.dat", "uCRM-9_wr25_profile.dat", "uCRM-9_wr30_profile.dat",
        "uCRM-9_wr35_profile.dat", "uCRM-9_wr37_profile.dat", "uCRM-9_wr40_profile.dat",
        "uCRM-9_wr45_profile.dat", "uCRM-9_wr50_profile.dat", "uCRM-9_wr55_profile.dat",
        "uCRM-9_wr60_profile.dat", "uCRM-9_wr65_profile.dat", "uCRM-9_wr70_profile.dat",
        "uCRM-9_wr75_profile.dat", "uCRM-9_wr80_profile.dat", "uCRM-9_wr85_profile.dat",
        "uCRM-9_wr90_profile.dat", "uCRM-9_wr95_profile.dat", "uCRM-9_wr100_profile.dat"
    ]


    # ============================================================
    # SECTION 2: LOAD WING DATA FROM EXCEL
    # ============================================================

    df = pd.read_excel(EXCEL_FILE, sheet_name="Wing_Data")
    stations = len(df)          # 21

    print("=" * 70)
    print("SIMPLE WING WORKFLOW")
    print("=" * 70)
    print(f"Stations loaded from Excel: {stations}")

    # ============================================================
    # SNAPSHOT: save this iteration's exact starting geometry as a NEW
    # SHEET in the same Excel file, so the full iteration history lives
    # in one place -- not just external files. This is the shape data
    # THIS iteration is about to build and analyze (i.e. the result of
    # the PREVIOUS iteration's deflection, or the original undeflected
    # shape if this is iteration 1).
    # ============================================================

    _geom_counter["n"] += 1
    _save_counters()
    this_iter_num = _geom_counter["n"]
    snapshot_sheet_name = f"Wing_Data_iter{this_iter_num:03d}"

    try:
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl", mode="a",
                             if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name=snapshot_sheet_name, index=False)
        print(f"Snapshot saved: sheet '{snapshot_sheet_name}' "
              f"(this iteration's starting geometry)")
    except Exception as e:
        print(f"WARNING: could not save Wing_Data snapshot sheet ({e}) -- "
              "continuing without it, this does not affect the analysis itself.")


    # ============================================================
    # SECTION 3: GEOMETRY - CREATE WING SECTIONS
    # ============================================================

    vsp.ClearVSPModel()

    wing_id = vsp.AddGeom("WING")
    vsp.SetGeomName(wing_id, "Simple_Wing")

    # Default wing has 2 XSecs; add enough to reach 21 total
    for i in range(stations - 2):
        vsp.InsertXSec(wing_id, 1, vsp.XS_FOUR_SERIES)

    vsp.Update()

    xsec_surf = vsp.GetXSecSurf(wing_id, 0)
    print("\nNumber of XSecs:", vsp.GetNumXSec(xsec_surf))


    # ============================================================
    # SECTION 4: GEOMETRY - LOAD REAL CRM AIRFOILS
    # (replaces the XS_FOUR_SERIES placeholder shape)
    # ============================================================

    print("\nConverting all XSecs to File Airfoils...")
    for i in range(vsp.GetNumXSec(xsec_surf)):
        vsp.ChangeXSecShape(xsec_surf, i, vsp.XS_FILE_AIRFOIL)
    vsp.Update()

    print("Loading CRM airfoils...")
    os.makedirs(TEMP_AIRFOIL_DIR, exist_ok=True)

    for i in range(vsp.GetNumXSec(xsec_surf)):
        xsec = vsp.GetXSec(xsec_surf, i)

        src_path = os.path.join(AIRFOIL_DIR, AIRFOIL_FILES[i])

        # The raw uCRM files have no title line, so VSP's Selig reader swallows
        # the first coordinate line as the airfoil name instead of data.
        # Prepend a real header line to a temp copy before loading.
        station_name = AIRFOIL_FILES[i].replace("_profile.dat", "")
        tmp_path = os.path.join(TEMP_AIRFOIL_DIR, AIRFOIL_FILES[i])
        with open(src_path, "r") as src, open(tmp_path, "w") as dst:
            dst.write(station_name + "\n")
            dst.write(src.read())

        vsp.ReadFileAirfoil(xsec, tmp_path)
        print("  Loaded", AIRFOIL_FILES[i])

    vsp.Update()
    print("Airfoils loaded.")


    # ============================================================
    # SECTION 5: GEOMETRY - APPLY SPAN/CHORD/SWEEP/TWIST/DIHEDRAL
    # ============================================================

    print("\nApplying geometry to all sections...\n")

    for i in range(1, stations):        # covers all 20 sections (1..20)

        sec = "XSec_" + str(i)

        # driver group must be set before Span/Root_Chord/Tip_Chord will actually drive geometry
        vsp.SetDriverGroup(
            wing_id, i,
            vsp.SPAN_WSECT_DRIVER,
            vsp.ROOTC_WSECT_DRIVER,
            vsp.TIPC_WSECT_DRIVER
        )

        span = float(df.loc[i, "Span (m)"])
        root_chord = float(df.loc[i - 1, "Chord (m)"])
        tip_chord = float(df.loc[i, "Chord (m)"])
        sweep = float(df.loc[i, "Sweep (deg)"])
        twist = float(df.loc[i, "Twist (deg)"])
        dihedral = float(df.loc[i, "Dihedral (deg)"])

        vsp.SetParmVal(wing_id, "Span", sec, span)
        vsp.SetParmVal(wing_id, "Root_Chord", sec, root_chord)
        vsp.SetParmVal(wing_id, "Tip_Chord", sec, tip_chord)

        vsp.SetParmVal(wing_id, "Sweep", sec, sweep)
        vsp.SetParmVal(wing_id, "Sweep_Location", sec, 0.25)

        vsp.SetParmVal(wing_id, "Twist", sec, twist)
        vsp.SetParmVal(wing_id, "Twist_Location", sec, 0.25)

        vsp.SetParmVal(wing_id, "Dihedral", sec, dihedral)

        vsp.Update()

        print("Station", i, "done | Span=%.3f Root=%.3f Tip=%.3f Sweep=%.2f Twist=%.2f Dihedral=%.2f"
              % (span, root_chord, tip_chord, sweep, twist, dihedral))

    # Root section (XSec_0) has its own Twist parm the loop above never touches
    vsp.SetParmVal(wing_id, "Twist", "XSec_0", float(df.loc[0, "Twist (deg)"]))
    vsp.SetParmVal(wing_id, "Twist_Location", "XSec_0", 0.25)
    vsp.Update()
    print("\nRoot Twist (XSec_0) = %.4f deg" % df.loc[0, "Twist (deg)"])


    # ============================================================
    # SECTION 6: GEOMETRY - SAVE
    # ============================================================

    vsp.WriteVSPFile(GEOMETRY_OUTPUT_FILE, vsp.SET_ALL)
    print("\nGeometry saved:", GEOMETRY_OUTPUT_FILE)

    # ARCHIVE: save a uniquely-named copy so each iteration's starting
    # shape survives, instead of being overwritten by the next iteration.
    # This is the geometry the wing HAD AT THE START of this iteration --
    # i.e. this file for "iteration 3" shows the bent shape that resulted
    # from iteration 2's deflection, which is what this iteration's
    # analysis actually ran on. Uses this_iter_num from Section 2, so this
    # file and the matching Wing_Data_iterNNN Excel sheet share one number.
    archived_geom = os.path.join(ARCHIVE_DIR, f"geometry_iter{this_iter_num:03d}.vsp3")
    shutil.copy(GEOMETRY_OUTPUT_FILE, archived_geom)
    print(f"Archived geometry: {archived_geom}")
    print("(Open this directly in the OpenVSP GUI to see the true bent shape "
          "for this iteration -- no scale/exaggeration commands needed.)")


    # ============================================================
    # SECTION 7: AERODYNAMIC ANALYSIS (VSPAERO) - single-point solve
    # ============================================================
    # NOTE: Alpha is already the pre-solved trim value (AlphaStart in the
    # Excel sheet = 3.3038 deg, previously found via a 2-point trim search
    # to give CLtot~0.5 for this wing-alone model). Running single-point
    # here instead of re-searching every time -- faster, and validated.

    flight = pd.read_excel(EXCEL_FILE, sheet_name="Flight_Condition")
    fc = dict(zip(flight["Parameter"], flight["Value"]))  # lookup by Parameter name

    print("\n" + "=" * 70)
    print("VSPAERO PANEL-METHOD ANALYSIS")
    print("=" * 70)
    print(f"Alpha = {fc['AlphaStart']} deg | Mach = {fc['MachStart']} (pre-solved trim condition)")

    # --- Step 1: compute the paneled geometry ---
    analysis_name = "VSPAEROComputeGeometry"
    vsp.SetAnalysisInputDefaults(analysis_name)
    vsp.SetIntAnalysisInput(analysis_name, "GeomSet", [int(fc["GeomSet"])], 0)
    vsp.SetIntAnalysisInput(analysis_name, "ThinGeomSet", [int(fc["ThinGeomSet"])], 0)
    vsp.SetIntAnalysisInput(analysis_name, "Symmetry", [int(fc["Symmetry"])], 0)
    vsp.Update()
    vsp.ExecAnalysis(analysis_name)
    print("Paneled geometry computed.")

    # --- Step 2: run the single-point sweep ---
    analysis_name = "VSPAEROSweep"
    vsp.SetAnalysisInputDefaults(analysis_name)

    vsp.SetDoubleAnalysisInput(analysis_name, "AlphaStart", [fc["AlphaStart"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "AlphaEnd", [fc["AlphaEnd"]], 0)
    vsp.SetIntAnalysisInput(analysis_name, "AlphaNpts", [int(fc["AlphaNpts"])], 0)

    vsp.SetDoubleAnalysisInput(analysis_name, "MachStart", [fc["MachStart"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "MachEnd", [fc["MachEnd"]], 0)
    vsp.SetIntAnalysisInput(analysis_name, "MachNpts", [int(fc["MachNpts"])], 0)

    vsp.SetDoubleAnalysisInput(analysis_name, "BetaStart", [fc["BetaStart"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "BetaEnd", [fc["BetaEnd"]], 0)
    vsp.SetIntAnalysisInput(analysis_name, "BetaNpts", [int(fc["BetaNpts"])], 0)

    vsp.SetDoubleAnalysisInput(analysis_name, "ReCref", [fc["ReCref"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "Vinf", [fc["Vinf"]], 0)
    vsp.SetIntAnalysisInput(analysis_name, "StallModel", [int(fc["StallModel"])], 0)
    vsp.SetIntAnalysisInput(analysis_name, "NumWakeNodes", [int(fc["NumWakeNodes"])], 0)

    # WORKAROUND for a confirmed, reproducible VSPAERO crash (Windows
    # STATUS_STACK_BUFFER_OVERRUN, 0xC0000409, in ucrtbase.dll -- a genuine
    # stack buffer overflow bug inside VSPAERO's own compiled code, not
    # something fixable from our script). Crash occurs consistently right
    # when entering wake iteration 5 (the default WakeNumIter). VSPAERO's
    # own user community confirms a simple wing is typically converged
    # well before this point (2-3 iterations). Capping at 4 avoids the
    # buggy iteration while keeping solid accuracy margin.
    vsp.SetIntAnalysisInput(analysis_name, "WakeNumIter", [4], 0)

    vsp.SetIntAnalysisInput(analysis_name, "RefFlag", [int(fc["RefFlag"])], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "Sref", [fc["Sref"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "bref", [fc["bref"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "cref", [fc["cref"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "Xcg", [fc["Xcg"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "Ycg", [fc["Ycg"]], 0)
    vsp.SetDoubleAnalysisInput(analysis_name, "Zcg", [fc["Zcg"]], 0)

    vsp.SetIntAnalysisInput(analysis_name, "GeomSet", [int(fc["GeomSet"])], 0)
    vsp.SetIntAnalysisInput(analysis_name, "ThinGeomSet", [int(fc["ThinGeomSet"])], 0)
    vsp.SetIntAnalysisInput(analysis_name, "Symmetry", [int(fc["Symmetry"])], 0)
    vsp.SetIntAnalysisInput(analysis_name, "NCPU", [int(fc["NCPU"])], 0)

    vsp.Update()
    print("\nRunning VSPAERO sweep...")
    vsp.ExecAnalysis(analysis_name)
    print("VSPAERO sweep complete.")

    # --- Step 3: locate output files + report CLtot ---
    model_base = os.path.splitext(GEOMETRY_OUTPUT_FILE)[0]
    polar_candidates = glob.glob(model_base + "*.polar")
    lod_candidates = glob.glob(model_base + "*.lod")
    print("\n.polar files found:", polar_candidates)
    print(".lod files found:", lod_candidates)

    if polar_candidates:
        with open(polar_candidates[0]) as f:
            for line in f.readlines():
                parts = line.split()
                if not parts:
                    continue
                try:
                    float(parts[0])
                except ValueError:
                    continue
                CLtot = float(parts[6])
                CDtot = float(parts[9])  # same column pattern as CLtot (index 6); not independently re-verified
                print(f"\nCLtot from this run: {CLtot:.6f} (expect ~0.5046)")
                print(f"CDtot from this run: {CDtot:.6f}")
                _last_aero["CLtot"] = CLtot
                _last_aero["CDtot"] = CDtot
                break


    # ============================================================
    # SECTION 8: STRUCTURAL MODEL (FEA - spars, ribs, skin)
    # ============================================================

    STRUCT_OUTPUT_FILE = os.path.join(BASE_DIR, "SIMPLE_WING_STRUCTURE.vsp3")
    CALCULIX_FILE = os.path.join(BASE_DIR, "SIMPLE_WING_STRUCTURE_calculix.inp")

    # Fresh reload before building the FEA structure. The standalone version of
    # this section always started with a clean ClearVSPModel + ReadVSPFile and
    # worked reliably; running Section 8 directly after Section 7's VSPAERO
    # solve (same live session) caused ComputeFeaMesh to crash silently later
    # with no error/traceback -- leftover VSPAERO-internal state is the
    # suspected cause. Reloading from the saved geometry file avoids this.
    print("\nReloading geometry fresh before building FEA structure "
          "(clears leftover VSPAERO session state)...")
    vsp.ClearVSPModel()
    vsp.ReadVSPFile(GEOMETRY_OUTPUT_FILE)
    wing_id = vsp.FindGeomsWithName("Simple_Wing")[0]
    print("Reloaded:", GEOMETRY_OUTPUT_FILE)

    def get_parm_id(container_id, parm_name):
        """Finds a parm ID on a container by matching its name -- avoids
        needing to know the internal group name FindParm normally requires."""
        for pid in vsp.FindContainerParmIDs(container_id):
            if vsp.GetParmName(pid) == parm_name:
                return pid
        raise KeyError(f"Parm '{parm_name}' not found on container {container_id}")


    def set_parm(container_id, parm_name, value):
        vsp.SetParmVal(get_parm_id(container_id, parm_name), float(value))

    sd = pd.read_excel(EXCEL_FILE, sheet_name="Structural_Data")


    def sd_rows(category, part):
        """Returns Structural_Data rows for a given Category/Part, indexed by Item."""
        sub = sd[(sd["Category"] == category) & (sd["Part"] == part)]
        return sub


    def sd_val(category, part, item, parameter):
        row = sd[(sd["Category"] == category) & (sd["Part"] == part) &
                  (sd["Item"] == item) & (sd["Parameter"] == parameter)]
        return row["Value"].values[0]


    # ============================================================
    # CREATE FEA STRUCTURE (auto-creates the Skin part)
    # ============================================================

    struct_idx = vsp.AddFeaStruct(wing_id, True, 0)   # init_skin=True
    struct_id = vsp.GetFeaStructID(wing_id, struct_idx)
    print(f"\nFeaStruct created: index={struct_idx}, id={struct_id}")

    # ============================================================
    # MATERIAL - Al6061-T6 equivalent (Excel values are already in
    # OpenVSP's native units -- confirmed by matching the fresh-material
    # defaults, no conversion needed)
    # ============================================================

    mat_id = vsp.AddFeaMaterial()
    E = sd_val("Material", "Material0", 0, "ElasticModulus")
    rho = sd_val("Material", "Material0", 0, "MassDensity")
    nu = sd_val("Material", "Material0", 0, "PoissonRatio")
    alpha = sd_val("Material", "Material0", 0, "ThermalExpanCoeff")

    set_parm(mat_id, "ElasticModulus", E)
    set_parm(mat_id, "MassDensity", rho)
    set_parm(mat_id, "PoissonRatio", nu)
    set_parm(mat_id, "ThermalExpanCoeff", alpha)
    print(f"Material set: E={E}, rho={rho}, nu={nu}, alpha={alpha}")

    # ============================================================
    # PROPERTIES - Skin, Spar, Rib shell thicknesses
    # Creation order assumed to map to FeaPropertyIndex 0, 1, 2
    # (UNVERIFIED assumption -- checked against the CalculiX export below)
    # ============================================================

    prop_skin = vsp.AddFeaProperty(0)  # 0 = shell
    set_parm(prop_skin, "Thickness", sd_val("Property", "Skin", 0, "Thickness"))

    prop_spar = vsp.AddFeaProperty(0)
    set_parm(prop_spar, "Thickness", sd_val("Property", "Spar", 0, "Thickness"))

    prop_rib = vsp.AddFeaProperty(0)
    set_parm(prop_rib, "Thickness", sd_val("Property", "All_Other_Ribs", 0, "Thickness"))

    # CONFIRMED (not assumed) from GUI inspection: OpenVSP has 2 built-in default
    # properties (DefaultShell=0, DefaultBeam=1) that exist before any custom ones
    # are added. Our 3 custom properties therefore start at index 2, not 0.
    PROP_INDEX = {"Skin": 2, "Spar": 3, "Rib": 4}
    print(f"Properties created: Skin(t={sd_val('Property','Skin',0,'Thickness')}), "
          f"Spar(t={sd_val('Property','Spar',0,'Thickness')}), "
          f"Rib(t={sd_val('Property','All_Other_Ribs',0,'Thickness')})")

    # ============================================================
    # ASSIGN SKIN PROPERTY (the auto-created skin part)
    # ============================================================

    skin_part_ids = vsp.GetFeaPartIDVec(struct_id)
    # The auto-created skin should be the first/only part right now
    for pid in skin_part_ids:
        set_parm(pid, "FeaPropertyIndex", PROP_INDEX["Skin"])
    print(f"Skin property assigned to {len(skin_part_ids)} existing part(s).")

    # ============================================================
    # FRONT SPAR (PolySpar_FS) - 3 control points
    # ============================================================

    fs_id = vsp.AddFeaPart(wing_id, struct_idx, vsp.FEA_POLY_SPAR)
    vsp.SetFeaPartName(fs_id, "PolySpar_FS")
    set_parm(fs_id, "FeaPropertyIndex", PROP_INDEX["Spar"])
    try:
        set_parm(fs_id, "Orientation", 6.0)
        set_parm(fs_id, "CapFeaPropertyIndex", -1.0)
        set_parm(fs_id, "IncludedElements", -1.0)
        set_parm(fs_id, "MarkDelShellElements", 0.0)
    except KeyError as e:
        print(f"WARNING: missing FS spar parameter not found ({e})")

    # PolySpar parts auto-create 2 default boundary points (Start/End) before
    # we add anything -- clear those first so only our own points define the shape
    vsp.DelAllFeaPolySparPt(fs_id)

    fs_rows = sd_rows("Spar", "PolySpar_FS")
    fs_items = sorted(fs_rows["Item"].unique())
    for item in fs_items:
        eta = sd_val("Spar", "PolySpar_FS", item, "Eta")
        xoc = sd_val("Spar", "PolySpar_FS", item, "XoC")
        span_mode = sd_val("Spar", "PolySpar_FS", item, "SpanMode")
        pt_id = vsp.AddFeaPolySparPt(fs_id)
        set_parm(pt_id, "SpanMode", span_mode)
        set_parm(pt_id, "Eta", eta)
        set_parm(pt_id, "XoC", xoc)
        print(f"  FS point {item}: Eta={eta}, XoC={xoc}")

    # ============================================================
    # REAR SPAR (PolySpar_RS) - 4 control points
    # ============================================================

    rs_id = vsp.AddFeaPart(wing_id, struct_idx, vsp.FEA_POLY_SPAR)
    vsp.SetFeaPartName(rs_id, "PolySpar_RS")
    set_parm(rs_id, "FeaPropertyIndex", PROP_INDEX["Spar"])
    try:
        set_parm(rs_id, "Orientation", 6.0)
        set_parm(rs_id, "CapFeaPropertyIndex", -1.0)
        set_parm(rs_id, "IncludedElements", -1.0)
        set_parm(rs_id, "MarkDelShellElements", 0.0)
    except KeyError as e:
        print(f"WARNING: missing RS spar parameter not found ({e})")

    vsp.DelAllFeaPolySparPt(rs_id)

    rs_rows = sd_rows("Spar", "PolySpar_RS")
    rs_items = sorted(rs_rows["Item"].unique())
    for item in rs_items:
        eta = sd_val("Spar", "PolySpar_RS", item, "Eta")
        xoc = sd_val("Spar", "PolySpar_RS", item, "XoC")
        span_mode = sd_val("Spar", "PolySpar_RS", item, "SpanMode")
        pt_id = vsp.AddFeaPolySparPt(rs_id)
        set_parm(pt_id, "SpanMode", span_mode)
        set_parm(pt_id, "Eta", eta)
        set_parm(pt_id, "XoC", xoc)
        print(f"  RS point {item}: Eta={eta}, XoC={xoc}")

    print("\nFront and rear spars created.")

    # ============================================================
    # RIB ARRAY (Eta 0 -> 0.98, spacing 0.04)
    # ============================================================

    rib_array_id = vsp.AddFeaPart(wing_id, struct_idx, vsp.FEA_RIB_ARRAY)
    vsp.SetFeaPartName(rib_array_id, "RibArray")
    set_parm(rib_array_id, "FeaPropertyIndex", PROP_INDEX["Rib"])

    set_parm(rib_array_id, "AbsRelParmFlag", sd_val("Rib", "RibArray", 0, "AbsRelParmFlag"))
    set_parm(rib_array_id, "RelStartLocation", sd_val("Rib", "RibArray", 0, "RelStartLocation"))
    set_parm(rib_array_id, "RelEndLocation", sd_val("Rib", "RibArray", 0, "RelEndLocation"))
    set_parm(rib_array_id, "RibRelSpacing", sd_val("Rib", "RibArray", 0, "RibRelSpacing"))
    set_parm(rib_array_id, "PositiveDirectionFlag", sd_val("Rib", "RibArray", 0, "PositiveDirectionFlag"))
    set_parm(rib_array_id, "MatchDihedralFlag", sd_val("Rib", "RibArray", 0, "MatchDihedralFlag"))
    set_parm(rib_array_id, "PerpendicularEdgeType", sd_val("Rib", "RibArray", 0, "PerpendicularEdgeType"))
    set_parm(rib_array_id, "Theta", sd_val("Rib", "RibArray", 0, "Theta"))
    set_parm(rib_array_id, "BndBoxTrimFlag", sd_val("Rib", "RibArray", 0, "BndBoxTrimFlag"))
    set_parm(rib_array_id, "LimitRibToSectionFlag", sd_val("Rib", "RibArray", 0, "LimitRibToSectionFlag"))
    # Previously-missing parameters, confirmed present on the real ground-truth RibArray:
    try:
        set_parm(rib_array_id, "StartWingSection", 1.0)
        set_parm(rib_array_id, "EndWingSection", 1.0)
        set_parm(rib_array_id, "Orientation", 6.0)
        set_parm(rib_array_id, "CapFeaPropertyIndex", -1.0)
        set_parm(rib_array_id, "IncludedElements", -1.0)
        set_parm(rib_array_id, "MarkDelShellElements", 0.0)
    except KeyError as e:
        print(f"WARNING: one of the previously-missing RibArray parameters wasn't found ({e})")

    print("Rib array created.")

    # ============================================================
    # TIP RIB - TEMPORARILY DISABLED FOR ISOLATION TEST
    # Restored today with a complete parameter set matching ground truth,
    # but the very next full run crashed immediately at FEA meshing (even
    # with coarse, proven-stable mesh settings) -- exactly the same
    # immediate-crash signature Rib_Tip had before any of today's fixes.
    # Disabling again to isolate: does the crash go away without it,
    # confirming Rib_Tip (not PerpendicularEdgeType or the other additions)
    # is still the actual blocker despite the more complete parameter set?
    # ============================================================
    print("Tip rib DISABLED for this test -- RibArray covers to Eta=0.98.")
    if False:
        rib_tip_id = vsp.AddFeaPart(wing_id, struct_idx, vsp.FEA_RIB)
        vsp.SetFeaPartName(rib_tip_id, "Rib_Tip")
        set_parm(rib_tip_id, "FeaPropertyIndex", PROP_INDEX["Rib"])

        set_parm(rib_tip_id, "AbsRelParmFlag", 1.0)
        set_parm(rib_tip_id, "RelCenterLocation", 1.0)
        set_parm(rib_tip_id, "MatchDihedralFlag", 1.0)
        set_parm(rib_tip_id, "PerpendicularEdgeType", 0.0)
        set_parm(rib_tip_id, "Theta", 0.0)
        set_parm(rib_tip_id, "BndBoxTrimFlag", 1.0)
        set_parm(rib_tip_id, "LimitRibToSectionFlag", 0.0)
        try:
            set_parm(rib_tip_id, "StartWingSection", 1.0)
            set_parm(rib_tip_id, "EndWingSection", 1.0)
            set_parm(rib_tip_id, "Orientation", 6.0)
            set_parm(rib_tip_id, "CapFeaPropertyIndex", -1.0)
            set_parm(rib_tip_id, "IncludedElements", -1.0)
            set_parm(rib_tip_id, "MarkDelShellElements", 0.0)
            print("Tip rib created, with full parameter set matching ground truth.")
        except KeyError as e:
            print(f"WARNING: one of the previously-missing parameters wasn't found ({e}) -- "
                  "this OpenVSP version may use a different name. Tip rib was still created "
                  "with the core parameters; the crash may or may not be fixed.")

    # ============================================================
    # BOUNDARY CONDITION - root, all 6 DOF fixed, Y-gated
    # ============================================================

    bc_id = vsp.AddFeaBC(struct_id)
    set_parm(bc_id, "ConMode", sd_val("BoundaryCondition", "BC_Root", 0, "ConMode"))
    set_parm(bc_id, "Constraints", sd_val("BoundaryCondition", "BC_Root", 0, "Constraints"))
    set_parm(bc_id, "Type", sd_val("BoundaryCondition", "BC_Root", 0, "Type"))
    set_parm(bc_id, "YLGFlag", sd_val("BoundaryCondition", "BC_Root", 0, "YLGFlag"))
    set_parm(bc_id, "YLTFlag", sd_val("BoundaryCondition", "BC_Root", 0, "YLTFlag"))
    set_parm(bc_id, "YLTVal", sd_val("BoundaryCondition", "BC_Root", 0, "YLTVal"))
    set_parm(bc_id, "YGTVal", sd_val("BoundaryCondition", "BC_Root", 0, "YGTVal"))

    print("Root boundary condition set.")

    vsp.Update()

    # ============================================================
    # SAVE
    # ============================================================

    vsp.WriteVSPFile(STRUCT_OUTPUT_FILE, vsp.SET_ALL)
    print("\nStructure model saved:", STRUCT_OUTPUT_FILE)

    # ============================================================
    # MESH DENSITY - coarsened settings (CONFIRMED working in GUI testing;
    # fine defaults caused a meshing crash on thin outboard stations)
    # ============================================================

    try:
        # Reverting to the proven-stable coarse values for this test --
        # isolating whether TODAY'S structural parameter fixes (PerpendicularEdgeType,
        # Rib_Tip, spar/rib additions) work on their own, separate from the
        # mesh-density question. The fine GUI settings crashed immediately on
        # this attempt; testing coarse settings + today's structural fixes together
        # to isolate which change is responsible.
        set_parm(struct_id, "BaseLen", 0.5)
        set_parm(struct_id, "MinLen", 0.4)
        set_parm(struct_id, "MaxGap", 0.1)
        print("\nMesh density set: BaseLen=0.5, MinLen=0.25, MaxGap=0.06 "
              "(widened margin beyond the bare-minimum GUI-confirmed values, "
              "since the exact boundary appears marginal/non-deterministic)")
    except KeyError as e:
        print(f"\nWARNING: could not set mesh density parm ({e}) -- "
              "using OpenVSP defaults, which are KNOWN to crash. "
              "If ComputeFeaMesh below fails, this is likely why -- "
              "set these manually in the GUI (Mesh tab: Max/Min Edge Len, Max Gap) instead.")

    # ============================================================
    # GENERATE MESH + EXPORT TO CALCULIX
    # ============================================================

    print("\n" + "=" * 70)
    print("GENERATING FEA MESH + CALCULIX EXPORT")
    print("=" * 70)
    print("(This is untested API territory -- if it errors, that's expected;")
    print("paste the traceback back and we'll fix it together.)")

    vsp.ComputeFeaMesh(struct_id, vsp.FEA_CALCULIX_FILE_NAME)
    print("ComputeFeaMesh call completed without error.")

    # --- locate the exported .inp file ---
    inp_candidates = glob.glob(os.path.join(BASE_DIR, "*calculix*.inp"))
    print("\nCalculiX .inp files found:", inp_candidates)

    if inp_candidates:
        inp_file = inp_candidates[0]

        # ============================================================
        # FIX UNIT MISMATCH: E, MassDensity, and Thickness all confirmed
        # correctly converted to feet/slug (BFT) -- node coordinates were
        # the outlier, left in meters. Convert node coordinates to feet
        # so the WHOLE model is consistently feet-based, matching the
        # material properties (which are the harder-to-reverse ones).
        # ============================================================

        print(f"\nFixing unit mismatch in: {inp_file}")
        M_TO_FT = 3.28084

        with open(inp_file) as f:
            raw_lines = f.readlines()

        fixed_lines = []
        in_node_block = False
        n_fixed = 0
        for line in raw_lines:
            stripped = line.strip()
            if stripped.upper().startswith("*NODE"):
                in_node_block = True
                fixed_lines.append(line)
                continue
            if stripped.startswith("*"):
                in_node_block = False
                fixed_lines.append(line)
                continue
            if in_node_block and stripped:
                parts = stripped.split(",")
                if len(parts) >= 4:
                    try:
                        node_id = parts[0]
                        x, y, z = float(parts[1]), float(parts[2]), float(parts[3])
                        x_ft, y_ft, z_ft = x * M_TO_FT, y * M_TO_FT, z * M_TO_FT
                        fixed_lines.append(f"{node_id},{x_ft:.6f},{y_ft:.6f},{z_ft:.6f}\n")
                        n_fixed += 1
                        continue
                    except ValueError:
                        pass
            fixed_lines.append(line)

        with open(inp_file, "w") as f:
            f.writelines(fixed_lines)

        print(f"Converted {n_fixed} node coordinates from meters to feet.")

        with open(inp_file) as f:
            lines = f.readlines()

        print(f"\nVerifying exported thicknesses in: {inp_file}")

        thicknesses_by_elset = {}
        current_elset = None
        for i, line in enumerate(lines):
            if line.strip().upper().startswith("*SHELL SECTION"):
                # e.g. *SHELL SECTION, ELSET=ESkin_..., MATERIAL=..., ORIENTATION=...
                for part in line.split(","):
                    if "ELSET=" in part.upper():
                        current_elset = part.split("=", 1)[1].strip()
                # thickness is the next non-comment line
                if i + 1 < len(lines):
                    try:
                        thickness_val = float(lines[i + 1].strip())
                        thicknesses_by_elset[current_elset] = thickness_val
                    except ValueError:
                        pass

        print("\nSample of exported element-set thicknesses (first 15):")
        for elset, thick in list(thicknesses_by_elset.items())[:15]:
            print(f"  {elset:40s} thickness = {thick}")

        unique_thicknesses = sorted(set(thicknesses_by_elset.values()))
        print(f"\nDistinct thickness values found in export: {unique_thicknesses}")
        print("Expected (feet, since Skin/Spar/Rib thicknesses are correctly BFT-converted):")
        print(f"  Skin/Rib: {2.5/12:.6f} ft (2.5 in)")
        print(f"  Spar:     {4.0/12:.6f} ft (4.0 in)")
    else:
        print("WARNING: no CalculiX .inp file found -- check the folder listing below:")
        for f in sorted(os.listdir(BASE_DIR)):
            if "calculix" in f.lower() or f.endswith(".inp"):
                print("   ", f)

    print("\n" + "=" * 70)
    print("SECTION 8 COMPLETE (pending verification of thickness values above)")
    print("=" * 70)



    # ============================================================
    # SECTION 9: LOAD TRANSFER (VSPAERO .lod -> FEA nodes)
    # ============================================================

    GEOMETRY_BASE = os.path.splitext(GEOMETRY_OUTPUT_FILE)[0]
    STRUCT_INP_PATTERN = os.path.join(BASE_DIR, "*calculix.inp")
    LOADS_OUTPUT_FILE = os.path.join(BASE_DIR, "SIMPLE_WING_LOADS.inp")

    # q and Sref were defined here in the standalone version (before its own
    # Step 1) -- reusing the fc dict already loaded back in Section 7, no
    # need to re-read the Excel file.
    q = fc["DynamicPressure_q"]      # Pa
    Sref = fc["Sref"]                # m^2
    print(f"\nDynamic pressure q = {q:.2f} Pa (SI, matches meter-based geometry)")
    print(f"Sref = {Sref} m^2")

    # ============================================================
    # STEP 1: PARSE THE .lod FILE
    # ============================================================

    lod_candidates = glob.glob(GEOMETRY_BASE + "*.lod")
    if not lod_candidates:
        raise FileNotFoundError(f"No .lod file found matching {GEOMETRY_BASE}*.lod -- "
                                 "run v2_geometry_vspaero.py first.")
    lod_file = lod_candidates[0]
    print(f"\nReading: {lod_file}")

    with open(lod_file) as f:
        lines = f.readlines()

    # Find the header line (starts with "Iter") to get column positions by name
    header_idx = None
    for i, line in enumerate(lines):
        if line.strip().startswith("Iter"):
            header_idx = i
            break
    if header_idx is None:
        raise RuntimeError("Could not find header line (starting with 'Iter') in .lod file")

    col_names = lines[header_idx].split()
    col_index = {name: idx for idx, name in enumerate(col_names)}

    for required in ["Xavg", "Yavg", "Zavg", "dArea", "Cz", "dSpan"]:
        if required not in col_index:
            raise KeyError(f"Expected column '{required}' not found in .lod header. "
                            f"Columns found: {col_names}")

    strips = []
    for line in lines[header_idx + 1:]:
        parts = line.split()
        if not parts:
            continue
        try:
            float(parts[0])
        except ValueError:
            continue  # not a data row
        strips.append({
            "Xavg": float(parts[col_index["Xavg"]]),
            "Yavg": float(parts[col_index["Yavg"]]),
            "Zavg": float(parts[col_index["Zavg"]]),
            "dArea": float(parts[col_index["dArea"]]),
            "Cz": float(parts[col_index["Cz"]]),
            "dSpan": float(parts[col_index["dSpan"]]),
        })

    print(f"Parsed {len(strips)} spanwise strips.")

    # ============================================================
    # STEP 2: COMPUTE FORCE PER STRIP
    # Force_z = Cz * q * Sref / dArea_total ... actually Cz here is per-strip,
    # already resolved in the Z body axis by VSPAERO -- use directly:
    # Force_z = Cz * q * dArea
    # ============================================================

    for s in strips:
        s["Fz"] = s["Cz"] * q * s["dArea"]  # Newtons

    total_Fz = sum(s["Fz"] for s in strips)
    expected_total = fc.get("CL_target", 0.5) * q * Sref  # rough check using target CL

    print(f"\nSum of strip forces: {total_Fz:.1f} N")
    print(f"Expected (CL_target * q * Sref): {expected_total:.1f} N")
    if abs(total_Fz - expected_total) / expected_total > 0.1:
        print("WARNING: sum of strip forces is >10% off from expected total. "
              "Check units, Cl column choice, or Sref/dArea consistency.")
    else:
        print("Sanity check OK (within 10%).")

    # ============================================================
    # STEP 3: PARSE THE CALCULIX .inp NODE LIST
    # ============================================================

    inp_candidates = glob.glob(STRUCT_INP_PATTERN)
    if not inp_candidates:
        raise FileNotFoundError(f"No CalculiX .inp file found matching {STRUCT_INP_PATTERN} -- "
                                 "run v3_structure.py first.")
    inp_file = inp_candidates[0]
    print(f"\nReading node coordinates from: {inp_file}")

    with open(inp_file) as f:
        inp_lines = f.readlines()

    nodes = {}  # node_id -> (x, y, z)
    in_node_block = False
    for line in inp_lines:
        stripped = line.strip()
        if stripped.upper().startswith("*NODE"):
            in_node_block = True
            continue
        if stripped.startswith("*"):
            in_node_block = False
            continue
        if in_node_block and stripped:
            parts = stripped.split(",")
            if len(parts) >= 4:
                try:
                    node_id = int(parts[0])
                    x, y, z = float(parts[1]), float(parts[2]), float(parts[3])
                    nodes[node_id] = (x, y, z)
                except ValueError:
                    pass

    print(f"Parsed {len(nodes)} FEA nodes.")

    # NOTE ON UNITS: E, MassDensity, and Thickness in the CalculiX export are
    # all confirmed correctly converted to feet/slug (BFT). Node coordinates
    # were the outlier (previously meters) -- v3_structure.py now converts
    # them to feet too, so the WHOLE model is consistently feet-based.
    # Convert .lod strip positions (meters) to feet to match.
    M_TO_FT = 3.28084
    N_TO_LBF = 0.224809

    # ============================================================
    # STEP 4: DISTRIBUTE EACH STRIP'S LOAD ACROSS ALL NODES IN ITS
    # SPANWISE BAND (instead of concentrating on 1-2 points).
    #
    # Point loads (whether 1 or 2 per strip) create a genuine FE stress
    # singularity right at the loaded node -- confirmed by testing: halving
    # from 1 to 2 points barely changed the peak stress (5.12e7 -> 4.10e7),
    # because the underlying problem is concentration itself, not the point
    # count. Spreading each strip's force equally across every structural
    # node whose Y falls within that strip's actual spanwise width (dSpan,
    # available directly from the .lod file) approximates a real distributed
    # pressure footprint far better, without needing true panel-level
    # pressure data we don't have.
    # ============================================================

    print("\nBuilding spanwise-band node distribution (all structural nodes, "
          "grouped by Y position)...")

    # Build a flat list of (node_id, y_ft) once, reused for every strip's
    # band search rather than rescanning all ~53000 nodes 198 times from
    # scratch with a distance check -- still O(n) per strip but simpler
    # than a spatial index, and fast enough at this scale.
    node_y_list = [(nid, coords[1]) for nid, coords in nodes.items()]

    cload_lines = []
    unmatched = 0
    band_sizes = []

    for s in strips:
        y_center_ft = s["Yavg"] * M_TO_FT
        half_band_ft = (s["dSpan"] / 2.0) * M_TO_FT

        band_nodes = [nid for nid, y in node_y_list
                      if (y_center_ft - half_band_ft) <= y <= (y_center_ft + half_band_ft)]

        if not band_nodes:
            # Fallback: nearest single node if the band is somehow empty
            best_id, best_d = None, None
            for nid, y in node_y_list:
                d = abs(y - y_center_ft)
                if best_d is None or d < best_d:
                    best_d, best_id = d, nid
            if best_id is None:
                unmatched += 1
                continue
            band_nodes = [best_id]

        band_sizes.append(len(band_nodes))

        fz_lbf_total = s["Fz"] * N_TO_LBF
        fz_lbf_each = fz_lbf_total / len(band_nodes)

        for nid in band_nodes:
            cload_lines.append(f"{nid}, 3, {fz_lbf_each:.6f}")

    print(f"Distributed {len(strips) - unmatched} strips across spanwise node bands "
          f"({unmatched} unmatched/fallback).")
    if band_sizes:
        print(f"Nodes per band: min={min(band_sizes)}, max={max(band_sizes)}, "
              f"avg={sum(band_sizes)/len(band_sizes):.1f}")
    print(f"Total CLOAD lines: {len(cload_lines)}")

    # ============================================================
    # STEP 5: WRITE THE CLOAD INCLUDE FILE
    # ============================================================

    with open(LOADS_OUTPUT_FILE, "w") as f:
        f.write("** Concentrated nodal loads transferred from VSPAERO .lod strip data\n")
        f.write("** Force direction: DOF 3 (Z, assumed vertical) -- VERIFY this matches\n")
        f.write("** the wing's actual up/down axis in your CalculiX coordinate system.\n")
        f.write("** Units: lbf (matches FEA Output Unit System BFT used by the structure)\n")
        f.write("*CLOAD\n")
        for line in cload_lines:
            f.write(line + "\n")

    print(f"\nSaved: {LOADS_OUTPUT_FILE}")
    print("\n" + "=" * 70)
    print("SECTION 9 FIRST DRAFT COMPLETE -- NEEDS VERIFICATION")
    print("=" * 70)
    print("Before trusting this, check:")
    print("  1. Does the sanity-check total force look physically reasonable?")
    print("  2. Is DOF 3 really the vertical/lift direction in this model")
    print("     (open the .inp in a text editor or check node Z-coordinate spread)?")
    print("  3. Spot-check a few CLOAD lines against strip Y-position -- do loads")
    print("     near the root look larger than loads near the tip, roughly matching")
    print("     the .lod file's own Cl distribution?")


# ============================================================
# STAGE 2: BUILD ANALYSIS DECK + RUN CALCULIX (iterative bad-element cleanup)
# (originally v6_run_calculix.py)
# ============================================================

def run_calculix_with_cleanup():
    STRUCT_INP_PATTERN = os.path.join(BASE_DIR, "*calculix.inp")
    LOADS_FILE = os.path.join(BASE_DIR, "SIMPLE_WING_LOADS.inp")
    ANALYSIS_BASENAME = "SIMPLE_WING_ANALYSIS"  # CalculiX wants a name WITHOUT .inp
    ANALYSIS_FILE = os.path.join(BASE_DIR, ANALYSIS_BASENAME + ".inp")

    CCX_EXE = (r"C:\Users\shwet\OneDrive - Cranfield University\IRP\OpenVSP"
               r"\OpenVSP-3.51.0-win64-Python3.11\OpenVSP-3.51.0-win64\ccx_static.exe")

    CCX_MAX_ITERATIONS = 8

    print("=" * 70)
    print("SECTION 10: BUILD ANALYSIS DECK + RUN CALCULIX (iterative cleanup)")
    print("=" * 70)

    # ============================================================
    # STEP 1: FIND THE STRUCTURE FILE AND LOADS FILE
    # ============================================================

    struct_candidates = glob.glob(STRUCT_INP_PATTERN)
    if not struct_candidates:
        raise FileNotFoundError(f"No structure .inp file found matching {STRUCT_INP_PATTERN} -- "
                                 "run the structure-building step first.")
    struct_file = struct_candidates[0]
    print(f"\nStructure file: {struct_file}")

    if not os.path.exists(LOADS_FILE):
        raise FileNotFoundError(f"Loads file not found: {LOADS_FILE} -- "
                                 "run the load-transfer step first.")
    print(f"Loads file: {LOADS_FILE}")

    if not os.path.exists(CCX_EXE):
        raise FileNotFoundError(f"CalculiX executable not found at: {CCX_EXE}\n"
                                 "Check the path and update CCX_EXE in this script.")

    # ============================================================
    # STEP 2: EXTRACT THE *CLOAD LINES FROM THE LOADS FILE
    # ============================================================

    with open(LOADS_FILE) as f:
        loads_lines = f.readlines()

    cload_data_lines = []
    in_cload = False
    for line in loads_lines:
        stripped = line.strip()
        if stripped.upper().startswith("*CLOAD"):
            in_cload = True
            continue
        if stripped.startswith("*"):
            in_cload = False
            continue
        if in_cload and stripped and not stripped.startswith("**"):
            cload_data_lines.append(stripped)

    print(f"\nExtracted {len(cload_data_lines)} CLOAD lines from loads file.")

    with open(struct_file) as f:
        original_struct_content = f.read()


    def remove_elements(struct_content, elem_ids_to_remove):
        """Removes elements (by ID) or elements with duplicate node IDs.
        Returns (cleaned_content, n_removed)."""
        lines = struct_content.splitlines(keepends=True)
        cleaned_lines = []
        in_element = False
        n_removed = 0

        for line in lines:
            stripped = line.strip()
            if stripped.upper().startswith("*ELEMENT"):
                in_element = True
                cleaned_lines.append(line)
                continue
            if stripped.startswith("*"):
                in_element = False
                cleaned_lines.append(line)
                continue
            if in_element and stripped:
                parts = [p.strip() for p in stripped.split(",") if p.strip()]
                elem_id = parts[0]
                node_ids = parts[1:]

                if elem_id in elem_ids_to_remove:
                    n_removed += 1
                    continue
                if len(node_ids) != len(set(node_ids)):
                    n_removed += 1
                    continue

                cleaned_lines.append(line)
                continue
            cleaned_lines.append(line)

        return "".join(cleaned_lines), n_removed


    def find_poorly_connected_nodes(struct_content, min_connections=2):
        """Scans the element block and counts how many elements reference
        each node. Returns the set of node IDs with fewer than
        min_connections elements attached -- these are effectively
        dangling/under-constrained after bad-element removal, and would
        otherwise report artificially huge, non-physical displacement
        (almost no real stiffness holding them in place)."""
        lines = struct_content.splitlines()
        in_element = False
        connection_count = {}
        for line in lines:
            stripped = line.strip()
            if stripped.upper().startswith("*ELEMENT"):
                in_element = True
                continue
            if stripped.startswith("*"):
                in_element = False
                continue
            if in_element and stripped:
                parts = [p.strip() for p in stripped.split(",") if p.strip()]
                for nid in parts[1:]:
                    connection_count[nid] = connection_count.get(nid, 0) + 1
        return {nid for nid, count in connection_count.items() if count < min_connections}


    def build_deck(struct_content, pinned_nodes=None):
        step_block = "\n**Analysis\n*STEP\n*STATIC,DIRECT\n\n"
        if pinned_nodes:
            # ROOT-CAUSE FIX: pin the displacement of nodes left poorly
            # connected by element cleanup, instead of letting them report
            # artificial, non-physical displacement values that would
            # otherwise dominate any visualization. This prevents the bad
            # data from being generated in the first place, rather than
            # filtering it out after the fact.
            step_block += "*BOUNDARY\n"
            for nid in sorted(pinned_nodes, key=lambda x: int(x)):
                step_block += f"{nid},1,3\n"
            step_block += "\n"
        step_block += "*CLOAD\n"
        step_block += "\n".join(cload_data_lines)
        step_block += "\n\n*NODE FILE\nU\n*EL FILE,OUTPUT=3D\nS\n*END STEP\n"
        return struct_content.rstrip() + "\n" + step_block


    def run_ccx():
        result = subprocess.run(
            [CCX_EXE, "-i", ANALYSIS_BASENAME],
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
        )
        return result


    # ============================================================
    # ITERATIVE LOOP: build -> run -> parse errors -> remove -> retry
    # ============================================================

    bad_element_ids = set()
    frd_file = os.path.join(BASE_DIR, ANALYSIS_BASENAME + ".frd")

    for ccx_iteration in range(1, CCX_MAX_ITERATIONS + 1):
        print(f"\n{'=' * 70}")
        print(f"CCX ITERATION {ccx_iteration}")
        print("=" * 70)

        cleaned_content, n_removed_this_pass = remove_elements(
            original_struct_content, bad_element_ids
        )
        print(f"Elements removed so far (cumulative, incl. duplicate-node): "
              f"{n_removed_this_pass}")

        # NOTE: an earlier version of this code attempted to "pin" nodes
        # with fewer than 2 connected elements, on the theory that these
        # were genuinely dangling mesh artifacts producing artificial
        # displacement values. That turned out to be wrong: this simple
        # connectivity count cannot distinguish a genuinely broken/dangling
        # node from a completely normal node sitting at a natural part
        # boundary (e.g. where skin meets a rib or spar), which also has a
        # low direct per-element connection count for entirely legitimate
        # reasons. It was catching 200-400+ nodes per pass -- far too many
        # to be genuine defects -- and pinning that many real structural
        # nodes artificially suppressed the wing's actual physical bending
        # response (confirmed: tip deflection dropped to essentially zero).
        # Reverted. The safe, non-invasive fix for the display artifact is
        # the percentile-based reporting further down (which only affects
        # how results are shown, never the actual solved physics).
        combined_deck = build_deck(cleaned_content)
        with open(ANALYSIS_FILE, "w") as f:
            f.write(combined_deck)

        print(f"Running CalculiX (ccx_iteration {ccx_iteration})...")
        result = run_ccx()

        stdout_lines = result.stdout.splitlines()

        # Parse for "nonpositive jacobian determinant in element NNNN"
        newly_found = set()
        for line in stdout_lines:
            m = re.search(r"determinant in element\s+(\d+)", line)
            if m:
                newly_found.add(m.group(1))

        # Also catch the gen3dnor-style errors ("...in node N element E...")
        for line in stdout_lines:
            m = re.search(r"in node\s+\d+\s+element\s+(\d+)", line)
            if m:
                newly_found.add(m.group(1))

        print(f"Newly identified bad element IDs this iteration: {sorted(newly_found)}")

        if newly_found:
            # Spatial check: are these bad elements localized (e.g. near the tip,
            # where we know the mesh is more marginal) or scattered broadly across
            # the whole wing? This matters a lot -- removing a handful of elements
            # concentrated in one non-critical region is very different from
            # removing hundreds scattered through load-bearing areas.
            node_coords = {}
            in_node_blk = False
            for line in combined_deck.splitlines():
                s = line.strip()
                if s.upper().startswith("*NODE"):
                    in_node_blk = True
                    continue
                if s.startswith("*"):
                    in_node_blk = False
                    continue
                if in_node_blk and s:
                    parts = s.split(",")
                    if len(parts) >= 4:
                        try:
                            node_coords[parts[0].strip()] = (
                                float(parts[1]), float(parts[2]), float(parts[3])
                            )
                        except ValueError:
                            pass

            in_elem_blk = False
            centroids = []
            for line in combined_deck.splitlines():
                s = line.strip()
                if s.upper().startswith("*ELEMENT"):
                    in_elem_blk = True
                    continue
                if s.startswith("*"):
                    in_elem_blk = False
                    continue
                if in_elem_blk and s:
                    parts = [p.strip() for p in s.split(",") if p.strip()]
                    if parts[0] in newly_found:
                        coords = [node_coords[n] for n in parts[1:] if n in node_coords]
                        if coords:
                            cy = sum(c[1] for c in coords) / len(coords)
                            centroids.append(cy)

            if centroids:
                print(f"Spatial spread of these bad elements (Y / spanwise, ft): "
                      f"min={min(centroids):.2f}, max={max(centroids):.2f}, "
                      f"count={len(centroids)}")
                print("(Compare to full wing half-span ~ -96 to +96 ft; "
                      "tight clustering near the extremes suggests a tip-region "
                      "issue, wide spread suggests a broader mesh-quality problem)")

        has_errors = any("*ERROR" in line for line in stdout_lines)

        if not has_errors and os.path.exists(frd_file) and os.path.getsize(frd_file) > 0:
            print("\nNo errors in CalculiX output, and .frd file produced -- SUCCESS.")
            print("\n--- CalculiX stdout (last 30 lines) ---")
            for line in stdout_lines[-30:]:
                print(line)
            break

        if not newly_found:
            print("\nNo new bad elements found, but no .frd produced either -- "
                  "stopping (something else is wrong). Full stdout below:")
            print("\n--- CalculiX stdout (last 80 lines) ---")
            for line in stdout_lines[-80:]:
                print(line)
            if result.stderr.strip():
                print("\n--- CalculiX stderr ---")
                print(result.stderr)
            break

        if newly_found.issubset(bad_element_ids):
            print("\nSame bad elements reported again -- not converging, stopping.")
            print("\n--- CalculiX stdout (last 80 lines) ---")
            for line in stdout_lines[-80:]:
                print(line)
            break

        bad_element_ids |= newly_found

    else:
        print(f"\nReached CCX_MAX_ITERATIONS ({CCX_MAX_ITERATIONS}) without success.")

    # ============================================================
    # FINAL STATUS
    # ============================================================

    sta_file = os.path.join(BASE_DIR, ANALYSIS_BASENAME + ".sta")
    print(f"\nTotal bad elements removed across all iterations: {len(bad_element_ids)}")
    if bad_element_ids:
        print("IDs:", sorted(bad_element_ids))

    print(f"\n.frd file exists: {os.path.exists(frd_file)}")
    print(f".sta file exists: {os.path.exists(sta_file)}")

    if os.path.exists(sta_file):
        print("\n--- .sta file contents (solver summary) ---")
        with open(sta_file) as f:
            print(f.read())

    print("\n" + "=" * 70)
    print("SECTION 10 ITERATIVE RUN COMPLETE")
    print("=" * 70)

    # ============================================================
    # ARCHIVE THIS RUN'S RESULTS (so per-iteration/condition results
    # aren't silently overwritten by the next run in a sweep/loop --
    # each call to this function saves a distinctly-named copy)
    # ============================================================

    if os.path.exists(frd_file) and os.path.getsize(frd_file) > 0:
        _run_counter["n"] += 1
        _save_counters()
        run_id = _run_counter["n"]

        try:
            flight_tmp = pd.read_excel(EXCEL_FILE, sheet_name="Flight_Condition")
            fc_tmp = dict(zip(flight_tmp["Parameter"], flight_tmp["Value"]))
            q_tag = f"q{fc_tmp.get('DynamicPressure_q', 0):.0f}"
        except Exception:
            q_tag = "qUNKNOWN"

        archived_frd = os.path.join(ARCHIVE_DIR, f"run{run_id:03d}_{q_tag}.frd")
        shutil.copy(frd_file, archived_frd)
        if os.path.exists(ANALYSIS_FILE):
            archived_inp = os.path.join(ARCHIVE_DIR, f"run{run_id:03d}_{q_tag}.inp")
            shutil.copy(ANALYSIS_FILE, archived_inp)

        print(f"\nArchived this run's results: {archived_frd}")
        print(f"(To view in cgx: cgx_STATIC.exe -v \"{archived_frd}\")")

        # ============================================================
        # DISPLACEMENT ANALYSIS: RAW MAX vs 99th-PERCENTILE MAX
        #
        # An earlier version of this check tried to count how many
        # elements connect to each node (to spot poorly-connected outlier
        # nodes) by parsing the .frd file's own element-connectivity
        # block. That parsing turned out to be unreliable -- confirmed by
        # a nonsensical result excluding ~63% of all nodes as "poorly
        # connected", which cannot be correct. Rather than trust that
        # uncertain parsing, this version uses a simple, robust
        # STATISTICAL approach instead: cap the display at the 99th
        # percentile of displacement magnitude, using only the node
        # DISPLACEMENT VALUES themselves (parsing already validated and
        # trusted from Section 11's deflection-reading code) -- no
        # dependency on uncertain element-connectivity parsing at all.
        #
        # NOTE: this is a VISUALIZATION/reporting concern -- the actual
        # tip_zLE value the convergence loop tracks comes from specific,
        # well-connected front/rear-spar nodes near the tip station, not
        # a global max search, so it is very unlikely to be corrupted by
        # this same artifact.
        # ============================================================

        try:
            num_pattern = re.compile(r"[+-]?\d+\.\d+E[+-]\d+")

            with open(archived_frd) as f:
                frd_lines = f.readlines()

            disp_start = None
            for i, line in enumerate(frd_lines):
                if "DISP" in line and line.strip().startswith("-4"):
                    disp_start = i
                    break

            node_disp_mag = {}
            if disp_start is not None:
                i = disp_start + 1
                while i < len(frd_lines):
                    s = frd_lines[i].strip()
                    if s.startswith("-3") or s.startswith("9999"):
                        break
                    if s.startswith("-1"):
                        rest = s[2:]
                        m = re.match(r"\s*(\d+)", rest)
                        if m:
                            nid = int(m.group(1))
                            vals = num_pattern.findall(rest[m.end():])
                            if len(vals) >= 3:
                                ux, uy, uz = float(vals[0]), float(vals[1]), float(vals[2])
                                node_disp_mag[nid] = (ux**2 + uy**2 + uz**2) ** 0.5
                    i += 1

            if node_disp_mag:
                raw_max_node = max(node_disp_mag, key=node_disp_mag.get)
                raw_max = node_disp_mag[raw_max_node]

                sorted_vals = sorted(node_disp_mag.values())
                p99_idx = int(0.99 * (len(sorted_vals) - 1))
                p99_val = sorted_vals[p99_idx]

                print(f"\n--- Displacement check (raw max vs 99th percentile) ---")
                print(f"Raw max displacement: {raw_max:.4f} at node {raw_max_node}")
                print(f"99th percentile displacement: {p99_val:.4f}")
                print(f"(Use the 99th-percentile value as the cgx 'max' setting for a "
                      f"clean plot -- e.g. type: max {p99_val:.4f}  then  min 0)")
                if raw_max > 2 * p99_val:
                    print("NOTE: raw max is more than 2x the 99th percentile -- strongly "
                          "suggests a small number of outlier nodes are dominating the raw "
                          "value, not real structural behavior across the model.")
        except Exception as e:
            print(f"Displacement check failed with an unexpected error: {e}")
            print("(This is a supplementary diagnostic -- does not affect the main "
                  "displacement-based convergence loop, which uses targeted spar "
                  "nodes, not this global search.)")

    # ============================================================
    # STRESS ANALYSIS: RAW MAX vs FAR-FIELD MAX (Saint-Venant exclusion)
    #
    # Stress reported right next to an idealized rigid boundary condition
    # is a well-known FE artifact (Saint-Venant's principle): it doesn't
    # represent real far-field structural behavior, no matter how good the
    # mesh or load distribution is -- confirmed earlier by testing (spreading
    # load across ~262 nodes per station barely changed the peak stress,
    # ruling out load concentration as the cause). Standard practice is to
    # report max stress EXCLUDING a buffer zone near the fixed root, not to
    # try to eliminate the artifact itself. Buffer = one root-chord-length,
    # a conventional Saint-Venant distance estimate.
    # ============================================================

    if os.path.exists(frd_file) and os.path.getsize(frd_file) > 0:
        print("\n" + "=" * 70)
        print("STRESS ANALYSIS (raw vs far-field, excluding root buffer zone)")
        print("=" * 70)

        try:
            with open(frd_file) as f:
                frd_lines = f.readlines()

            num_pattern = re.compile(r"[+-]?\d+\.\d+E[+-]\d+")

            # Node coordinates from the .frd file's own node block
            node_block_start = None
            for i, line in enumerate(frd_lines):
                if re.match(r"\s*2C", line):
                    node_block_start = i
                    break

            frd_node_coords = {}
            if node_block_start is not None:
                i = node_block_start + 1
                while i < len(frd_lines):
                    s = frd_lines[i].strip()
                    if s.startswith("-3") or s.startswith("9999"):
                        break
                    if s.startswith("-1"):
                        rest = s[2:]
                        m = re.match(r"\s*(\d+)", rest)
                        if m:
                            nid = int(m.group(1))
                            vals = num_pattern.findall(rest[m.end():])
                            if len(vals) >= 3:
                                frd_node_coords[nid] = (float(vals[0]), float(vals[1]), float(vals[2]))
                    i += 1

            # STRESS (Mises) block -- find "-4  STRESS" header
            stress_start = None
            for i, line in enumerate(frd_lines):
                if "STRESS" in line and line.strip().startswith("-4"):
                    stress_start = i
                    break

            node_stress = {}
            if stress_start is not None:
                # Mises stress is typically the last of 6 stress components in
                # this block; parse all 6 values per node and compute Mises
                # ourselves from S11,S22,S33,S12,S13,S23 to avoid depending on
                # a specific column-order assumption.
                i = stress_start + 1
                while i < len(frd_lines):
                    s = frd_lines[i].strip()
                    if s.startswith("-3") or s.startswith("9999"):
                        break
                    if s.startswith("-1"):
                        rest = s[2:]
                        m = re.match(r"\s*(\d+)", rest)
                        if m:
                            nid = int(m.group(1))
                            vals = num_pattern.findall(rest[m.end():])
                            if len(vals) >= 6:
                                s11, s22, s33, s12, s13, s23 = [float(v) for v in vals[:6]]
                                mises = (0.5 * ((s11 - s22) ** 2 + (s22 - s33) ** 2 + (s33 - s11) ** 2
                                                + 6 * (s12 ** 2 + s13 ** 2 + s23 ** 2))) ** 0.5
                                node_stress[nid] = mises
                    i += 1

            if frd_node_coords and node_stress:
                # Root chord length in feet, used as the Saint-Venant buffer distance
                root_chord_ft = None
                try:
                    wing_df_tmp = pd.read_excel(EXCEL_FILE, sheet_name="Wing_Data")
                    root_chord_m = float(wing_df_tmp.loc[0, "Chord (m)"])
                    root_chord_ft = root_chord_m / 0.3048
                except Exception:
                    root_chord_ft = 45.0  # fallback estimate if this fails

                raw_max = max(node_stress.values())
                raw_max_node = max(node_stress, key=node_stress.get)

                far_field = {nid: v for nid, v in node_stress.items()
                             if nid in frd_node_coords and abs(frd_node_coords[nid][1]) > root_chord_ft}

                print(f"Root chord (Saint-Venant buffer distance): {root_chord_ft:.1f} ft")
                print(f"\nRaw max stress (includes root artifact): {raw_max:.3e} Pa "
                      f"at node {raw_max_node}")

                if far_field:
                    ff_max = max(far_field.values())
                    ff_max_node = max(far_field, key=far_field.get)
                    print(f"Far-field max stress (excludes |Y| < {root_chord_ft:.1f} ft): "
                          f"{ff_max:.3e} Pa at node {ff_max_node}")
                    print(f"\nUse the FAR-FIELD value for any real stress/strength "
                          f"conclusions -- the raw value is dominated by the idealized "
                          f"rigid-clamp artifact near the root, not real structural behavior.")
                else:
                    print("No nodes found outside the buffer zone -- cannot compute "
                          "a far-field value (wing may be too short, or buffer too large).")
            else:
                print("Could not parse stress/node data from .frd file for this analysis "
                      "(node_coords or node_stress came back empty).")

        except Exception as e:
            print(f"Stress analysis failed with an unexpected error: {e}")
            print("(This is a supplementary diagnostic -- does not affect the main "
                  "displacement-based convergence loop.)")


# ============================================================
# STAGE 3: READ .frd DISPLACEMENTS -> DEFLECTED WING GEOMETRY
# (originally v7_read_deflection.py)
# ============================================================

def read_deflection():
    FRD_FILE = os.path.join(BASE_DIR, "SIMPLE_WING_ANALYSIS.frd")
    ANALYSIS_INP = os.path.join(BASE_DIR, "SIMPLE_WING_ANALYSIS.inp")
    FT_TO_M = 0.3048  # structural model is in feet; wing geometry/Excel is in meters

    print("=" * 70)
    print("SECTION 11: READ .frd DISPLACEMENTS -> DEFLECTED WING GEOMETRY")
    print("=" * 70)

    if not os.path.exists(FRD_FILE):
        raise FileNotFoundError(f"No .frd file found at {FRD_FILE} -- run Section 10 first.")

    # ============================================================
    # STEP 1: PARSE THE .frd FILE FOR NODAL DISPLACEMENTS
    # Fixed-width format, numbers can directly abut with no space before a
    # minus sign -- parse with regex on the scientific-notation pattern
    # rather than assuming exact column widths.
    # ============================================================

    with open(FRD_FILE) as f:
        frd_lines = f.readlines()

    # Find the DISP block (marked by "-4  DISP")
    disp_start = None
    for i, line in enumerate(frd_lines):
        if "DISP" in line and line.strip().startswith("-4"):
            disp_start = i
            break

    if disp_start is None:
        raise RuntimeError("Could not find a '-4  DISP' block header in the .frd file.")

    print(f"\nFound DISP block header at line {disp_start}")

    num_pattern = re.compile(r"[+-]?\d+\.\d+E[+-]\d+")

    node_disp = {}  # node_id (int) -> (Ux, Uy, Uz) in feet
    i = disp_start + 1
    while i < len(frd_lines):
        line = frd_lines[i]
        stripped = line.rstrip("\n")
        if stripped.strip().startswith("-3") or stripped.strip().startswith("9999"):
            break  # end of this dataset block
        if stripped.strip().startswith("-1"):
            # format: " -1<nodeid><val1><val2><val3>" all possibly touching
            rest = stripped.strip()[2:]  # drop the "-1" marker
            # node id is the leading integer run before the first sign/digit-dot pattern starts
            id_match = re.match(r"\s*(\d+)", rest)
            if id_match:
                node_id = int(id_match.group(1))
                values_part = rest[id_match.end():]
                vals = num_pattern.findall(values_part)
                if len(vals) >= 3:
                    node_disp[node_id] = (float(vals[0]), float(vals[1]), float(vals[2]))
        i += 1

    print(f"Parsed displacements for {len(node_disp)} nodes.")
    if len(node_disp) == 0:
        raise RuntimeError("Parsed 0 displacements -- .frd format assumption is wrong, "
                            "need to inspect the raw file directly.")

    # Sanity print a couple of sample values
    sample_ids = list(node_disp.keys())[:3]
    for nid in sample_ids:
        print(f"  node {nid}: Ux={node_disp[nid][0]:.4f} Uy={node_disp[nid][1]:.4f} "
              f"Uz={node_disp[nid][2]:.4f} (ft)")

    # ============================================================
    # STEP 2: LOAD NODE COORDINATES -- FROM THE .frd FILE ITSELF
    # CRITICAL FIX: the original structural deck's node IDs (1 to ~53453)
    # do NOT match the .frd file's node IDs. CalculiX internally expands
    # quadratic shell (S8) elements into an equivalent 3D solid
    # representation for stress/strain post-processing, generating a
    # completely different, higher-numbered set of node IDs (~53454 to
    # ~319113) that the DISP results actually use. Cross-referencing
    # against the original deck's node IDs silently failed (always fell
    # back to a zero-displacement default) -- coordinates must come from
    # the .frd file's own node block instead, so both pieces use the
    # same numbering.
    # ============================================================

    # Find the node-coordinate block: header line containing "    2C"
    node_block_start = None
    for i, line in enumerate(frd_lines):
        if re.match(r"\s*2C", line):
            node_block_start = i
            break

    if node_block_start is None:
        raise RuntimeError("Could not find the '2C' node-coordinate block header in the .frd file.")

    print(f"\nFound node-coordinate block header at line {node_block_start}")

    node_coords = {}  # node_id (int) -> (x, y, z) in feet, from the .frd file itself
    i = node_block_start + 1
    while i < len(frd_lines):
        line = frd_lines[i]
        stripped = line.rstrip("\n")
        if stripped.strip().startswith("-3") or stripped.strip().startswith("9999"):
            break
        if stripped.strip().startswith("-1"):
            rest = stripped.strip()[2:]
            id_match = re.match(r"\s*(\d+)", rest)
            if id_match:
                node_id = int(id_match.group(1))
                values_part = rest[id_match.end():]
                vals = num_pattern.findall(values_part)
                if len(vals) >= 3:
                    node_coords[node_id] = (float(vals[0]), float(vals[1]), float(vals[2]))
        i += 1

    print(f"Parsed {len(node_coords)} node coordinates from the .frd file's own node block.")
    print(f"Node ID range: {min(node_coords.keys())} to {max(node_coords.keys())}")
    print(f"(Should now overlap with the DISP node ID range, e.g. min ~53454)")

    # ============================================================
    # STEP 3: LOAD WING STATION DATA + SPAR POSITIONS
    # ============================================================

    wing_df = pd.read_excel(EXCEL_FILE, sheet_name="Wing_Data")
    sd = pd.read_excel(EXCEL_FILE, sheet_name="Structural_Data")


    def spar_xoc_at_eta(spar_part_name, eta):
        """Linear interpolation of a poly-spar's XoC at a given Eta,
        using its control points from Structural_Data."""
        rows = sd[(sd["Category"] == "Spar") & (sd["Part"] == spar_part_name)]
        items = sorted(rows["Item"].unique())
        etas = [rows[(rows["Item"] == it) & (rows["Parameter"] == "Eta")]["Value"].values[0]
                for it in items]
        xocs = [rows[(rows["Item"] == it) & (rows["Parameter"] == "XoC")]["Value"].values[0]
                for it in items]
        for j in range(len(etas) - 1):
            if etas[j] <= eta <= etas[j + 1]:
                frac = (eta - etas[j]) / (etas[j + 1] - etas[j]) if etas[j + 1] != etas[j] else 0
                return xocs[j] + frac * (xocs[j + 1] - xocs[j])
        return xocs[-1] if eta >= etas[-1] else xocs[0]


    def nearest_node(target_ft):
        best_id, best_d2 = None, None
        for nid, (x, y, z) in node_coords.items():
            d2 = (x - target_ft[0]) ** 2 + (y - target_ft[1]) ** 2 + (z - target_ft[2]) ** 2
            if best_d2 is None or d2 < best_d2:
                best_d2, best_id = d2, nid
        return best_id


    # ============================================================
    # STEP 4: FOR EACH STATION, FIND FRONT/REAR SPAR NODES, GET DISPLACEMENT,
    # COMPUTE NEW POSITIONS
    # ============================================================

    print("\nMatching each station to front/rear spar structural nodes...")

    results = []
    for idx, row in wing_df.iterrows():
        eta = row["Eta"]
        Y = row["Y (m)"]
        xLE = row["xLE (m)"]
        zLE = row["zLE (m)"]
        chord = row["Chord (m)"]

        xoc_fs = spar_xoc_at_eta("PolySpar_FS", eta)
        xoc_rs = spar_xoc_at_eta("PolySpar_RS", eta)

        x_fs_m = xLE + xoc_fs * chord
        x_rs_m = xLE + xoc_rs * chord

        # Convert target search point to feet (structural model units)
        target_fs_ft = (x_fs_m / FT_TO_M, Y / FT_TO_M, zLE / FT_TO_M)
        target_rs_ft = (x_rs_m / FT_TO_M, Y / FT_TO_M, zLE / FT_TO_M)

        node_fs = nearest_node(target_fs_ft)
        node_rs = nearest_node(target_rs_ft)

        disp_fs = node_disp.get(node_fs, (0.0, 0.0, 0.0))
        disp_rs = node_disp.get(node_rs, (0.0, 0.0, 0.0))

        # Convert displacements from feet back to meters
        disp_fs_m = tuple(v * FT_TO_M for v in disp_fs)
        disp_rs_m = tuple(v * FT_TO_M for v in disp_rs)

        # Average of front/rear spar displacement = representative station displacement
        Ux_avg = (disp_fs_m[0] + disp_rs_m[0]) / 2
        Uy_avg = (disp_fs_m[1] + disp_rs_m[1]) / 2
        Uz_avg = (disp_fs_m[2] + disp_rs_m[2]) / 2

        new_xLE = xLE + Ux_avg
        new_Y = Y + Uy_avg
        new_zLE = zLE + Uz_avg

        # Local twist change from differential vertical displacement between
        # front and rear spar (bend-twist coupling)
        spar_separation = x_rs_m - x_fs_m
        if abs(spar_separation) > 1e-6:
            delta_twist_rad = math.atan2(disp_rs_m[2] - disp_fs_m[2], spar_separation)
            delta_twist_deg = math.degrees(delta_twist_rad)
        else:
            delta_twist_deg = 0.0

        results.append({
            "Station": row["Station"], "Eta": eta,
            "Y_old": Y, "Y_new": new_Y,
            "xLE_old": xLE, "xLE_new": new_xLE,
            "zLE_old": zLE, "zLE_new": new_zLE,
            "DeltaTwist_deg": delta_twist_deg,
            "node_fs": node_fs, "node_rs": node_rs,
            "Uz_fs_m": disp_fs_m[2], "Uz_rs_m": disp_rs_m[2],
        })

    results_df = pd.DataFrame(results)

    print("\nPer-station results:")
    print(results_df[["Station", "Eta", "Y_new", "zLE_new", "DeltaTwist_deg"]].to_string(index=False))

    tip_row = results_df.iloc[-1]
    print(f"\nTip station: Y moved {tip_row['Y_old']:.3f} -> {tip_row['Y_new']:.3f} m")
    print(f"Tip station: zLE moved {tip_row['zLE_old']:.3f} -> {tip_row['zLE_new']:.3f} m "
          f"(vertical deflection = {tip_row['zLE_new'] - tip_row['zLE_old']:.3f} m)")
    print(f"Tip station: additional twist from bending = {tip_row['DeltaTwist_deg']:.3f} deg")

    # ============================================================
    # STEP 5: SAVE RESULTS
    # ============================================================

    OUTPUT_FILE = os.path.join(BASE_DIR, "deflected_station_results.csv")
    results_df.to_csv(OUTPUT_FILE, index=False)
    print(f"\nSaved: {OUTPUT_FILE}")

    print("\n" + "=" * 70)
    print("SECTION 11 FIRST DRAFT COMPLETE -- NEEDS VERIFICATION")
    print("=" * 70)
    print("Check:")
    print("  1. Does tip vertical deflection look physically reasonable")
    print("     (compare to the DISP max=3.73 ft we saw in cgx -- should be in that ballpark)?")
    print("  2. Does DeltaTwist increase smoothly from root to tip, not erratically?")
    print("  3. Do node_fs/node_rs IDs look like they're actually near the spars")
    print("     (not some random far-away node from a bad nearest-neighbor match)?")


# ============================================================
# STAGE 4: UPDATE Wing_Data WITH THE NEW DEFLECTED SHAPE (relaxed)
# (originally v8_convergence_loop.py's update function, unchanged)
# ============================================================

def update_wing_data_with_deflection():
    """Reads deflected_station_results.csv and updates the Wing_Data sheet's
    Y, xLE, zLE, Twist columns in place, recomputing Sweep/Dihedral from
    the new positions using the same quarter-chord trig method validated
    earlier for the undeflected geometry. Chord is left unchanged (rigid)."""

    defl = pd.read_csv(DEFLECTION_CSV)

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Wing_Data"]
    header = [c.value for c in ws[1]]
    col = {name: idx + 1 for idx, name in enumerate(header)}  # 1-indexed for openpyxl

    n_stations = ws.max_row - 1  # exclude header

    # Read current Chord (unchanged) and current Twist (to add DeltaTwist to)
    chords = [ws.cell(row=r, column=col["Chord (m)"]).value for r in range(2, 2 + n_stations)]
    old_twists = [ws.cell(row=r, column=col["Twist (deg)"]).value for r in range(2, 2 + n_stations)]

    new_Y_full = list(defl["Y_new"])
    new_xLE_full = list(defl["xLE_new"])
    new_zLE_full = list(defl["zLE_new"])
    delta_twist = list(defl["DeltaTwist_deg"])

    if len(new_Y_full) != n_stations:
        raise RuntimeError(f"Deflection CSV has {len(new_Y_full)} stations, "
                            f"Wing_Data has {n_stations} -- mismatch.")

    new_twist_full = [old_twists[i] + delta_twist[i] for i in range(n_stations)]
    # Under-relaxation: only move a fraction of the way toward this
    # iteration's computed change, rather than taking the full step.
    # Stabilizes the loop if it would otherwise overshoot/grow each
    # iteration instead of settling toward a fixed point.
    new_twist = [old_twists[i] + RELAXATION_FACTOR * delta_twist[i] for i in range(n_stations)]

    # Read the ORIGINAL (pre-deflection) Y, xLE, zLE, Sweep, Dihedral --
    # needed as the trusted baseline for delta-based recomputation below.
    old_Y = [ws.cell(row=r, column=col["Y (m)"]).value for r in range(2, 2 + n_stations)]
    old_xLE = [ws.cell(row=r, column=col["xLE (m)"]).value for r in range(2, 2 + n_stations)]
    old_zLE = [ws.cell(row=r, column=col["zLE (m)"]).value for r in range(2, 2 + n_stations)]
    old_sweep = [ws.cell(row=r, column=col["Sweep (deg)"]).value for r in range(2, 2 + n_stations)]
    old_dihedral = [ws.cell(row=r, column=col["Dihedral (deg)"]).value for r in range(2, 2 + n_stations)]

    # Relaxed positions: blend old and full-step-new using RELAXATION_FACTOR
    new_Y = [old_Y[i] + RELAXATION_FACTOR * (new_Y_full[i] - old_Y[i]) for i in range(n_stations)]
    new_xLE = [old_xLE[i] + RELAXATION_FACTOR * (new_xLE_full[i] - old_xLE[i]) for i in range(n_stations)]
    new_zLE = [old_zLE[i] + RELAXATION_FACTOR * (new_zLE_full[i] - old_zLE[i]) for i in range(n_stations)]

    # IMPORTANT: do NOT recompute Sweep/Dihedral as fresh absolute values
    # from raw zLE/Y trig -- proved early in this project that this method
    # is unreliable for Dihedral specifically (reconstruction error up to
    # 3.2 deg against the real, validated Dihedral column). This caused a
    # real bug: it silently replaced the wing's correct natural outboard
    # ANHEDRAL (negative Dihedral) with all-positive values, producing a
    # visibly kinked, distorted geometry that crashed the mesher. Fixed by
    # computing the DELTA caused by deflection and adding it to the
    # original, already-correct Dihedral/Sweep schedule -- the same delta
    # approach already used successfully for Twist above.
    new_sweep = [0.0] * n_stations
    new_dihedral = [0.0] * n_stations
    new_span = [0.0] * n_stations
    new_sweep[0] = old_sweep[0]
    new_dihedral[0] = old_dihedral[0]

    for i in range(1, n_stations):
        dy_new = new_Y[i] - new_Y[i - 1]
        dy_old = old_Y[i] - old_Y[i - 1]

        d_ux_i = new_xLE[i] - old_xLE[i]
        d_ux_im1 = new_xLE[i - 1] - old_xLE[i - 1]
        d_uz_i = new_zLE[i] - old_zLE[i]
        d_uz_im1 = new_zLE[i - 1] - old_zLE[i - 1]

        # Quarter-chord X shift equals LE X shift exactly, since chord is
        # unchanged under bending.
        d_dx_qc = d_ux_i - d_ux_im1
        delta_sweep = math.degrees(math.atan2(d_dx_qc, dy_old)) if dy_old != 0 else 0.0
        delta_dihedral = math.degrees(math.atan2(d_uz_i - d_uz_im1, dy_old)) if dy_old != 0 else 0.0

        new_sweep[i] = old_sweep[i] + delta_sweep
        new_dihedral[i] = old_dihedral[i] + delta_dihedral
        new_span[i] = math.sqrt(dy_new ** 2 + (new_zLE[i] - new_zLE[i - 1]) ** 2)

    # Write back into the sheet
    for i in range(n_stations):
        r = i + 2
        ws.cell(row=r, column=col["Y (m)"]).value = new_Y[i]
        ws.cell(row=r, column=col["xLE (m)"]).value = new_xLE[i]
        ws.cell(row=r, column=col["zLE (m)"]).value = new_zLE[i]
        ws.cell(row=r, column=col["Twist (deg)"]).value = new_twist[i]
        ws.cell(row=r, column=col["Sweep (deg)"]).value = new_sweep[i]
        ws.cell(row=r, column=col["Dihedral (deg)"]).value = new_dihedral[i]
        ws.cell(row=r, column=col["Span (m)"]).value = new_span[i]

    wb.save(EXCEL_FILE)
    print("Wing_Data sheet updated with deflected geometry for next iteration.")
    print(f"(Relaxation factor: {RELAXATION_FACTOR} -- full-step tip zLE would have been "
          f"{new_zLE_full[-1]:.4f} m, actually applied {new_zLE[-1]:.4f} m)")

    return new_zLE[-1], new_twist[-1]  # tip values, for convergence check


# ============================================================
# MAIN CONVERGENCE LOOP (callable, so this file can be imported by a
# multi-condition sweep script without immediately running on import)
# ============================================================

CHECKPOINT_FILE = os.path.join(BASE_DIR, "v9_checkpoint.json")


def run_convergence_loop(max_iterations=None, tol_m=None):
    """Runs the full aeroelastic convergence loop. Returns
    (tip_zLE_history, tip_twist_history). Uses the module-level
    MAX_ITERATIONS/CONVERGENCE_TOL_M defaults unless overridden --
    useful for a sweep script that wants shorter trend-check runs.

    Automatically checkpoints progress after every successful iteration.
    If the process crashes (some crashes are OS-level and cannot be
    caught from inside Python -- e.g. the OpenVSP mesher occasionally
    hits this), simply re-running the script picks up from the last
    completed iteration instead of starting over and losing progress."""

    max_iterations = max_iterations if max_iterations is not None else MAX_ITERATIONS
    tol_m = tol_m if tol_m is not None else CONVERGENCE_TOL_M

    print("=" * 70)
    print("AEROELASTIC CONVERGENCE LOOP")
    print("=" * 70)

    tip_zLE_history = []
    tip_twist_history = []
    cl_history.clear()
    cd_history.clear()
    start_iteration = 1

    if os.path.exists(CHECKPOINT_FILE):
        with open(CHECKPOINT_FILE) as f:
            ckpt = json.load(f)
        tip_zLE_history = ckpt["tip_zLE_history"]
        tip_twist_history = ckpt["tip_twist_history"]
        cl_history.extend(ckpt.get("cl_history", []))
        cd_history.extend(ckpt.get("cd_history", []))
        start_iteration = len(tip_zLE_history) + 1
        print(f"\nResuming from checkpoint -- {len(tip_zLE_history)} iteration(s) "
              f"already completed. Continuing from iteration {start_iteration}.")

    for iteration in range(start_iteration, max_iterations + 1):
        print(f"\n{'#' * 70}")
        print(f"# ITERATION {iteration}")
        print(f"{'#' * 70}")

        run_geometry_aero_structure_loads()
        cl_history.append(_last_aero["CLtot"])
        cd_history.append(_last_aero["CDtot"])
        run_calculix_with_cleanup()
        read_deflection()

        tip_zLE, tip_twist = update_wing_data_with_deflection()
        tip_zLE_history.append(tip_zLE)
        tip_twist_history.append(tip_twist)

        with open(CHECKPOINT_FILE, "w") as f:
            json.dump({"tip_zLE_history": tip_zLE_history,
                       "tip_twist_history": tip_twist_history,
                       "cl_history": cl_history,
                       "cd_history": cd_history}, f)

        print(f"\nIteration {iteration} tip results: zLE={tip_zLE:.4f} m, "
              f"Twist={tip_twist:.4f} deg")

        if iteration > 1:
            delta_zLE = abs(tip_zLE_history[-1] - tip_zLE_history[-2])
            print(f"Change in tip zLE from previous iteration: {delta_zLE:.4f} m "
                  f"(tolerance: {tol_m} m)")
            if delta_zLE < tol_m:
                print(f"\nCONVERGED after {iteration} iterations.")
                break
    else:
        print(f"\nReached max_iterations ({max_iterations}) without meeting "
              f"the convergence tolerance.")

    print("\n" + "=" * 70)
    print("CONVERGENCE HISTORY")
    print("=" * 70)
    for i, (z, t) in enumerate(zip(tip_zLE_history, tip_twist_history), 1):
        print(f"  Iteration {i}: tip zLE = {z:.4f} m, tip Twist = {t:.4f} deg")

    print(f"\nRun finished (or converged) cleanly -- removing checkpoint file.")
    if os.path.exists(CHECKPOINT_FILE):
        os.remove(CHECKPOINT_FILE)

    return tip_zLE_history, tip_twist_history


if __name__ == "__main__":
    run_convergence_loop()
    print("\n" + "=" * 70)
    print("RUN COMPLETE")
    print("=" * 70)