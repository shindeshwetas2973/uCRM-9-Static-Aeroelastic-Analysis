import os
import json
import shutil
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "Wing_Data_1.xlsx")
BACKUP_FILE = os.path.join(BASE_DIR, "Wing_Data_1_BACKUP.xlsx")
CHECKPOINT_FILE = os.path.join(BASE_DIR, "sweep_checkpoint.json")

# Import the stage functions + loop runner from the single-file pipeline.
# The __main__ guard in v9 means this import does NOT trigger a run.
import v9_aeroelastic_full as pipeline

# ============================================================
# SWEEP SETTINGS
# ============================================================

# QUICK TEST TOGGLE: flip this one flag to switch between a fast
# smoke test (verify the new code runs cleanly, no crashes, plots
# generate correctly -- just 2 conditions, 2 iterations each, a few
# minutes total) and the real, full sweep (6 conditions, 3 iterations
# each, much longer). Test with True first; once confirmed working,
# switch to False for the real run.
QUICK_TEST_MODE = False

# Dynamic pressures to test, as fractions of the cruise value (12056.98 Pa).
# Adjust this list based on what the first pass shows -- e.g. narrow the
# range once you know roughly where behavior flips.
CRUISE_Q = 12056.98

if QUICK_TEST_MODE:
    Q_FRACTIONS_TO_TEST = [0.25, 1.0]  # just 2 conditions, fast/low vs full cruise
    SCREENING_ITERATIONS = 2           # bare minimum to exercise every code path
else:
    Q_FRACTIONS_TO_TEST = [0.25, 0.5, 0.75, 1.0, 1.25, 1.5]
    SCREENING_ITERATIONS = 3

SCREENING_TOL_M = 0.02


# ============================================================
# CHECKPOINTING
#
# OpenVSP's mesher occasionally crashes at the OS level (access
# violation) rather than raising a catchable Python exception -- this
# kills the whole process, so no amount of try/except inside this
# script can recover from it. The only real fix is: (1) save progress
# after each completed CONDITION, so a crash doesn't lose earlier
# results, and (2) re-launch the script -- see the retry wrapper
# instructions printed at the bottom of this file. On restart, any
# condition already in the checkpoint file is skipped.
# ============================================================

def load_checkpoint():
    if os.path.exists(CHECKPOINT_FILE):
        with open(CHECKPOINT_FILE) as f:
            return json.load(f)
    return []


def save_checkpoint(results):
    with open(CHECKPOINT_FILE, "w") as f:
        json.dump(results, f, indent=2)


def set_dynamic_pressure(q_value):
    """Restores the undeflected baseline, then patches DynamicPressure_q
    to the given value. Aero SHAPE (Mach 0.85 VSPAERO solve) is unchanged;
    only the load MAGNITUDE used in load transfer is scaled -- isolates
    the load-magnitude-vs-stiffness effect that divergence testing needs."""

    shutil.copy(BACKUP_FILE, EXCEL_FILE)

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Flight_Condition"]
    found = False
    for row in ws.iter_rows():
        if row[1].value == "DynamicPressure_q":
            row[2].value = q_value
            row[4].value = (f"SWEEP CONDITION: q={q_value:.1f} Pa "
                             f"({q_value/CRUISE_Q*100:.0f}% of cruise). "
                             "Aero shape unchanged, load magnitude scaled.")
            found = True
    if not found:
        raise RuntimeError("Could not find DynamicPressure_q row in Flight_Condition sheet.")
    wb.save(EXCEL_FILE)


def classify_trend(tip_zLE_history):
    """More rigorous criterion than a simple first-vs-last comparison:
    computes the ratio r = (latest delta) / (previous delta).
      r < 1   -> deltas shrinking -> converging
      r ~= 1  -> deltas flat -> near the critical/divergence boundary
      r > 1   -> deltas growing -> diverging
    This is the standard way to characterize convergence RATE in an
    iterative process, not just comparing the first and last step, which
    can be misleading if the trend isn't monotonic."""

    if len(tip_zLE_history) < 3:
        return "INCONCLUSIVE (too few iterations completed)", None

    deltas = [abs(tip_zLE_history[i] - tip_zLE_history[i - 1])
              for i in range(1, len(tip_zLE_history))]

    if len(deltas) < 2 or deltas[-2] == 0:
        return "INCONCLUSIVE (cannot compute delta ratio)", None

    r = deltas[-1] / deltas[-2]

    if r < 0.9:
        label = f"LIKELY CONVERGING (delta ratio r={r:.3f} < 1)"
    elif r > 1.1:
        label = f"LIKELY DIVERGING (delta ratio r={r:.3f} > 1)"
    else:
        label = f"NEAR CRITICAL (delta ratio r={r:.3f} ~= 1 -- close to the divergence boundary)"

    return label, r


# ============================================================
# RUN THE SWEEP
# ============================================================

print("=" * 70)
print("DIVERGENCE-SPEED SCREENING SWEEP")
print("=" * 70)
print(f"Cruise q = {CRUISE_Q:.1f} Pa")
print(f"Testing fractions: {Q_FRACTIONS_TO_TEST}")
print(f"Screening iterations per condition: {SCREENING_ITERATIONS}")
print("(This is a coarse screen -- ambiguous/converging conditions near")
print(" the boundary should get a full, longer run afterward to confirm.)")

sweep_results = load_checkpoint()
completed_fractions = {r["fraction"] for r in sweep_results}

if sweep_results:
    print(f"\nResuming from checkpoint -- {len(sweep_results)} condition(s) "
          f"already completed: {sorted(completed_fractions)}")

for frac in Q_FRACTIONS_TO_TEST:
    if frac in completed_fractions:
        print(f"\nSkipping fraction {frac} (already in checkpoint).")
        continue

    q_value = frac * CRUISE_Q

    print("\n" + "#" * 70)
    print(f"# CONDITION: q = {q_value:.1f} Pa ({frac*100:.0f}% of cruise)")
    print("#" * 70)

    # BUG FIX: only restore the undeflected baseline and re-patch q when
    # genuinely STARTING this condition fresh. If v9's own iteration-level
    # checkpoint already exists, that means this condition previously made
    # partial progress before a crash -- unconditionally restoring the
    # baseline here was DESTROYING that real, bent geometry and silently
    # restarting from the original undeflected shape, while v9's checkpoint
    # still (incorrectly) believed it was continuing from iteration 3+.
    # This produced near-duplicate iteration values (confirmed today in
    # the 75% and 100% conditions). Since v9 deletes its own checkpoint
    # after a condition fully completes, checking for its absence here
    # correctly distinguishes "resume this condition" from "start the next
    # new condition" -- it will never be stale from a PREVIOUS condition.
    if not os.path.exists(pipeline.CHECKPOINT_FILE):
        set_dynamic_pressure(q_value)
        print(f"Starting fresh (no partial progress found for this condition).")
    else:
        print(f"Resuming this condition from its own partial progress "
              f"(v9 checkpoint found) -- NOT re-wiping the geometry.")

    tip_zLE_history, tip_twist_history = pipeline.run_convergence_loop(
        max_iterations=SCREENING_ITERATIONS,
        tol_m=SCREENING_TOL_M,
    )
    cl_history = list(pipeline.cl_history)
    cd_history = list(pipeline.cd_history)

    trend, delta_ratio = classify_trend(tip_zLE_history)

    result = {
        "q": q_value,
        "fraction": frac,
        "tip_zLE_history": tip_zLE_history,
        "cl_history": cl_history,
        "cd_history": cd_history,
        "trend": trend,
        "delta_ratio": delta_ratio,
    }
    sweep_results.append(result)
    save_checkpoint(sweep_results)  # save immediately -- survives a crash on the NEXT condition

    print(f"\n--- Condition q={q_value:.1f} Pa summary ---")
    print(f"Tip zLE history: {[f'{z:.3f}' for z in tip_zLE_history]}")
    print(f"Trend: {trend}")
    print(f"(Checkpoint saved -- {len(sweep_results)}/{len(Q_FRACTIONS_TO_TEST)} conditions done)")

# ============================================================
# FINAL SUMMARY TABLE
# ============================================================

print("\n" + "=" * 70)
print("SWEEP SUMMARY")
print("=" * 70)
print(f"{'q (Pa)':>12} {'% cruise':>10} {'final tip zLE':>15}  trend")
print("-" * 70)
for r in sorted(sweep_results, key=lambda x: x["fraction"]):
    print(f"{r['q']:>12.1f} {r['fraction']*100:>9.0f}% "
          f"{r['tip_zLE_history'][-1]:>15.3f}  {r['trend']}")

print("\n" + "=" * 70)
print("SWEEP COMPLETE")
print("=" * 70)
print("Next step: narrow Q_FRACTIONS_TO_TEST around wherever the trend")
print("flips from converging to diverging, and re-run with more")
print("SCREENING_ITERATIONS at those specific points to pin down the")
print("divergence boundary more precisely.")
print(f"\nTo start a completely fresh sweep later, delete {CHECKPOINT_FILE}")
print("first -- otherwise completed conditions will be skipped.")

# ============================================================
# PLOTS
# ============================================================

try:
    import matplotlib
    matplotlib.use("Agg")  # headless -- saves PNG files, no display window needed
    import matplotlib.pyplot as plt

    sorted_results = sorted(sweep_results, key=lambda x: x["fraction"])

    # Plot 1: tip displacement vs iteration, one line per condition
    fig1, ax1 = plt.subplots(figsize=(8, 5))
    for r in sorted_results:
        ax1.plot(range(1, len(r["tip_zLE_history"]) + 1), r["tip_zLE_history"],
                  marker="o", label=f"{r['fraction']*100:.0f}% cruise")
    ax1.set_xlabel("Iteration")
    ax1.set_ylabel("Tip zLE displacement (m)")
    ax1.set_title("Tip displacement vs iteration, by dynamic pressure")
    ax1.legend()
    ax1.grid(True, alpha=0.3)
    plot1_path = os.path.join(BASE_DIR, "plot_tip_displacement_vs_iteration.png")
    fig1.savefig(plot1_path, dpi=150, bbox_inches="tight")
    print(f"\nSaved: {plot1_path}")

    # Plot 2: final tip displacement vs dynamic pressure (the classic
    # divergence plot -- deflection should grow sharply as q approaches
    # the critical divergence pressure)
    fig2, ax2 = plt.subplots(figsize=(8, 5))
    qs = [r["q"] for r in sorted_results]
    finals = [r["tip_zLE_history"][-1] for r in sorted_results if r["tip_zLE_history"]]
    ax2.plot(qs, finals, marker="o", color="tab:red")
    ax2.set_xlabel("Dynamic pressure q (Pa)")
    ax2.set_ylabel("Final tip zLE displacement (m)")
    ax2.set_title("Final tip displacement vs dynamic pressure")
    ax2.grid(True, alpha=0.3)
    plot2_path = os.path.join(BASE_DIR, "plot_final_displacement_vs_q.png")
    fig2.savefig(plot2_path, dpi=150, bbox_inches="tight")
    print(f"Saved: {plot2_path}")

except Exception as e:
    print(f"\nPlotting failed with an unexpected error: {e} -- "
          "this does not affect the sweep results themselves, only the plots.")