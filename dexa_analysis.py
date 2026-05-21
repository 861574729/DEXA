"""
DEXA Analysis Pipeline — % Change in Body Composition
Adapted from IVGTT pipeline. Reads Excel from Rawdata/, generates bar charts.
"""
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy import stats
import openpyxl
import glob
import re
import os

# ── Configuration ──────────────────────────────────────────────────────────
OUTPUT_DIR = r"C:\AI\projects\DEXA\figure"
RAWDATA_DIR = r"C:\AI\projects\DEXA\Rawdata"

STUDY_ID = None
BASELINE_DATE = None
TREATMENT_DATE = None

# Metrics to analyze: (label, baseline_col, treatment_col, is_derived)
# 0-indexed openpyxl columns: 4=FatMass, 5=LeanMass, 6=TotalMass base
#                             11=FatMass, 12=LeanMass, 13=TotalMass treat
DEXA_METRICS = [
    ("Fat Mass", "fat_mass"),
    ("Lean Mass", "lean_mass"),
    ("%Fat", "pct_fat"),
    ("%Lean", "pct_lean"),
]

GROUP_COLORS = {
    "Vehicle": "#377eb8",
    "Sema": "#ff7f00",
    "JKL-010": "#4daf4a",
    "JKL-010+Sema": "#984ea3",
}
DEFAULT_COLORS = ["#377eb8", "#ff7f00", "#4daf4a", "#984ea3",
                  "#a65628", "#f781bf", "#999999", "#e41a1c"]

GROUP_ORDER = []
raw_data = []
groups_data = {}
STAT_RESULTS = {}

# ── Plotting setup ─────────────────────────────────────────────────────────
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.size": 9,
    "axes.titlesize": 11,
    "axes.labelsize": 10,
    "legend.fontsize": 8,
    "figure.dpi": 150,
    "savefig.dpi": 150,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.15,
})


# ── Excel data loading ─────────────────────────────────────────────────────
def find_data_file():
    candidates = []
    for ext in ("*.xlsx", "*.xlsm"):
        candidates.extend(glob.glob(os.path.join(RAWDATA_DIR, ext)))
    candidates = list(set(p for p in candidates if not os.path.basename(p).startswith("~$")))
    if not candidates:
        raise FileNotFoundError(f"No .xlsx or .xlsm file found in {RAWDATA_DIR}")
    if len(candidates) > 1:
        print(f"  Warning: Multiple Excel files, using: {os.path.basename(candidates[0])}")
    return candidates[0]


def clean_group_name(raw_name):
    if not raw_name:
        return "Unknown"
    cleaned = re.sub(r"^\d+\s*\n\s*", "", raw_name)
    cleaned = re.sub(r"\s*\n\s*", "", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned


def _find_data_rows(ws):
    """Find contiguous block of animal data rows in DEXA sheet."""
    start = None
    for row in range(1, ws.max_row + 1):
        id_val = ws.cell(row=row, column=2).value
        if id_val is not None and str(id_val).strip():
            # Check this looks like an animal ID (not "Animal ID" header)
            if str(id_val).strip() not in ("Animal ID", "Region", "Group"):
                start = row
                break
    if start is None:
        raise ValueError("Could not find data start row in DEXA sheet.")
    end = start
    for row in range(start + 1, ws.max_row + 1):
        id_val = ws.cell(row=row, column=2).value
        if id_val is None or str(id_val).strip() == "":
            break
        end = row
    return start, end


def parse_dexa_sheet(filepath):
    """Parse the DEXA sheet and return (raw_data, baseline_date, treatment_date, study_id)."""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    if "DEXA" not in wb.sheetnames:
        raise ValueError(f"Sheet 'DEXA' not found. Available: {wb.sheetnames}")
    ws = wb["DEXA"]

    # Extract dates from row 4 header (0-indexed row 3)
    baseline_date = None
    treatment_date = None
    for col in [4, 5, 6]:
        header = str(ws.cell(row=4, column=col).value or "")
        m = re.search(r"Conducted on (\d{4}/\d{2}/\d{2})", header)
        if m:
            day_m = re.search(r"Study Day ([-\d]+)", header)
            day_str = f" (Day {day_m.group(1)})" if day_m else ""
            baseline_date = f"{m.group(1)}{day_str}"
            break
    for col in [11, 12, 13]:
        header = str(ws.cell(row=4, column=col).value or "")
        m = re.search(r"Conducted on (\d{4}/\d{2}/\d{2})", header)
        if m:
            day_m = re.search(r"Study Day ([-\d]+)", header)
            day_str = f" (Day {day_m.group(1)})" if day_m else ""
            treatment_date = f"{m.group(1)}{day_str}"
            break

    if not baseline_date:
        print("  Warning: Could not extract baseline date")
        baseline_date = "Unknown"
    if not treatment_date:
        print("  Warning: Could not extract treatment date")
        treatment_date = "Unknown"

    basename = os.path.splitext(os.path.basename(filepath))[0]
    study_id = basename.split("-")[0] if "-" in basename else basename

    data_start, data_end = _find_data_rows(ws)

    raw_data = []
    current_group_raw = None

    # Columns (1-indexed openpyxl):
    # 1=Group, 2=AnimalID, 3=Cage
    # 5=FatMass_base, 6=LeanMass_base, 7=TotalMass_base
    # 12=FatMass_treat, 13=LeanMass_treat, 14=TotalMass_treat
    for row_idx in range(data_start, data_end + 1):
        group_cell = ws.cell(row=row_idx, column=1).value
        if group_cell is not None and str(group_cell).strip():
            current_group_raw = str(group_cell).strip()
        group_display = clean_group_name(current_group_raw)

        animal_id = str(ws.cell(row=row_idx, column=2).value or "").strip()
        if not animal_id:
            continue
        cage = str(ws.cell(row=row_idx, column=3).value or "").strip()

        # Read raw values (baseline: cols 5,6,7; treatment: cols 12,13,14)
        fat_base = float(ws.cell(row=row_idx, column=5).value or 0)
        lean_base = float(ws.cell(row=row_idx, column=6).value or 0)
        total_base = float(ws.cell(row=row_idx, column=7).value or 0)
        fat_treat = float(ws.cell(row=row_idx, column=12).value or 0)
        lean_treat = float(ws.cell(row=row_idx, column=13).value or 0)
        total_treat = float(ws.cell(row=row_idx, column=14).value or 0)

        # Derived: %Fat, %Lean
        pct_fat_base = fat_base / total_base * 100 if total_base else 0
        pct_lean_base = lean_base / total_base * 100 if total_base else 0
        pct_fat_treat = fat_treat / total_treat * 100 if total_treat else 0
        pct_lean_treat = lean_treat / total_treat * 100 if total_treat else 0

        # % Changes
        pct_fat_mass = (fat_treat - fat_base) / fat_base * 100 if fat_base else 0
        pct_lean_mass = (lean_treat - lean_base) / lean_base * 100 if lean_base else 0
        pct_pct_fat = (pct_fat_treat - pct_fat_base) / pct_fat_base * 100 if pct_fat_base else 0
        pct_pct_lean = (pct_lean_treat - pct_lean_base) / pct_lean_base * 100 if pct_lean_base else 0

        raw_data.append({
            "group": group_display,
            "id": animal_id,
            "cage": cage,
            "fat_base": fat_base, "fat_treat": fat_treat,
            "lean_base": lean_base, "lean_treat": lean_treat,
            "total_base": total_base, "total_treat": total_treat,
            "pct_fat_base": pct_fat_base, "pct_fat_treat": pct_fat_treat,
            "pct_lean_base": pct_lean_base, "pct_lean_treat": pct_lean_treat,
            "pct_fat_mass": pct_fat_mass,
            "pct_lean_mass": pct_lean_mass,
            "pct_pct_fat": pct_pct_fat,
            "pct_pct_lean": pct_pct_lean,
        })

    wb.close()
    return raw_data, baseline_date, treatment_date, study_id


# ── Statistics ─────────────────────────────────────────────────────────────
def pvalue_stars(p):
    if p < 0.001:
        return "***"
    elif p < 0.01:
        return "**"
    elif p < 0.05:
        return "*"
    return "ns"


def group_summary(data_list, key):
    vals = [d[key] for d in data_list]
    return {"mean": np.mean(vals), "sd": np.std(vals, ddof=1),
            "sem": np.std(vals, ddof=1) / np.sqrt(len(vals)), "n": len(vals)}


def build_groups_data(data_list, group_order):
    gd = {}
    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    for g in group_order:
        members = [d for d in data_list if d["group"] == g]
        gd[g] = {"members": members, "n": len(members)}
        for k in pct_keys:
            gd[g][k] = group_summary(members, k)
    return gd


def compute_stats():
    results = {}
    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    vehicle_members = groups_data["Vehicle"]["members"]

    for g in GROUP_ORDER:
        members = groups_data[g]["members"]
        results[g] = {}
        for k in pct_keys:
            vals = [d[k] for d in members]
            t_stat, p_val = stats.ttest_1samp(vals, 0)
            results[g][f"{k}_1s"] = {"p": p_val, "label": f"{g} {k} vs 0"}

    for g in GROUP_ORDER:
        if g == "Vehicle":
            continue
        members = groups_data[g]["members"]
        for k in pct_keys:
            veh_vals = [d[k] for d in vehicle_members]
            grp_vals = [d[k] for d in members]
            t_stat, p_val = stats.ttest_ind(grp_vals, veh_vals, equal_var=False)
            results[g][f"{k}_vv"] = {"p": p_val, "label": f"{g} vs Veh {k}"}

    return results


def compute_and_inject_stats():
    global STAT_RESULTS
    STAT_RESULTS = compute_stats()
    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    for g in GROUP_ORDER:
        for k in pct_keys:
            groups_data[g][f"{k}_pval"] = STAT_RESULTS[g][f"{k}_1s"]["p"]
    for g in GROUP_ORDER:
        if g == "Vehicle":
            continue
        for k in pct_keys:
            groups_data[g][f"{k}_pval_vv"] = STAT_RESULTS[g][f"{k}_vv"]["p"]


# ── Figure 1: Individual % Change bar charts (1×4) ────────────────────────
def plot_pct_change_bars():
    fig, axes = plt.subplots(1, 4, figsize=(20, 5.5))
    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    titles = ["% Change in Fat Mass", "% Change in Lean Mass",
              "% Change in %Fat", "% Change in %Lean"]
    bar_width = 0.45
    x = np.arange(len(GROUP_ORDER))

    for col, (key, title) in enumerate(zip(pct_keys, titles)):
        ax = axes[col]
        means = np.array([groups_data[g][key]["mean"] for g in GROUP_ORDER])
        sems = np.array([groups_data[g][key]["sem"] for g in GROUP_ORDER])
        colors = [GROUP_COLORS[g] for g in GROUP_ORDER]

        ax.bar(x, means, bar_width, yerr=sems, capsize=6,
               color=colors, alpha=0.85, edgecolor="white", linewidth=0.8)
        ax.axhline(y=0, color="black", linewidth=0.8)

        data_max = max(means + sems)
        data_min = min(means - sems)
        y_span = max(abs(data_max), abs(data_min)) * 2 + 0.01
        y_buffer = y_span * 0.06
        tracked_max = max(0, data_max)
        tracked_min = min(0, data_min)

        # Vs-0 stars
        for i, g in enumerate(GROUP_ORDER):
            p_val = groups_data[g][f"{key}_pval"]
            stars = pvalue_stars(p_val)
            if stars == "ns":
                continue
            sign = 1 if means[i] > 0 else -1
            y_pos = means[i] + sign * (sems[i] + y_buffer * 1.5)
            ax.text(x[i], y_pos, stars, ha="center",
                    va="bottom" if sign > 0 else "top",
                    fontsize=8, fontweight="bold")
            if y_pos > 0:
                tracked_max = max(tracked_max, y_pos + y_buffer)
            else:
                tracked_min = min(tracked_min, y_pos - y_buffer)

        # Between-group brackets (vs Vehicle)
        bracket_level = 0
        for i, g in enumerate(GROUP_ORDER):
            if g == "Vehicle":
                continue
            p_val = groups_data[g].get(f"{key}_pval_vv", 1.0)
            stars = pvalue_stars(p_val)
            if stars == "ns":
                continue
            top_y = max(means[0] + sems[0], means[i] + sems[i])
            h = y_buffer * (4 + bracket_level * 1.8)
            bracket_y = top_y + h
            ax.plot([x[0], x[0], x[i], x[i]],
                    [bracket_y, bracket_y + y_buffer * 0.3,
                     bracket_y + y_buffer * 0.3, bracket_y],
                    lw=1.0, color="gray", clip_on=False)
            ax.text((x[0] + x[i]) / 2, bracket_y + y_buffer * 0.35,
                    stars, ha="center", va="bottom",
                    fontsize=7, fontweight="bold", color="gray")
            tracked_max = max(tracked_max, bracket_y + y_buffer * 0.8)
            bracket_level += 1

        margin = y_span * 0.12
        ax.set_ylim(tracked_min - margin, tracked_max + margin)
        ax.set_xticks(x)
        ax.set_xticklabels(GROUP_ORDER, fontsize=8)
        ax.set_title(title, fontsize=10)
        if col == 0:
            ax.set_ylabel("% Change from Baseline  (±SEM)")

    fig.suptitle(
        f"{STUDY_ID}: DEXA Body Composition — % Change from Baseline\n"
        "* p<0.05, ** p<0.01, *** p<0.001 vs 0 (black) | vs Vehicle (gray brackets)",
        fontsize=11, fontweight="bold")
    fig.tight_layout(rect=[0, 0.02, 1, 0.90])
    _save_fig(fig, "fig1_dexa_pct_change.png")


# ── Figure 2: Grouped % Change summary ─────────────────────────────────────
def plot_pct_change_summary():
    fig, ax = plt.subplots(figsize=(14, 6))
    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    pct_labels = ["Fat Mass", "Lean Mass", "%Fat", "%Lean"]
    bar_width = 0.18
    x = np.arange(len(pct_keys))

    tracked_max = 0
    tracked_min = 0

    for i, g in enumerate(GROUP_ORDER):
        means = [groups_data[g][k]["mean"] for k in pct_keys]
        sems = [groups_data[g][k]["sem"] for k in pct_keys]
        offset = (i - 1.5) * bar_width
        ax.bar(x + offset, means, bar_width, yerr=sems, capsize=3,
               color=GROUP_COLORS[g], alpha=0.85, label=g, edgecolor="white")

        for j, k in enumerate(pct_keys):
            val = means[j]
            tracked_max = max(tracked_max, val + sems[j])
            tracked_min = min(tracked_min, val - sems[j])

    y_span = max(abs(tracked_max), abs(tracked_min)) * 2 + 0.01
    y_buffer = y_span * 0.05

    for i, g in enumerate(GROUP_ORDER):
        means = [groups_data[g][k]["mean"] for k in pct_keys]
        sems = [groups_data[g][k]["sem"] for k in pct_keys]
        offset = (i - 1.5) * bar_width

        for j, k in enumerate(pct_keys):
            p_val = groups_data[g][f"{k}_pval"]
            stars = pvalue_stars(p_val)
            if stars == "ns":
                continue
            val = means[j]
            sem = sems[j]
            sign = 1 if val > 0 else -1
            y_pos = val + sign * (sem + y_buffer * 1.5)
            ax.text(x[j] + offset, y_pos, stars, ha="center",
                    va="bottom" if sign > 0 else "top",
                    fontsize=6, fontweight="bold")
            if y_pos > 0:
                tracked_max = max(tracked_max, y_pos + y_buffer)
            else:
                tracked_min = min(tracked_min, y_pos - y_buffer)

    ax.axhline(y=0, color="black", linewidth=0.8)
    ax.set_xticks(x)
    ax.set_xticklabels(pct_labels, fontsize=9)
    ax.set_ylabel("% Change from Baseline  (±SEM)")

    margin = y_span * 0.15
    ax.set_ylim(tracked_min - margin, tracked_max + margin)

    ax.set_title(
        f"{STUDY_ID}: DEXA % Change in Body Composition (Treatment vs Baseline)\n"
        "* p<0.05, ** p<0.01, *** p<0.001 vs 0",
        fontweight="bold", fontsize=11)
    ax.legend(fontsize=9, ncol=4, loc="upper left")
    fig.tight_layout()
    _save_fig(fig, "fig2_dexa_summary.png")


# ── Helpers ─────────────────────────────────────────────────────────────────
def _save_fig(fig, name):
    path = os.path.join(OUTPUT_DIR, name)
    fig.savefig(path, dpi=150, bbox_inches="tight", pad_inches=0.15,
                facecolor="white", edgecolor="none")
    plt.close(fig)
    print(f"  Saved: {name}")


# ── Report ─────────────────────────────────────────────────────────────────
def generate_report():
    lines = []
    lines.append(f"# DEXA Analysis Report — {STUDY_ID}")
    lines.append(f"## Jikang Study — KBI202601003")
    lines.append("")
    lines.append(f"- **Baseline:** {BASELINE_DATE}")
    lines.append(f"- **Treatment:** {TREATMENT_DATE}")
    lines.append("")
    lines.append("## Groups")
    for g in GROUP_ORDER:
        members = groups_data[g]["members"]
        ids = ", ".join(d["id"] for d in members)
        lines.append(f"- **{g}** (n={len(members)}): {ids}")
    lines.append("")

    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    pct_labels = ["Fat Mass %", "Lean Mass %", "%Fat %", "%Lean %"]

    lines.append("## % Change Summary (Treatment vs Baseline)")
    lines.append("| Group | " + " | ".join(pct_labels) + " |")
    lines.append("|-------|" + "|".join(["---------"] * len(pct_labels)) + "|")
    for g in GROUP_ORDER:
        vals = []
        for k, lbl in zip(pct_keys, pct_labels):
            m = groups_data[g][k]
            pv = STAT_RESULTS[g][f"{k}_1s"]["p"]
            s = pvalue_stars(pv)
            ss = f" {s}" if s != "ns" else ""
            vals.append(f"{m['mean']:.1f}% ± {m['sem']:.1f}%{ss}")
        lines.append(f"| {g} | " + " | ".join(vals) + " |")
    lines.append("")
    lines.append("*注: * p<0.05, ** p<0.01, *** p<0.001 vs 0 (单样本t检验)*")
    lines.append("")

    # Between-group
    lines.append("## Between-Group % Change (vs Vehicle)")
    lines.append("| Group | " + " | ".join(pct_labels) + " |")
    lines.append("|-------|" + "|".join(["---------"] * len(pct_labels)) + "|")
    for g in GROUP_ORDER:
        if g == "Vehicle":
            continue
        vals = []
        for k in pct_keys:
            pv = STAT_RESULTS[g][f"{k}_vv"]["p"]
            s = pvalue_stars(pv)
            ss = f" {s}" if s != "ns" else ""
            vals.append(f"p={pv:.4f}{ss}")
        lines.append(f"| {g} | " + " | ".join(vals) + " |")
    lines.append("")

    # Individual data
    lines.append("## Individual Animal Data")
    for g in GROUP_ORDER:
        lines.append(f"### {g}")
        lines.append("| ID | Cage | Fat Base | Fat Treat | Lean Base | Lean Treat | "
                      "FatMass %Ch | LeanMass %Ch | %Fat %Ch | %Lean %Ch |")
        lines.append("|----|------|----------|-----------|-----------|------------|"
                      "------------|-------------|---------|----------|")
        for d in groups_data[g]["members"]:
            lines.append(
                f"| {d['id']} | {d['cage']} | "
                f"{d['fat_base']:.1f} | {d['fat_treat']:.1f} | "
                f"{d['lean_base']:.1f} | {d['lean_treat']:.1f} | "
                f"{d['pct_fat_mass']:.1f} | {d['pct_lean_mass']:.1f} | "
                f"{d['pct_pct_fat']:.1f} | {d['pct_pct_lean']:.1f} |")
        lines.append("")

    lines.append("## Figures")
    lines.append("- fig1_dexa_pct_change.png — % Change bar charts (4 metrics) with significance")
    lines.append("- fig2_dexa_summary.png — Grouped % Change summary with significance")

    report_path = os.path.join(OUTPUT_DIR, "DEXA_Report.md")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"  Report saved: DEXA_Report.md")


# ── Main ───────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    filepath = find_data_file()
    print(f"DEXA Analysis")
    print(f"Reading: {os.path.basename(filepath)}")
    raw_data, BASELINE_DATE, TREATMENT_DATE, STUDY_ID = parse_dexa_sheet(filepath)

    GROUP_ORDER = []
    for d in raw_data:
        if d["group"] not in GROUP_ORDER:
            GROUP_ORDER.append(d["group"])

    for i, g in enumerate(GROUP_ORDER):
        if g not in GROUP_COLORS:
            GROUP_COLORS[g] = DEFAULT_COLORS[i % len(DEFAULT_COLORS)]

    groups_data = build_groups_data(raw_data, GROUP_ORDER)
    compute_and_inject_stats()

    print(f"Study: {STUDY_ID}")
    print(f"Groups: {', '.join(GROUP_ORDER)} ({len(raw_data)} animals)")
    print(f"Baseline: {BASELINE_DATE}")
    print(f"Treatment: {TREATMENT_DATE}")
    print()

    print("Generating figures...")
    plot_pct_change_bars()
    plot_pct_change_summary()

    print()
    print("Generating report...")
    generate_report()

    print()
    print("Done! All outputs in:", OUTPUT_DIR)

    print("\n" + "=" * 60)
    print("KEY FINDINGS (% Change, Mean ± SEM)")
    print("=" * 60)
    pct_keys = ["pct_fat_mass", "pct_lean_mass", "pct_pct_fat", "pct_pct_lean"]
    pct_labels = ["Fat Mass", "Lean Mass", "%Fat", "%Lean"]
    for g in GROUP_ORDER:
        print(f"  {g}:")
        for k, lbl in zip(pct_keys, pct_labels):
            m = groups_data[g][k]
            pv = STAT_RESULTS[g][f"{k}_1s"]["p"]
            s = pvalue_stars(pv)
            print(f"    {lbl}: {m['mean']:6.1f}% ± {m['sem']:5.1f}%  (p={pv:.4f} {s})")

    print("\n" + "-" * 60)
    print("BETWEEN-GROUP (vs Vehicle):")
    for g in GROUP_ORDER:
        if g == "Vehicle":
            continue
        print(f"  {g} vs Vehicle:")
        for k, lbl in zip(pct_keys, pct_labels):
            pv = STAT_RESULTS[g][f"{k}_vv"]["p"]
            s = pvalue_stars(pv)
            print(f"    {lbl}: p={pv:.4f} {s}")
