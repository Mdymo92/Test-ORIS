"""
ORIS Technical Exercise - Junior Data Analyst 2026

Run this script to:
  1. Compute all answers (Q1, Q2, Q3)
  2. Print results to the terminal
  3. Auto-generate oris_dashboard.html with real data injected

Usage:
    python oris_analysis.py
"""

import json
import sys
import math
import pandas as pd

# Force UTF-8 output on Windows terminals when possible
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BAR_CHAR = "#"

PATH = "ORIS_Technical_Exercise_-_Junior_Data_Analyst__2026_.xlsx"


def json_converter(obj):
    """
    Convert pandas / numpy scalar types into native Python types
    so json.dumps can serialize them.
    """
    # pandas / numpy integers
    if hasattr(obj, "item"):
        try:
            return obj.item()
        except Exception:
            pass

    # NaN / NA fallback
    try:
        if pd.isna(obj):
            return None
    except Exception:
        pass

    # Last-resort float cleanup
    if isinstance(obj, float) and (math.isnan(obj) or math.isinf(obj)):
        return None

    raise TypeError(f"Object of type {type(obj).__name__} is not JSON serializable")


# ─────────────────────────────────────────────────────────────────────────────
# LOAD DATA
# ─────────────────────────────────────────────────────────────────────────────
workspaces        = pd.read_excel(PATH, sheet_name="workspaces")
projects          = pd.read_excel(PATH, sheet_name="projects")
project_materials = pd.read_excel(PATH, sheet_name="project_materials")
material_types    = pd.read_excel(PATH, sheet_name="material_types")
transport_types   = pd.read_excel(PATH, sheet_name="transport_types")
operations        = pd.read_excel(PATH, sheet_name="operations")

# ─────────────────────────────────────────────────────────────────────────────
# FIX: Excel UUID precision loss
# Excel truncates large hex values, causing the last character(s) of some
# id_project values in project_materials to be wrong.
# For any row whose id_project is not in the projects table, find the real
# project by matching the longest common prefix.
# ─────────────────────────────────────────────────────────────────────────────
valid_project_ids = set(projects["id"].tolist())

def _fix_project_id(pid):
    if pid in valid_project_ids:
        return pid
    # Try shortening from the right until we find a unique prefix match
    for trim in range(1, 5):
        prefix = pid[:-trim]
        matches = [v for v in valid_project_ids if v.startswith(prefix)]
        if len(matches) == 1:
            return matches[0]
    return pid  # unchanged if no unique match found

project_materials["id_project"] = project_materials["id_project"].apply(_fix_project_id)
orphan_count = (~project_materials["id_project"].isin(valid_project_ids)).sum()
if orphan_count:
    print(f"[WARNING] {orphan_count} rows in project_materials still have unresolved id_project after UUID fix.")


# =============================================================================
# QUESTION 1 — Total cost & CO2 for Gulf Union Engineering (A4 phase)
#   cost_A4 = quantity_material x distance_to_supplier x cost_per_km
#   co2_A4  = quantity_material x distance_to_supplier x co2_per_km
# =============================================================================
gulf_ws_id = workspaces.loc[workspaces["label"] == "Gulf Union Engineering", "id"].values[0]
gulf_ids   = projects.loc[projects["workspace_id"] == gulf_ws_id, "id"].tolist()

gulf_pm = project_materials[project_materials["id_project"].isin(gulf_ids)].copy()
gulf_a4 = gulf_pm.merge(transport_types, left_on="id_transport_type", right_on="id")
gulf_a4["a4_cost"] = gulf_a4["quantity_material"] * gulf_a4["distance_to_supplier"] * gulf_a4["cost_per_km"]
gulf_a4["a4_co2"]  = gulf_a4["quantity_material"] * gulf_a4["distance_to_supplier"] * gulf_a4["co2_per_km"]

gulf_detail = gulf_a4.merge(
    projects[["id", "label"]], left_on="id_project", right_on="id", suffixes=("", "_proj")
)

q1_total_cost = float(gulf_a4["a4_cost"].sum())
q1_total_co2  = float(gulf_a4["a4_co2"].sum())
q1_total_qty  = int(gulf_a4["quantity_material"].sum())

q1_rows = [
    {
        "project":   str(r["label_proj"]),
        "qty":       int(r["quantity_material"]),
        "distance":  int(r["distance_to_supplier"]),
        "transport": str(r["label"]),
        "cost":      round(float(r["a4_cost"]), 2),
        "co2":       round(float(r["a4_co2"]), 2),
    }
    for _, r in gulf_detail.iterrows()
]

# Aggregated by project for charts (donut + bar)
q1_by_project_df = gulf_detail.groupby("label_proj").agg(
    cost=("a4_cost", "sum"),
    co2=("a4_co2", "sum"),
    qty=("quantity_material", "sum"),
).reset_index()
q1_by_project = [
    {
        "project": str(r["label_proj"]),
        "cost":    round(float(r["cost"]), 2),
        "co2":     round(float(r["co2"]), 2),
        "qty":     int(r["qty"]),
    }
    for _, r in q1_by_project_df.iterrows()
]

print("=" * 65)
print("QUESTION 1 — Gulf Union Engineering | A4 Phase (Transportation)")
print("=" * 65)
print(f"  Total A4 Cost : {q1_total_cost:>15,.2f} EUR")
print(f"  Total A4 CO2  : {q1_total_co2:>15,.2f} kgCO2eq")
for r in q1_rows:
    print(
        f"  {r['project']:<30}  Qty={r['qty']:>6}T  Dist={r['distance']:>4}km  "
        f"Cost={r['cost']:>12,.2f} EUR  CO2={r['co2']:>12,.2f}"
    )
print()


# =============================================================================
# QUESTION 2 — Average number of materials per project
# =============================================================================
mats_per_proj = (
    project_materials.groupby("id_project").size()
    .reset_index(name="count")
    .merge(projects[["id", "label", "project_type"]], left_on="id_project", right_on="id")
    .sort_values("count", ascending=False)
)

q2_avg   = round(float(mats_per_proj["count"].mean()), 2)
q2_max   = int(mats_per_proj["count"].max())
q2_total = int(mats_per_proj["count"].sum())
q2_above = int((mats_per_proj["count"] >= q2_avg).sum())

q2_data = [
    {"label": str(r["label"]), "count": int(r["count"]), "type": str(r["project_type"])}
    for _, r in mats_per_proj.iterrows()
]

print("=" * 65)
print("QUESTION 2 — Average number of materials per project")
print("=" * 65)
print(f"  Average : {q2_avg} materials / project")
for r in q2_data:
    print(f"  {r['label']:<38} {r['count']:>2}  {BAR_CHAR * r['count']}")
print()


# =============================================================================
# QUESTION 3 — Nairobi Expressway v1 vs v2
#   A1-A3: cost = qty x unit_cost           co2 = qty x unit_co2
#   A4:    cost = qty x dist x cost_per_km  co2 = qty x dist x co2_per_km
#   A5:    cost = qty_op x cost_per_ton     co2 = qty_op x co2_per_ton
# =============================================================================
east_ws_id = workspaces.loc[
    workspaces["label"] == "East Africa Transport Link", "id"
].values[0]

nairobi_ids = projects.loc[
    (projects["workspace_id"] == east_ws_id) & projects["label"].str.contains("Nairobi"), "id"
].tolist()

nairobi_pm = project_materials[project_materials["id_project"].isin(nairobi_ids)].copy()

nairobi_full = (
    nairobi_pm
    .merge(material_types, left_on="id_material_type", right_on="id", suffixes=("", "_mat"))
    .merge(transport_types, left_on="id_transport_type", right_on="id", suffixes=("", "_trans"))
    .merge(projects[["id", "label"]], left_on="id_project", right_on="id", suffixes=("", "_proj"))
)

nairobi_full["a1a3_cost"] = nairobi_full["quantity_material"] * nairobi_full["unit_cost"]
nairobi_full["a1a3_co2"]  = nairobi_full["quantity_material"] * nairobi_full["unit_co2"]
nairobi_full["a4_cost"]   = (
    nairobi_full["quantity_material"] *
    nairobi_full["distance_to_supplier"] *
    nairobi_full["cost_per_km"]
)
nairobi_full["a4_co2"]    = (
    nairobi_full["quantity_material"] *
    nairobi_full["distance_to_supplier"] *
    nairobi_full["co2_per_km"]
)

nairobi_ops = nairobi_pm[nairobi_pm["id_operation"].notna()].copy()
nairobi_ops = (
    nairobi_ops
    .merge(operations, left_on="id_operation", right_on="id", suffixes=("", "_op"))
    .merge(projects[["id", "label"]], left_on="id_project", right_on="id", suffixes=("", "_proj"))
)

nairobi_ops["a5_cost"] = nairobi_ops["quantity_operation"] * nairobi_ops["cost_per_ton"]
nairobi_ops["a5_co2"]  = nairobi_ops["quantity_operation"] * nairobi_ops["co2_per_ton"]

agg = nairobi_full.groupby("label_proj").agg(
    a1a3_cost=("a1a3_cost", "sum"),
    a1a3_co2=("a1a3_co2", "sum"),
    a4_cost=("a4_cost", "sum"),
    a4_co2=("a4_co2", "sum"),
).reset_index()

agg5 = nairobi_ops.groupby("label_proj").agg(
    a5_cost=("a5_cost", "sum"),
    a5_co2=("a5_co2", "sum")
).reset_index()

summary = agg.merge(agg5, on="label_proj", how="left").fillna(0)
summary["total_cost"] = summary["a1a3_cost"] + summary["a4_cost"] + summary["a5_cost"]
summary["total_co2"]  = summary["a1a3_co2"] + summary["a4_co2"] + summary["a5_co2"]

v1 = summary[summary["label_proj"].str.contains("v1")].iloc[0]
v2 = summary[summary["label_proj"].str.contains("v2")].iloc[0]

q3 = {
    "v1": {
        "a1a3_cost": round(float(v1.a1a3_cost), 2),
        "a1a3_co2": round(float(v1.a1a3_co2), 2),
        "a4_cost": round(float(v1.a4_cost), 2),
        "a4_co2": round(float(v1.a4_co2), 2),
        "a5_cost": round(float(v1.a5_cost), 2),
        "a5_co2": round(float(v1.a5_co2), 2),
        "total_cost": round(float(v1.total_cost), 2),
        "total_co2": round(float(v1.total_co2), 2),
    },
    "v2": {
        "a1a3_cost": round(float(v2.a1a3_cost), 2),
        "a1a3_co2": round(float(v2.a1a3_co2), 2),
        "a4_cost": round(float(v2.a4_cost), 2),
        "a4_co2": round(float(v2.a4_co2), 2),
        "a5_cost": round(float(v2.a5_cost), 2),
        "a5_co2": round(float(v2.a5_co2), 2),
        "total_cost": round(float(v2.total_cost), 2),
        "total_co2": round(float(v2.total_co2), 2),
    },
    "diff_cost": round(abs(float(v1.total_cost) - float(v2.total_cost)), 2),
    "diff_co2": round(abs(float(v1.total_co2) - float(v2.total_co2)), 2),
    "pct_cost": round(abs(float(v1.total_cost) - float(v2.total_cost)) / float(v1.total_cost) * 100, 1),
    "pct_co2": round(abs(float(v1.total_co2) - float(v2.total_co2)) / float(v1.total_co2) * 100, 1),
    "winner": "v2" if float(v2.total_cost) < float(v1.total_cost) else "v1",
}

print("=" * 65)
print("QUESTION 3 — Nairobi Expressway v1 vs v2")
print("=" * 65)
for ver, d in [("v1", q3["v1"]), ("v2", q3["v2"])]:
    print(f"\n  > Nairobi Expressway {ver}")
    print(f"    {'Phase':<12} {'Cost (EUR)':>15}  {'CO2 (kgCO2eq)':>18}")
    print(f"    {'-' * 48}")
    for ph, ck, ek in [
        ("A1-A3", "a1a3_cost", "a1a3_co2"),
        ("A4", "a4_cost", "a4_co2"),
        ("A5", "a5_cost", "a5_co2"),
    ]:
        print(f"    {ph:<12} {d[ck]:>15,.2f}  {d[ek]:>18,.2f}")
    print(f"    {'=' * 48}")
    print(f"    {'TOTAL':<12} {d['total_cost']:>15,.2f}  {d['total_co2']:>18,.2f}")

print(f"\n  Recommended: Nairobi Expressway {q3['winner']}")
print(f"  Cost saving : {q3['diff_cost']:,.2f} EUR ({q3['pct_cost']}% cheaper)")
print(f"  CO2 saving  : {q3['diff_co2']:,.2f} kgCO2eq ({q3['pct_co2']}% less emissive)")
print()


# =============================================================================
# BUILD PAYLOAD & GENERATE HTML
# =============================================================================
proj_per_ws = (
    projects[projects["workspace_id"].notna()]
    .groupby("workspace_id").size()
    .reset_index(name="count")
    .merge(workspaces, left_on="workspace_id", right_on="id")
)

# Convert proj_per_ws records to pure Python types
proj_per_ws_records = [
    {
        "label": str(row["label"]),
        "count": int(row["count"]),
    }
    for _, row in proj_per_ws[["label", "count"]].iterrows()
]

# Convert project type counts to pure Python ints
type_counts = {str(k): int(v) for k, v in projects["project_type"].value_counts().to_dict().items()}

# Convert material data to pure Python types
mat_data = [
    {
        "label": str(row["label"]),
        "unit_cost": float(row["unit_cost"]),
        "unit_co2": float(row["unit_co2"]),
    }
    for _, row in material_types[["label", "unit_cost", "unit_co2"]].sort_values("unit_cost").iterrows()
]

payload = {
    "q1": {
        "total_cost": round(q1_total_cost, 2),
        "total_co2": round(q1_total_co2, 2),
        "total_qty": int(q1_total_qty),
        "rows": q1_rows,
        "by_project": q1_by_project,
    },
    "q2": {
        "avg": q2_avg,
        "max": q2_max,
        "total": q2_total,
        "above": q2_above,
        "data": q2_data,
    },
    "q3": q3,
    "bonus": {
        "nb_workspaces": int(len(workspaces)),
        "nb_projects": int(len(projects)),
        "nb_materials": int(len(material_types)),
        "nb_transports": int(len(transport_types)),
        "nb_operations": int(len(operations)),
        "proj_per_ws": proj_per_ws_records,
        "type_counts": type_counts,
        "mat_data": mat_data,
    }
}

DATA_JSON = json.dumps(payload, ensure_ascii=False, default=json_converter)

# HTML template — loaded from oris_template.html, uses __DATA__ as placeholder
with open("oris_template.html", "r", encoding="utf-8") as _f:
    HTML_TEMPLATE = _f.read()


html_out = HTML_TEMPLATE.replace("__DATA__", DATA_JSON)

OUT = "oris_dashboard_Ilyes_Diny.html"
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html_out)

print("=" * 65)
print(f"Dashboard generated -> {OUT}")
print("Open it in a browser — no server or Python needed.")
print("=" * 65)