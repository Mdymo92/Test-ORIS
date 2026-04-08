# ORIS Technical Exercise — Junior Data Analyst 2026

**Candidate:** Ilyes Diny

---

## Overview

This project is a response to the ORIS Junior Data Analyst technical exercise.  
The goal is to read, analyze and visualize construction project data from the ORIS platform for a single user, across multiple workspaces.

ORIS is a platform that helps users track and optimize linear infrastructure projects (roads, bridges, tunnels, etc.) by estimating cost and CO₂ emissions across lifecycle phases.

---

## Project Structure

```
├── ORIS_Technical_Exercise_-_Junior_Data_Analyst__2026_.xlsx   # Source data
├── oris_analysis.py                                             # Main script (calculations + HTML generation)
├── oris_template.html                                           # Dashboard template (HTML/CSS/JS)
└── oris_dashboard_Ilyes_Diny.html                              # Generated dashboard (output)
```

**How the files are linked:**

```
oris_analysis.py  +  oris_template.html  →  oris_dashboard_Ilyes_Diny.html
   (data & logic)      (visual layout)          (final standalone dashboard)
```

---

## Usage

### Requirements

```bash
pip install pandas openpyxl
```

### Run

```bash
python oris_analysis.py
```

This will:
1. Read and clean the Excel data
2. Compute answers to Q1, Q2, Q3
3. Print results to the terminal
4. Generate `oris_dashboard_Ilyes_Diny.html`

Open `oris_dashboard_Ilyes_Diny.html` in any browser — no server needed.

---

## Questions & Answers

### Question 1 — Gulf Union Engineering | A4 Transportation Phase

> What is the estimated total cost and CO₂ emitted by the Gulf Union Engineering workspace for the A4 (transportation) phase?

**Formula:**
- `cost_A4 = quantity_material (T) × distance_to_supplier (km) × cost_per_km`
- `co2_A4  = quantity_material (T) × distance_to_supplier (km) × co2_per_km`

**Results:**

| Metric | Value |
|--------|-------|
| Total A4 Cost | **€4,602,320.19** |
| Total A4 CO₂ | **2,025,579.93 kgCO₂eq** |
| Total Quantity | 19,800 T |

Projects covered: Palm Jumeirah Tunnel, Business Bay Bridge, E11 Highway Widening.

---

### Question 2 — Average Number of Materials per Project

> Propose a chart to visualize the average number of materials per project.

A **horizontal bar chart** is used, with:
- Each bar = one project, sorted by material count (descending)
- A vertical reference line showing the average
- Purple bars = at or above average

**Results:**

| Metric | Value |
|--------|-------|
| Average | **3.41 materials / project** |
| Maximum | 5 (A10 Amsterdam Ring Road, Changi Airport Underpass) |
| Projects ≥ average | 8 / 17 |
| Total material lines | 58 |

---

### Question 3 — Nairobi Expressway v1 vs v2

> In the East Africa Transport Link workspace, compare both versions of Nairobi Expressway to find the most optimized version (cost and CO₂).

**Formula:**
- `A1-A3: cost = qty × unit_cost` / `co2 = qty × unit_co2`
- `A4:    cost = qty × distance × cost_per_km` / `co2 = qty × distance × co2_per_km`
- `A5:    cost = qty_operation × cost_per_ton` / `co2 = qty_operation × co2_per_ton`

**Results:**

| Phase | v1 Cost | v1 CO₂ | v2 Cost | v2 CO₂ |
|-------|---------|--------|---------|--------|
| A1-A3 | €300,750 | 305,354 kg | €830,550 | 370,527 kg |
| A4 | €116,917 | 52,914 kg | €5,111 | 6,814 kg |
| A5 | €25.50 | 0.18 kg | €25.50 | 0.18 kg |
| **TOTAL** | **€417,693** | **358,269 kg** | **€835,686** | **377,341 kg** |

**Recommendation: Nairobi Expressway v1**
- **~50% cheaper** (saves €417,994)
- **5.3% less CO₂** (saves 19,072 kgCO₂eq)

---

### Bonus — Global Dashboard

An interactive dashboard covering all 5 workspaces, 17 projects, and the full dataset with charts for:
- Project distribution by workspace and type
- Material cost and CO₂ intensity
- Transport mode tradeoffs (cost vs CO₂)

---

## Note on Data Quality

The source Excel file contained UUID precision errors in the `id_project` column of `project_materials` — Excel truncated the last hex character(s) of some IDs, silently excluding 18 material rows from joins.

The script detects and corrects these mismatches automatically via prefix matching before any calculation.
