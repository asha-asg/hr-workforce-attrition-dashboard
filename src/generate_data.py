"""Generate 100% synthetic, strictly non-personal HR workforce records.

Produces data/raw/hr_workforce_raw.csv (1,500 unique employees plus controlled
cleaning issues: duplicate rows, whitespace/casing drift, and missing survey scores)
so notebooks/01_hr_data_cleaning.ipynb performs authentic data hygiene before
exporting data/processed/hr_workforce_clean.csv.

Contains ZERO names, emails, phones, addresses, DOBs, or demographic attributes.
"""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

SEED = 202604
PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_ROOT / "data" / "raw"
N_EMPLOYEES = 1500

DEPARTMENTS = ["Engineering", "Sales", "Operations", "Customer Support", "Finance", "Human Resources"]
DEPT_WEIGHTS = [0.24, 0.21, 0.20, 0.17, 0.10, 0.08]
ROLE_LEVELS = ["Entry", "Mid", "Senior", "Lead"]
ROLE_WEIGHTS = [0.28, 0.38, 0.24, 0.10]
COMMUTE_BUCKETS = ["0-5 km", "6-15 km", "16-30 km", "30+ km"]
COMMUTE_WEIGHTS = [0.30, 0.34, 0.22, 0.14]

ROLE_TO_BAND = {"Entry": "Band 1", "Mid": "Band 2", "Senior": "Band 3", "Lead": "Band 4"}
BAND_COMP_RANGE = {
    "Band 1": (2800, 4200),
    "Band 2": (4300, 6500),
    "Band 3": (6800, 9600),
    "Band 4": (9800, 13800),
}


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    rng = np.random.default_rng(SEED)

    emp_ids = [f"EMP-{i:04d}" for i in range(1, N_EMPLOYEES + 1)]
    departments = rng.choice(DEPARTMENTS, size=N_EMPLOYEES, p=DEPT_WEIGHTS)
    role_levels = rng.choice(ROLE_LEVELS, size=N_EMPLOYEES, p=ROLE_WEIGHTS)
    salary_bands = np.array([ROLE_TO_BAND[r] for r in role_levels])
    monthly_comp = np.array(
        [
            round(float(rng.uniform(*BAND_COMP_RANGE[b])), 0)
            for b in salary_bands
        ]
    )

    # Tenure increases reasonably with role level
    tenure_years = np.zeros(N_EMPLOYEES, dtype=float)
    for i, lvl in enumerate(role_levels):
        if lvl == "Entry":
            tenure_years[i] = round(float(np.clip(rng.gamma(1.6, 1.0), 0.2, 5.0)), 1)
        elif lvl == "Mid":
            tenure_years[i] = round(float(np.clip(rng.gamma(2.5, 1.5), 0.5, 10.0)), 1)
        elif lvl == "Senior":
            tenure_years[i] = round(float(np.clip(rng.gamma(3.4, 2.0), 1.5, 16.0)), 1)
        else:
            tenure_years[i] = round(float(np.clip(rng.gamma(4.2, 2.1), 2.5, 20.0)), 1)

    # Overtime slightly more frequent in Sales, Operations, Customer Support
    ot_probs = np.where(
        np.isin(departments, ["Sales", "Operations", "Customer Support"]),
        0.34,
        0.21,
    )
    overtime_flag = np.where(rng.uniform(0, 1, size=N_EMPLOYEES) < ot_probs, "Yes", "No")
    commute_bucket = rng.choice(COMMUTE_BUCKETS, size=N_EMPLOYEES, p=COMMUTE_WEIGHTS)

    work_life_score = rng.choice([1, 2, 3, 4], size=N_EMPLOYEES, p=[0.11, 0.23, 0.44, 0.22]).astype(float)
    satisfaction_score = rng.choice([1, 2, 3, 4], size=N_EMPLOYEES, p=[0.13, 0.22, 0.40, 0.25]).astype(float)

    # Operational logistic attrition model driven by overtime, satisfaction, WLB, commute, band, dept
    logit = (
        -2.20
        + np.where(overtime_flag == "Yes", 1.25, -0.30)
        + np.where(work_life_score == 1, 0.90, np.where(work_life_score == 2, 0.35, -0.25))
        + np.where(satisfaction_score == 1, 1.05, np.where(satisfaction_score == 2, 0.45, -0.30))
        + np.where(commute_bucket == "30+ km", 0.65, np.where(commute_bucket == "16-30 km", 0.25, -0.10))
        + np.where(salary_bands == "Band 1", 0.55, np.where(salary_bands == "Band 2", 0.15, -0.35))
        + np.where(tenure_years < 1.5, 0.55, np.where(tenure_years >= 6.0, -0.45, 0.0))
        + np.where(np.isin(departments, ["Sales", "Customer Support"]), 0.35, 0.0)
    )
    attr_prob = 1.0 / (1.0 + np.exp(-logit))
    attr_bin = (rng.uniform(0, 1, size=N_EMPLOYEES) < attr_prob).astype(int)
    attrition_status = np.where(attr_bin == 1, "Left", "Active")

    df = pd.DataFrame(
        {
            "employee_id": emp_ids,
            "department": departments,
            "role_level": role_levels,
            "tenure_years": tenure_years,
            "salary_band": salary_bands,
            "monthly_comp": monthly_comp,
            "overtime_flag": overtime_flag,
            "commute_distance_bucket": commute_bucket,
            "work_life_score": work_life_score,
            "satisfaction_score": satisfaction_score,
            "attrition_flag": attr_bin,
            "attrition_status": attrition_status,
        }
    )

    # Inject controlled raw-data quality issues for the cleaning notebook to resolve
    miss_wlb = rng.choice(N_EMPLOYEES, size=24, replace=False)
    miss_sat = rng.choice(N_EMPLOYEES, size=31, replace=False)
    df.loc[miss_wlb, "work_life_score"] = np.nan
    df.loc[miss_sat, "satisfaction_score"] = np.nan

    # Whitespace / casing drift on 18 rows
    drift_idx = rng.choice(N_EMPLOYEES, size=18, replace=False)
    df.loc[drift_idx[:9], "overtime_flag"] = df.loc[drift_idx[:9], "overtime_flag"].str.lower() + " "
    df.loc[drift_idx[9:], "department"] = " " + df.loc[drift_idx[9:], "department"].str.strip()

    # Append 15 exact duplicate rows
    dups = df.sample(n=15, random_state=SEED)
    raw_df = pd.concat([df, dups], ignore_index=True)

    out_path = RAW_DIR / "hr_workforce_raw.csv"
    raw_df.to_csv(out_path, index=False)
    print(f"Generated raw HR dataset: {len(raw_df):,} rows (includes 15 duplicates, 55 missing survey cells, 18 whitespace/case drifts).")


if __name__ == "__main__":
    main()
