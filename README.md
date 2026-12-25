# HR Workforce Attrition Dashboard

A privacy-first, beginner-to-intermediate Data Analyst portfolio project exploring **1,500 synthetic anonymized workforce records** (`EMP-0001`–`EMP-1500`) using **Python**, **Jupyter Notebook**, **Excel**, and **Power BI** to identify operational attrition drivers *without* collecting sensitive personal or demographic data.

## Business Problem

HR and operations leaders want to diagnose avoidable employee turnover using **strictly non-personal workplace metrics**:
1. Which departments and salary bands experience the highest attrition rates?
2. How strongly do overtime load, commute distance, and survey scores (`work_life_score`, `satisfaction_score`) relate to turnover?
3. How can raw HR exports be reliably cleaned and piped into a live Excel tracker and Power BI dashboard?

## Tools Used

- **Python & Jupyter Notebook:** Executed cleaning & diagnostics notebook (`notebooks/01_hr_data_cleaning.ipynb`) auditing duplicates, whitespace/case drift, missing survey values, validation assertions, and 300 DPI charts
- **Microsoft Excel (`openpyxl`):** `excel/hr_attrition_tracker.xlsx` with KPI cards via `COUNTIFS` / `SUMIFS` / `AVERAGEIFS` / `IFERROR` / `IF`, Department × Attrition matrix, Salary Band summary, conditional formatting, embedded charts, and blank document metadata
- **Power BI (Build Guide):** Star/flat model, page layout wireframe, copy-paste DAX measures (`Attrition Rate %`, `Active Headcount`, `Avg Tenure`, `Overtime Attrition %`, `Avg Monthly Comp`), slicers, and color palette in `dashboard/POWER_BI_BUILD_GUIDE.md`

## Architecture & Workflow

```mermaid
flowchart LR
    A["src/generate_data.py<br/>(1,515 synthetic raw rows)"] --> B["data/raw/hr_workforce_raw.csv"]
    B --> C["notebooks/01_hr_data_cleaning.ipynb<br/>(Audit, Dedup, Impute & Charts)"]
    C --> D["data/processed/hr_workforce_clean.csv<br/>(1,500 clean rows)"]
    D --> E["src/build_excel.py<br/>(excel/hr_attrition_tracker.xlsx)"]
    D --> F["dashboard/POWER_BI_BUILD_GUIDE.md<br/>(DAX Measures & Wireframe)"]
    C --> G["assets/charts/*.png"]
```

## Synthetic Data Schema & Ethics Note

All records are **100% synthetically generated** (`SEED = 202604`) with **zero** employee names, emails, phones, street addresses, dates of birth, government IDs, or protected demographic attributes (no age, gender, race, or marital status). See [DATA_AND_ETHICS.md](DATA_AND_ETHICS.md).

| Column | Type | Description |
| --- | --- | --- |
| `employee_id` | string | Anonymous code (`EMP-0001`–`EMP-1500`) |
| `department` | string | `Engineering`, `Sales`, `Operations`, `Customer Support`, `Finance`, `Human Resources` |
| `role_level` / `salary_band` | string | `Entry` (`Band 1`) through `Lead` (`Band 4`) |
| `tenure_years` | float | Operational years in organization |
| `monthly_comp` | float | Synthetic monthly operational compensation (USD) |
| `overtime_flag` | string | `Yes` / `No` |
| `commute_distance_bucket` | string | `0-5 km`, `6-15 km`, `16-30 km`, `30+ km` |
| `work_life_score` / `satisfaction_score` | int | Survey rating on `1–4` scale |
| `attrition_flag` / `attrition_status` | int / str | `1` (`Left`) or `0` (`Active`) |

## Key Insights (Computed from Generated Data)

- **Data Hygiene Resolved:** Audited **1,515** raw rows, dropped **15** exact duplicate records, standardized **18** whitespace/casing inconsistencies, imputed **24** missing `work_life_score` and **31** missing `satisfaction_score` cells via department medians, and exported **1,500** validated clean rows (`0` nulls).
- **Overall Workforce Baseline:** **1,197** active employees, **303** separations (**20.20%** overall attrition rate), **4.42 years** average tenure, and **\$6,285.54** average synthetic monthly compensation.
- **Overtime Is the Largest Operational Signal:** Employees working overtime (`418`) attrited at **38.28%** compared to **13.22%** among non-overtime staff (`1,082`) — nearly **2.9× higher**.
- **Department Variance:** `Customer Support` (**25.58%**) and `Sales` (**23.99%**) posted the highest turnover, ahead of `Operations` (**20.00%**), `Human Resources` (**18.94%**), `Engineering` (**15.48%**), and `Finance` (**14.91%**).
- **Entry-Band & Long-Commute Pressure:** `Band 1` staff (`$3,517` avg comp) exited at **31.87%** versus **11.62%** in `Band 3` and **12.26%** in `Band 4`. Long commutes (`30+ km`) reached **28.92%** attrition compared to **18.12%** for `0–5 km`.

## Sample Cleaning & Validation Snippet (Python)

```python
clean = raw.copy()
clean["department"] = clean["department"].str.strip()
clean["overtime_flag"] = clean["overtime_flag"].str.strip().str.title()
clean = clean.drop_duplicates(subset=["employee_id"], keep="first").reset_index(drop=True)

clean["work_life_score"] = clean.groupby("department")["work_life_score"].transform(
    lambda s: s.fillna(round(s.median()))
).astype(int)
assert clean["employee_id"].is_unique and clean.isna().sum().sum() == 0
```

Full executed workflow: [notebooks/01_hr_data_cleaning.ipynb](notebooks/01_hr_data_cleaning.ipynb).

## Visual Previews

| Attrition by Department & Overtime | Salary Band & Commute Distance |
| --- | --- |
| ![Department & Overtime](assets/charts/01_attrition_by_dept_and_overtime.png) | ![Salary & Commute](assets/charts/02_salary_band_and_commute.png) |

| Work-Life × Satisfaction Heatmap |
| --- |
| ![Scores Heatmap](assets/charts/03_scores_attrition_heatmap.png) |

## How to Run Locally in VS Code

1. Open the cloned repository folder in VS Code.
2. Recommended VS Code extensions (no `.vscode/` folder committed):
   - **Python** (`ms-python.python`)
   - **Jupyter** (`ms-toolsai.jupyter`)
   - **Excel Viewer** (`GrapeCity.gc-excelviewer`)
   - **Edit CSV** (`janisdd.vscode-edit-csv`)
   - **Markdown Preview Mermaid Support** (`bierner.markdown-mermaid`)
3. Install dependencies and run end-to-end:
   ```bash
   python -m venv .venv
   # Activate .venv, then:
   pip install -r requirements.txt
   python src/generate_data.py
   jupyter nbconvert --to notebook --execute --inplace notebooks/01_hr_data_cleaning.ipynb
   python src/build_excel.py
   ```

## Manual Power BI Build Steps

No fabricated `.pbix` binary is included. Connect Power BI Desktop to `data/processed/hr_workforce_clean.csv` and follow [dashboard/POWER_BI_BUILD_GUIDE.md](dashboard/POWER_BI_BUILD_GUIDE.md) for the exact DAX measures (`Attrition Rate %`, `Active Headcount`, `Avg Tenure`, `Overtime Attrition %`, `Avg Monthly Comp`), page wireframe, slicers, and screenshot checklist.

## Interview Talking Points

- **Ethical, Privacy-Safe Workforce Analytics:** Demonstrating high-value retention diagnostics using *only* non-personal operational drivers (`overtime_flag`, `commute_distance_bucket`, `salary_band`, survey scores) avoids demographic bias and PII exposure.
- **Reproducible Raw-to-Clean Pipeline:** The notebook documents exact row counts before and after deduplication (`1,515 → 1,500`), whitespace normalization (`18` fixes), median imputation (`55` survey cells), and automated `assert` checks.
- **Live Formula Transparency:** `excel/hr_attrition_tracker.xlsx` contains `78` live Excel formulas with zero hardcoded KPI values and blank document metadata.
- **Clear Executive Framing:** Separating overtime (`38.28%` vs. `13.22%`) and entry-band attrition (`31.87%`) yields concrete workload and onboarding retention actions.

## License

Released under the [MIT License](LICENSE).
