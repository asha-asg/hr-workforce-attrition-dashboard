# Power BI Build Guide — HR Workforce Attrition Dashboard

> No blank or fabricated `.pbix` file is included. Load the cleaned CSV `data/processed/hr_workforce_clean.csv` (exported by `notebooks/01_hr_data_cleaning.ipynb`) into Power BI Desktop and follow this blueprint.

## 1. Data Model (Single Flat Operational Fact Table + Optional Dim)

```mermaid
erDiagram
    DimDepartment ||--o{ hr_workforce_clean : "department (1:*)"
    DimSalaryBand ||--o{ hr_workforce_clean : "salary_band (1:*)"
```

*(For a compact 1,500-row table, you can build directly on `hr_workforce_clean` or create lightweight `DimDepartment` / `DimSalaryBand` reference tables in Power Query for clean sorting of `Band 1` → `Band 4`.)*

## 2. Exact Copy-Paste DAX Measures (`_Measures` Table)

```dax
Attrition Rate % =
DIVIDE (
    SUM ( hr_workforce_clean[attrition_flag] ),
    COUNTROWS ( hr_workforce_clean ),
    0
)

Active Headcount =
CALCULATE (
    COUNTROWS ( hr_workforce_clean ),
    hr_workforce_clean[attrition_status] = "Active"
)

Avg Tenure =
AVERAGE ( hr_workforce_clean[tenure_years] )

Overtime Attrition % =
DIVIDE (
    CALCULATE (
        SUM ( hr_workforce_clean[attrition_flag] ),
        hr_workforce_clean[overtime_flag] = "Yes"
    ),
    CALCULATE (
        COUNTROWS ( hr_workforce_clean ),
        hr_workforce_clean[overtime_flag] = "Yes"
    ),
    0
)

Avg Monthly Comp =
AVERAGE ( hr_workforce_clean[monthly_comp] )
```

*(Optional supporting card)*:
```dax
Separations =
SUM ( hr_workforce_clean[attrition_flag] )
```

## 3. Page Layout Wireframe (1280 × 720)

```text
+-----------------------------------------------------------------------+
|  TITLE: HR Workforce Attrition Overview            [Slicers Row]      |
|                           Department | Role Level | Salary Band | OT  |
+-----------------------------------------------------------------------+
| [Attrition Rate %] | [Active Headcount] | [Avg Tenure] | [OT Attr %]  |
|                    | [Separations]      | [Avg Monthly Comp]          |
+-----------------------------------------------------------------------+
|  Clustered Bar Chart:                | Column Chart:                  |
|  Attrition Rate % by Department      | Attrition Rate % by Overtime   |
|  (sorted descending)                 | (Yes vs No)                    |
+--------------------------------------+--------------------------------+
|  Column Chart:                       | Stacked Matrix Table:          |
|  Attrition Rate % by Salary Band &   | Dept × Attrition Status        |
|  Commute Distance Bucket             | (Active / Left / Attr Rate %)  |
+-----------------------------------------------------------------------+
```

## 4. Slicers & Filters

- `department` (Dropdown)
- `role_level` (Tile buttons: Entry / Mid / Senior / Lead)
- `salary_band` (Dropdown: Band 1–Band 4)
- `overtime_flag` (Toggle: All / Yes / No)
- `commute_distance_bucket` (Dropdown)

## 5. Accessible Color Palette

| Role | Hex Code | Usage |
| --- | --- | --- |
| Primary Navy | `#1B365D` | Titles, Active Headcount, baseline bars |
| Positive Teal | `#009E73` | Low attrition / Active workforce |
| Caution Amber | `#E69F00` | Moderate attrition (18%–28%) |
| Alert Coral | `#D55E00` | High attrition / Overtime warning |
| Neutral Slate | `#475569` | Axis labels and subtitles |

## 6. Saving Dashboard Screenshots

1. Save clean 16:9 captures (without account avatars) into:
   - `dashboard/screenshots/01_hr_overview.png`
   - `dashboard/screenshots/02_overtime_commute_drivers.png`
2. Optionally save your finished `.pbix` locally as `dashboard/hr_attrition_dashboard.pbix`.
