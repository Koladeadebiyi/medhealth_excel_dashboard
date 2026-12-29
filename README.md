# MedHealth Medical Network | Executive Performance Dashboard (Excel)

An end-to-end healthcare analytics case study built in Microsoft Excel. This project transforms a messy patient-admissions export into a two-page executive dashboard that helps hospital leadership monitor patient activity, revenue, clinical risk, readmissions, and workforce overtime.

> **Data notice:** MedHealth Medical Network is a fictional organisation. The dataset is synthetic and contains no real patient information. This project was developed as a healthcare analytics training case study.

## Dashboard Preview

Add your exported dashboard screenshots to the `images/` folder using the filenames below.

### Page 1 — Executive Overview

![Executive Overview Dashboard](images/dashboard_page1.png)

### Page 2 — Operations and Workforce

![Operations and Workforce Dashboard](images/dashboard_page2.png)

## Business Problem

MedHealth Medical Network operates nine hospitals and clinics across six U.S. states. Patient records consolidated from legacy electronic health record systems contained duplicates, inconsistent formats, and missing values.

Leadership needed a consolidated view of patient admissions, billing, clinical risk, staff overtime, and readmissions.

**Project objective:** Build a reliable, two-page Excel dashboard that makes these measures accessible to executive leadership and allows each KPI to be traced back to the underlying data and analysis.

## Dataset Overview

| Item | Description |
|---|---|
| Raw records | 2,506 |
| Records after duplicate removal | 2,500 |
| Reporting period | October 2023 – October 2026 |
| Facilities | 9 hospitals and clinics, plus an Unassigned group |
| Departments | 8 |
| Main fields | Patient ID, admission date, facility, gender, age, clinical status, care stage, department, patient bill, and staff overtime hours |

### Derived fields

The analysis includes the following calculated fields:

- `Risk_Tier`
- `Admission_Year`
- `Admission_Month`
- `Age_Group`
- `Period`
- `High_Risk_Flag`
- `In_Care_Flag`
- `Readmitted_Flag`

Risk tier was derived from care stage: stages 1–2 were classified as Low-Risk, stage 3 as Moderate-Risk, and stages 4–5 as High-Risk.

## Project Workflow

### 1. Data cleaning and preparation

| Data issue | Treatment | Excel tools |
|---|---|---|
| 6 duplicate Patient IDs | Removed duplicate records, keeping the first occurrence | Remove Duplicates, `COUNTIF` |
| Admission dates stored as serial numbers | Converted and formatted as dates | Date formatting |
| Names in mixed case | Standardised text case | `TRIM`, `PROPER` |
| Inconsistent facility names | Cleaned spaces, case, and abbreviations | `TRIM`, `PROPER`, `SUBSTITUTE` |
| 7 missing facility names | Classified as `Unassigned` | `IF` |
| Patient bills stored as text | Converted to numeric values and currency format | `VALUE` |
| Combined care-stage and department field | Split into separate columns | Text to Columns, `LEFT`, `MID`, `FIND` |
| 38 missing overtime values | Retained as blanks rather than replacing them with zero | `AVERAGEIF` |
| Risk tier not supplied | Derived from care stage | `IFS` |

### 2. PivotTable analysis

Eleven PivotTables on a dedicated `Pivot_Tables` worksheet support the dashboard KPIs and charts.

| PivotTable | Analysis |
|---|---|
| `PT_Facility` | Billing, patient count, and overtime by facility |
| `PT_Department` | Billing, average bill, and patient count by department |
| `PT_DeptRisk` | Patient distribution by department and risk tier |
| `PT_FacStatus` | Patient count by facility and clinical status |
| `PT_Overtime` | Average and total overtime by department |
| `PT_Month` | Monthly admissions trend |
| `PT_Status` | Patient distribution by clinical status |
| `PT_Risk` | Patient distribution by risk tier |
| `PT_AgeGroup` | Patient distribution by age group |
| `PT_Gender` | Gender, average overtime, and average age |
| `PT_YoY` | Current and prior rolling 12-month KPI comparison |

### 3. Dashboard development

The two dashboard pages combine KPI cards with trend, ranking, and composition charts. The charts are connected to PivotTables so that the analysis can be refreshed when the source data changes.

## Dashboard Pages and KPIs

### Page 1 — Executive Overview

**KPI cards**
- Total Admissions
- Total Patient Revenue
- Average Patient Bill
- High-Risk Patients
- Active / In-Care Patients

**Visualisations**
- Monthly admissions trend
- Patients by clinical status
- Total billing by facility
- Total billing by department
- Patients by risk tier

### Page 2 — Operations and Workforce

**KPI cards**
- Total Overtime Hours
- Average Overtime per Patient
- Average Patient Age
- Readmitted Patients
- Readmission Rate

**Visualisations**
- Average overtime by department
- Patients by department and risk tier
- Readmission rate by facility
- Patients by age group
- Gender distribution

## Year-over-Year Context

The dashboard compares the **latest 12 months with the preceding 12 months**, rather than comparing calendar years. This avoids misleading comparisons because the dataset contains partial calendar years at the beginning and end of the reporting period.

The comparison is implemented as follows:

1. A named cell, `LatestDate`, stores the latest admission date.
2. A helper column classifies each record as `Current 12M`, `Prior 12M`, or `Older`.
3. The `PT_YoY` PivotTable summarises the selected KPIs for the two periods.
4. A `KPI_Context` worksheet uses `GETPIVOTDATA` to calculate percentage changes, absolute changes, or percentage-point changes.
5. Conditional formatting communicates whether a movement is favourable or unfavourable.

### Rolling 12-month results

| KPI | Change vs. prior 12 months |
|---|---:|
| Total Admissions | +1.4% |
| Total Patient Revenue | +9.1% |
| Average Patient Bill | +7.6% |
| High-Risk Patients | +10.4% |
| Active / In-Care Patients | -1.2% |
| Total Overtime Hours | +3.1% |
| Average Overtime per Patient | +0.1 hours |
| Average Patient Age | +1.5 years |
| Readmission Rate | +2.2 percentage points |

*An increase is not automatically favourable. For example, rising overtime, high-risk admissions, or readmissions may indicate operational pressure.*

## Key Insights

- **Billing concentration:** Surgery and the ICU account for approximately 53% of total billing (about $13.8M of $25.8M), while treating approximately 25% of patients.
- **Facility revenue concentration:** The Atlanta medical centre contributes approximately 23.5% of network billing.
- **Clinical risk:** 902 patients (36.1%) are classified as High-Risk. The proportion rises to approximately 78% in the ICU and 70% in Surgery.
- **Emergency Room overtime:** The ER averages 14.2 overtime hours per patient case, compared with 7.8 hours across the network.
- **Readmission variation:** The network readmission rate is 16.6%, ranging from 14.6% at the lowest-rate facility to 18.6% at the highest-rate facility.
- **Age profile:** Patients aged 50 and above account for approximately 48% of admissions.
- **Emerging pressure:** High-risk admissions and readmissions have increased faster than total admissions over the latest 12 months.

## Recommendations

1. Protect capacity and billing accuracy in Surgery and the ICU, which account for more than half of network billing.
2. Review Emergency Room staffing and scheduling, and monitor overtime trends monthly.
3. Align staffing and care-coordination resources with the increase in High-Risk patients.
4. Investigate practices at the facility with the lowest readmission rate and assess whether they can be replicated elsewhere.
5. Make facility information mandatory during record entry and introduce a recurring data-quality review.

## Repository Structure

```text
medhealth-excel-dashboard/
│
├── README.md
├── data/
│   ├── MedHealth_Medical_Network_DataSet.xlsx
│   └── MedHealth_Dashboard_Dataset.xlsx
│
├── workbook/
│   └── MedHealth_Dashboard.xlsx
│
└── images/
    ├── dashboard_page1.png
    └── dashboard_page2.png
```

Update the filenames in this structure if your actual workbook or image filenames differ.

## How to Use

1. Download or clone this repository.
2. Open `workbook/MedHealth_Dashboard.xlsx` in Microsoft Excel 2016 or later.
3. Navigate to `Dashboard_1` and `Dashboard_2` to explore the dashboards.
4. To trace a KPI, follow the calculation from the dashboard to `KPI_Context`, then to the relevant PivotTable on `Pivot_Tables`, and finally to the `Patient_Data` table.
5. If you update the source data, use **Data → Refresh All** to refresh the PivotTables and connected charts.

The workbook uses PivotTables and `GETPIVOTDATA` for parts of its reporting logic.

## Skills Demonstrated

- Data cleaning and standardisation
- Excel formulas: `TRIM`, `PROPER`, `SUBSTITUTE`, `VALUE`, `IF`, `IFS`, `EDATE`, `COUNTIF`, and `AVERAGEIF`
- Excel Tables and structured data preparation
- PivotTable analysis
- KPI design and rolling 12-month comparisons
- `GETPIVOTDATA` and dynamic KPI context
- Data visualisation and dashboard layout
- Conditional formatting
- Healthcare operations and workforce analysis
- Translating analytical findings into business recommendations

## Limitations and Assumptions

- The dataset is synthetic and illustrative; findings do not describe a real healthcare organisation.
- Active / In-Care Patients counts admissions with the `In-Patient Care` status. It is not a live bed census.
- Rolling 12-month comparisons are used because the dataset does not contain complete calendar years at both ends of the reporting period.
- Seven records have no facility and are grouped as `Unassigned`.
- Thirty-eight records have no overtime value; blanks are retained rather than treated as zero.

## Author

**Adebiyi Kolade**

- LinkedIn: [Add your LinkedIn profile URL]
- GitHub: [Add your GitHub profile URL]

*Case study framework: 10Alytics Health Tech Analytics.*

## License

Choose and add a licence before describing this repository as open source. If you decide to use the MIT License, add a `LICENSE` file containing the MIT licence text.
