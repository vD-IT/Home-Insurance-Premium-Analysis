# Home Insurance Premium Analysis

## Project overview

This project investigates factors associated with home insurance premiums and explores how policy, property, customer, and payment characteristics relate to observed annual premium values. The work is organised around data understanding, data-quality assessment, feature investigation, cleaning, subsetting, and exploratory analysis.

The project materials currently include two development stages: **Comp3** (data wrangling and initial subsetting) and **Comp4** (the extended analysis, including exploratory premium comparisons and visualisations). Comp4 is retained as the primary extended analysis; Comp3 is retained to show the earlier development and validation work.

## Research objective

Identify premium pricing attributes for home insurance and examine how selected customer, property, policy, and payment attributes are associated with annual gross premium. This is an exploratory analysis, not a predictive pricing model.

## Method and workflow

1. **Dataset overview and audit** — inspect dimensions, columns, types, missingness, duplicate records, and candidate premium variables.
2. **Feature assessment** — classify variables by their potential analytical role and investigate ambiguous premium/MTA fields.
3. **Data-quality investigation** — examine missing property information, date relationships, negative or zero premium-related values, and policy/MTA patterns.
4. **Cleaning and flags** — standardise date fields and create missingness and quality indicators.
5. **Subsetting** — construct policy subsets using property-data completeness, policy status, and MTA activity.
6. **Exploratory analysis (Comp4)** — compare annual premiums across property type, construction, bedrooms, property age, sums insured, customer age, employment status, payment method/frequency, and MTA versus non-MTA groups.

## Repository contents

- `scripts/` — original Python scripts from Comp3 and Comp4.
- `notebook-exports/` — Markdown execution exports preserving code and captured outputs. These are **not native Jupyter `.ipynb` files**.
- `outputs/` — screenshots and figures supplied with the source materials.
- `documentation/` — project notes and data disclaimer.

## Dataset and reproducibility

The source workbook (`home_insurance.xlsx`) was referenced by the scripts but was **not included in the two uploaded ZIP archives** used to assemble this repository. Therefore, the scripts cannot be rerun from this repository alone until the workbook is added locally or through an approved data-distribution route. Do not commit any dataset unless its provenance and sharing permission have been confirmed.

The scripts expect a workbook named `home_insurance.xlsx` with a sheet named `home_insurance` in the working directory.

## Environment

The scripts use Python with pandas, NumPy, and openpyxl. The extended analysis also uses Matplotlib and Seaborn for visualisation. Package versions should be pinned after confirming the environment used for the final run.

Install the core packages with:

```bash
pip install pandas numpy openpyxl matplotlib seaborn
```

Some source script cells contain Jupyter-specific commands such as `get_ipython()` and `display()`. Run the scripts in Jupyter, or adapt those cells before running as plain Python files.

## Important interpretation notes

- This is exploratory association analysis; differences in observed premiums do not establish causation.
- Premium distributions may be affected by policy status, mid-term adjustments (MTA), data completeness, and the definition of the premium field.
- Missing property data and date-quality issues are explicitly investigated rather than silently treated as ordinary values.
- Results should not be used for real-world underwriting, pricing, eligibility, or customer payment decisions.

## Dataset disclaimer

The dataset used in this project is dummy/synthetic data intended solely for educational and analytical demonstration. It does not represent actual customers, policyholders, insurance transactions, or confidential information belonging to any real insurance company. All findings and recommendations are illustrative and should not be interpreted as actual insurance pricing, underwriting, or payment-risk decisions.

## Project status

This repository contains the Comp3 and Comp4 analysis materials and accompanying outputs. The source workbook is not currently packaged, and the Markdown exports have not been converted into native Jupyter notebooks.
