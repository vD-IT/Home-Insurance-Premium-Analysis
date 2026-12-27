# Home Insurance Premium Analysis

## Project overview

This project investigates factors associated with home insurance premiums and explores how policy, property, customer, and payment characteristics relate to observed annual premium values. The work is organised around data understanding, data-quality assessment, feature investigation, cleaning, subsetting, and exploratory analysis.

The project materials include two development stages: **Part 1** (data wrangling and initial subsetting) and **Part 2** (the extended analysis, including exploratory premium comparisons and visualisations). Part 2 is retained as the primary extended analysis; Part 1 is retained to show earlier development and validation work.

## Research objective

Identify premium pricing attributes for home insurance and examine how selected customer, property, policy, and payment attributes are associated with annual gross premium. This is exploratory analysis, not a predictive pricing model.

## Workflow

1. Dataset overview and data-quality audit.
2. Feature assessment and investigation of premium/MTA fields.
3. Missing property data, date relationships, and premium-related quality checks.
4. Date standardisation and creation of missingness/quality flags.
5. Policy subsetting by property-data completeness, policy status, and MTA activity.
6. Exploratory analysis and visualisation in Comp4.

## Repository structure

- `data/raw/` — supplied source workbook.
- `scripts/comp3/` and `scripts/comp4/` — original Python scripts.
- `notebook-exports/` — Markdown execution exports preserving code and captured outputs; these are not native `.ipynb` notebooks.
- `outputs/` — supplied screenshots and figures.
- `documentation/` — project notes, contents and disclaimer.

## Dataset

The source workbook is `data/raw/home_insurance.xlsx`, containing a worksheet named `home_insurance`. It is approximately 52 MiB. The analysis scripts may need their input path adjusted to `data/raw/home_insurance.xlsx` when run from the project root.

See `data/README.md` for the dataset disclaimer and handling notes.

## Environment

The scripts use Python with pandas, NumPy, and openpyxl. The extended analysis also uses Matplotlib and Seaborn.

```bash
pip install -r requirements.txt
```

Some source script cells contain Jupyter-specific commands such as `get_ipython()` and `display()`. Run them in Jupyter, or adapt those cells before running as plain Python files.

## Interpretation and limitations

- This is exploratory association analysis; differences in observed premiums do not establish causation.
- Premium distributions may be affected by policy status, mid-term adjustments (MTA), data completeness, and the definition of the premium field.
- Missing property data and date-quality issues are explicitly investigated.
- Results must not be used for real-world underwriting, pricing, eligibility, or customer payment decisions.

## Dataset disclaimer

The dataset used in this project is dummy/synthetic data intended solely for educational and analytical demonstration. It does not represent actual customers, policyholders, insurance transactions, or confidential information belonging to any real insurance company. All findings and recommendations are illustrative and should not be interpreted as actual insurance pricing, underwriting, or payment-risk decisions.

## Project status

The source workbook and Part 1/Part 2 analysis materials are prepared in the companion project archive. This repository's README and dependency file have been published. See the repository upload notes in the project package for the remaining bulk-file transfer step.
