#!/usr/bin/env python
# coding: utf-8

# In[1]:


import pandas as pd
import numpy as np

print("Pandas version:", pd.__version__)
print("NumPy version:", np.__version__)


# In[3]:


get_ipython().run_line_magic('pip', 'install openpyxl')


# In[1]:


import pandas as pd
import numpy as np
import openpyxl

print("Pandas:", pd.__version__)
print("OpenPyXL:", openpyxl.__version__)


# In[2]:


excel_file = pd.ExcelFile("home_insurance.xlsx")

print("Available sheets:")
print(excel_file.sheet_names)


# In[5]:


df = pd.read_excel(
    "home_insurance.xlsx",
    sheet_name="home_insurance"
)

print("Dataset successfully loaded!")


# In[6]:


print("Number of rows:", df.shape[0])
print("Number of columns:", df.shape[1])


# In[7]:


df.head()


# In[8]:


df.tail()


# In[9]:


df.info()


# In[10]:


# Create a separate working dataset
df_work = df.copy(deep=True)

# Generate column-level information
data_dictionary = pd.DataFrame({
    "Column": df_work.columns,
    "Data_Type": df_work.dtypes.astype(str).values,
    "Non_Null_Count": df_work.notnull().sum().values,
    "Missing_Count": df_work.isnull().sum().values,
    "Missing_Percentage": (
        df_work.isnull().mean().values * 100
    ).round(2),
    "Unique_Values": df_work.nunique().values
})

# Display complete dictionary
display(data_dictionary)

print("Total columns:", len(data_dictionary))


# In[11]:


# Data quality assessment

# Total missing values
total_missing = df_work.isnull().sum().sum()

print("Total missing values:", total_missing)

# Duplicate records
total_duplicates = df_work.duplicated().sum()

print("Total duplicate records:", total_duplicates)

# Missing value summary
missing_summary = data_dictionary[
    data_dictionary["Missing_Count"] > 0
].sort_values(
    by="Missing_Percentage",
    ascending=False
)

print("\nColumns containing missing values:")
display(missing_summary)

# Columns with no missing values
print(
    "\nColumns with complete data:",
    (df_work.isnull().sum() == 0).sum()
)


# In[12]:


# Detailed missing value investigation

# Show every column without truncation
pd.set_option("display.max_rows", None)
pd.set_option("display.max_columns", None)

# Complete missing-value report
display(
    data_dictionary.sort_values(
        by="Missing_Percentage",
        ascending=False
    )
)

# Display all column names
print("\nCOMPLETE COLUMN LIST:")
for i, col in enumerate(df_work.columns, start=1):
    print(i, "-", col)

# Identify columns with no missing data
print("\nCOMPLETE COLUMNS:")
print(
    df_work.columns[
        df_work.isnull().sum() == 0
    ].tolist()
)


# In[13]:


# Feature identification

# Identify columns by data type
numeric_cols = df_work.select_dtypes(
    include=["number"]
).columns.tolist()

categorical_cols = df_work.select_dtypes(
    include=["object", "category", "bool"]
).columns.tolist()

datetime_cols = df_work.select_dtypes(
    include=["datetime"]
).columns.tolist()

print("NUMERICAL FEATURES:", len(numeric_cols))
print(numeric_cols)

print("\nCATEGORICAL FEATURES:", len(categorical_cols))
print(categorical_cols)

print("\nDATETIME FEATURES:", len(datetime_cols))
print(datetime_cols)


# Identify potential premium-related columns
premium_candidates = [
    col for col in df_work.columns
    if any(word in col.upper()
           for word in ["PREM", "PRICE", "COST"])
]

print("\nPOTENTIAL PREMIUM VARIABLES:")
print(premium_candidates)


# Display sample records of potential premium variables
display(df_work[premium_candidates].head(10))


# In[14]:


# Investigating potential premium variables

premium_cols = [
    "SPEC_ITEM_PREM",
    "UNSPEC_HRP_PREM",
    "LAST_ANN_PREM_GROSS"
]

# Basic statistical summary
display(df_work[premium_cols].describe().T)

# Missing values
print("\nMissing values:")
display(df_work[premium_cols].isnull().sum())

# Number of zero values
print("\nZero values:")
display((df_work[premium_cols] == 0).sum())

# Distribution sample
display(df_work[premium_cols].head(10))


# In[15]:


# Further investigation of premium variables

# Positive, zero and negative values
for col in premium_cols:

    print("\n", "=" * 50)
    print("VARIABLE:", col)

    print("Positive values:", (df_work[col] > 0).sum())
    print("Zero values:", (df_work[col] == 0).sum())
    print("Negative values:", (df_work[col] < 0).sum())
    print("Missing values:", df_work[col].isnull().sum())

# Investigate negative annual premiums
negative_premiums = df_work[
    df_work["LAST_ANN_PREM_GROSS"] < 0
]

print("\nNegative annual premium records:")
display(negative_premiums.head(10))

# Understand distributions excluding zero values
for col in premium_cols:

    print("\nDistribution of positive values:", col)

    display(
        df_work.loc[df_work[col] > 0, col].describe()
    )

# Check whether missing values overlap
print("\nMissing value overlap:")

display(
    df_work[premium_cols].isnull().sum(axis=1)
    .value_counts()
    .sort_index()
)


# In[16]:


# INVESTIGATION 1: Missing value patterns

print("Premium missingness combinations:")

display(
    df_work[premium_cols]
    .isnull()
    .value_counts()
    .rename("Record_Count")
    .reset_index()
)

# INVESTIGATION 2: Inspect all negative annual premiums

negative_premiums = df_work[
    df_work["LAST_ANN_PREM_GROSS"] < 0
]

print("Total negative annual premium records:",
      len(negative_premiums))

# Select relevant columns that exist in the dataset
investigation_cols = [
    "QUOTE_DATE",
    "COVER_START",
    "CLAIM3YEARS",
    "P1_EMP_STATUS",
    "P1_PT_EMP_STATUS",
    "BUS_USE",
    "AD_BUILDINGS",
    "SUM_INSURED_BUILDINGS",
    "SPEC_ITEM_PREM",
    "UNSPEC_HRP_PREM",
    "LAST_ANN_PREM_GROSS",
    "POL_STATUS",
    "Policy"
]

investigation_cols = [
    col for col in investigation_cols
    if col in df_work.columns
]

display(
    negative_premiums[investigation_cols]
)

# INVESTIGATION 3: Quantify negative annual premiums

print("\nNegative premium statistics:")
display(
    negative_premiums["LAST_ANN_PREM_GROSS"].describe()
)


# In[17]:


# FEATURE RELEVANCE ASSESSMENT
# Home Insurance Premium Analysis


import pandas as pd
import numpy as np

# Define feature categories using column-name patterns

feature_rules = {
    "Premium Variables": [
        "PREM", "PRICE", "COST"
    ],

    "Property Characteristics": [
        "BUILDING", "CONTENTS", "BEDROOM",
        "ROOF", "WALL", "CONSTRUCTION",
        "PROPERTY", "FLOOR", "LISTED",
        "UN_OCC", "GUESTS", "HEAT",
        "LOCK", "WINDOW", "ALARM"
    ],

    "Risk Characteristics": [
        "RISK", "FLOOD", "CLAIM",
        "AREA", "SUBSIDENCE", "FIRE",
        "SECURITY"
    ],

    "Coverage Characteristics": [
        "COVER", "SUM_INSURED",
        "SPEC_SUM_INSURED", "ADDON",
        "MCD"
    ],

    "Customer Characteristics": [
        "EMP_STATUS", "SEX", "DOB",
        "MAR_STATUS", "OCCUPATION",
        "EMPLOYMENT"
    ],

    "Policy Characteristics": [
        "QUOTE_DATE", "COVER_START",
        "POL_STATUS", "POLICY",
        "RENEWAL", "YEAR", "DATE"
    ]
}

# Classify each column
def classify_feature(column):

    col = column.upper()

    # Identify potential identifiers
    if col in ["I", "POLICY"] or "POLICY_NUMBER" in col:
        return "Identifier"

    # Apply feature classification rules
    for category, keywords in feature_rules.items():
        if any(keyword in col for keyword in keywords):
            return category

    return "Other / Requires Investigation"


# Build feature assessment table
feature_assessment = pd.DataFrame({
    "Column": df_work.columns,
    "Data_Type": df_work.dtypes.astype(str).values,
    "Non_Null_Count": df_work.notnull().sum().values,
    "Missing_Count": df_work.isnull().sum().values,
    "Missing_Percentage": (
        df_work.isnull().mean().values * 100
    ).round(2),
    "Unique_Values": df_work.nunique().values
})

feature_assessment["Feature_Category"] = (
    feature_assessment["Column"].apply(classify_feature)
)

# Assign preliminary analytical roles
feature_assessment["Initial_Decision"] = (
    feature_assessment["Feature_Category"].map({
        "Premium Variables": "Potential outcome / premium component",
        "Property Characteristics": "Potential predictor",
        "Risk Characteristics": "Potential predictor",
        "Coverage Characteristics": "Potential predictor",
        "Customer Characteristics": "Potential predictor",
        "Policy Characteristics": "Potential predictor / control",
        "Identifier": "Exclude from predictive features",
        "Other / Requires Investigation": "Investigate business meaning"
    })
)

# Display complete feature assessment
pd.set_option("display.max_rows", 100)
pd.set_option("display.max_columns", None)
pd.set_option("display.width", 180)

display(
    feature_assessment.sort_values(
        by=["Feature_Category", "Missing_Percentage"],
        ascending=[True, True]
    ).reset_index(drop=True)
)

# Summary by feature category
print("\nFEATURE CATEGORY SUMMARY")

display(
    feature_assessment.groupby("Feature_Category")
    .agg(
        Number_of_Columns=("Column", "count"),
        Average_Missing_Percentage=("Missing_Percentage", "mean")
    )
    .round(2)
    .sort_values("Number_of_Columns", ascending=False)
)


# In[18]:


# INVESTIGATION OF UNCLASSIFIED VARIABLES


other_cols = feature_assessment.loc[
    feature_assessment["Feature_Category"] ==
    "Other / Requires Investigation",
    "Column"
].tolist()

print("NUMBER OF UNCLASSIFIED VARIABLES:", len(other_cols))

for col in other_cols:

    print("\n" + "=" * 65)
    print("VARIABLE:", col)
    print("DATA TYPE:", df_work[col].dtype)
    print("MISSING VALUES:", df_work[col].isnull().sum())
    print(
        "MISSING PERCENTAGE:",
        round(df_work[col].isnull().mean() * 100, 2), "%"
    )
    print("UNIQUE VALUES:", df_work[col].nunique())

    print("\nTOP 10 VALUES:")

    display(
        df_work[col]
        .value_counts(dropna=False)
        .head(10)
    )


# In[19]:


# Further investigation of unclassified variables

investigation_cols = [
    "CLERICAL",
    "MAX_DAYS_UNOCC",
    "OWNERSHIP_TYPE",
    "PROP_TYPE",
    "PAYMENT_METHOD",
    "PAYMENT_FREQUENCY",
    "MTA_FLAG",
    "MTA_FAP",
    "MTA_APRP"
]

for col in investigation_cols:

    print("\n" + "=" * 60)
    print("VARIABLE:", col)
    print("DATA TYPE:", df_work[col].dtype)
    print("MISSING %:", round(df_work[col].isnull().mean() * 100, 2))

    print("\nVALUE COUNTS:")
    print(df_work[col].value_counts(dropna=False).head(15))

    if pd.api.types.is_numeric_dtype(df_work[col]):
        print("\nNUMERICAL SUMMARY:")
        print(df_work[col].describe())


# In[20]:


# MTA variable relationship investigation

mta_cols = ["MTA_FLAG", "MTA_FAP", "MTA_APRP"]

print("MTA FLAG DISTRIBUTION")
display(df_work["MTA_FLAG"].value_counts(dropna=False))

print("\nMTA FLAG vs MTA_FAP availability")
display(pd.crosstab(
    df_work["MTA_FLAG"],
    df_work["MTA_FAP"].notna(),
    margins=True
))

print("\nMTA FLAG vs MTA_APRP availability")
display(pd.crosstab(
    df_work["MTA_FLAG"],
    df_work["MTA_APRP"].notna(),
    margins=True
))

print("\nMTA NUMERICAL VARIABLE COMPARISON")

for col in ["MTA_FAP", "MTA_APRP"]:

    s = df_work[col]

    print("\nVARIABLE:", col)
    print("Missing:", s.isna().sum())
    print("Zero:", (s == 0).sum())
    print("Negative:", (s < 0).sum())
    print("Positive:", (s > 0).sum())
    print("Unique values:", s.nunique())

print("\nMISSINGNESS OVERLAP")

display(pd.crosstab(
    df_work["MTA_FAP"].isna(),
    df_work["MTA_APRP"].isna(),
    margins=True
))

print("\nSAMPLE MTA RECORDS")

display(
    df_work[
        ["MTA_FLAG", "MTA_FAP", "MTA_APRP",
         "QUOTE_DATE", "LAST_ANN_PREM_GROSS", "POL_STATUS"]
    ].sample(15, random_state=42)
)


# In[21]:


# MTA and premium relationship investigation

# Restrict analysis to MTA records
mta_data = df_work[df_work["MTA_FLAG"] == "Y"].copy()

print("TOTAL MTA RECORDS:", len(mta_data))

# Compare numerical variables
print("\nMTA AND PREMIUM CORRELATION")

display(
    mta_data[
        ["MTA_FAP", "MTA_APRP", "LAST_ANN_PREM_GROSS"]
    ].corr()
)

# Compare equality between variables
print("\nMTA_FAP equals annual premium:")
print(
    (mta_data["MTA_FAP"] ==
     mta_data["LAST_ANN_PREM_GROSS"]).sum()
)

print("\nMTA_APRP equals annual premium:")
print(
    (mta_data["MTA_APRP"] ==
     mta_data["LAST_ANN_PREM_GROSS"]).sum()
)

# Compare distributions
print("\nMTA VARIABLE SUMMARY")

display(
    mta_data[
        ["MTA_FAP", "MTA_APRP", "LAST_ANN_PREM_GROSS"]
    ].describe().T
)

# Compare policy status by MTA flag
print("\nPOLICY STATUS BY MTA FLAG")

display(
    pd.crosstab(
        df_work["MTA_FLAG"],
        df_work["POL_STATUS"],
        normalize="index"
    ).round(3)
)


# In[22]:


# MTA premium relationship validation

import numpy as np
import pandas as pd

mta_data = df_work[df_work["MTA_FLAG"] == "Y"].copy()

premium_columns = [
    "MTA_FAP",
    "MTA_APRP",
    "LAST_ANN_PREM_GROSS"
]

print("MTA RECORDS:", len(mta_data))

for col in ["MTA_FAP", "MTA_APRP"]:

    valid = mta_data[[col, "LAST_ANN_PREM_GROSS"]].dropna()

    equal = np.isclose(
        valid[col],
        valid["LAST_ANN_PREM_GROSS"],
        atol=0.01
    )

    print("\nVARIABLE:", col)
    print("Comparable records:", len(valid))
    print("Equal premium records:", equal.sum())
    print("Different premium records:", (~equal).sum())
    print("Percentage equal:", round(equal.mean() * 100, 2))

# Compare annual premiums by MTA status

print("\nANNUAL PREMIUM BY MTA STATUS")

display(
    df_work.groupby("MTA_FLAG")["LAST_ANN_PREM_GROSS"]
    .agg(["count", "mean", "median", "std", "min", "max"])
)


# In[23]:


# MTA_APRP investigation

mta = df_work[df_work["MTA_FLAG"] == "Y"].copy()

# Compare MTA_APRP against annual premium
mta["APRP_DIFFERENCE"] = (
    mta["LAST_ANN_PREM_GROSS"] - mta["MTA_APRP"]
)

print("MTA_APRP difference statistics:")

display(
    mta["APRP_DIFFERENCE"].describe()
)

# Examine records where APRP differs from annual premium
different_records = mta[
    ~np.isclose(
        mta["MTA_APRP"],
        mta["LAST_ANN_PREM_GROSS"],
        atol=0.01
    )
]

print("Records with different APRP and annual premium:",
      len(different_records))

display(
    different_records[
        [
            "MTA_FLAG",
            "MTA_FAP",
            "MTA_APRP",
            "LAST_ANN_PREM_GROSS",
            "POL_STATUS",
            "QUOTE_DATE"
        ]
    ].head(20)
)

# Check relationship between APRP and annual premium
print("\nCorrelation:")
print(
    mta[
        ["MTA_APRP", "LAST_ANN_PREM_GROSS"]
    ].corr()
)


# In[24]:


mta = df_work[df_work["MTA_FLAG"] == "Y"].copy()

col = "MTA_APRP"

# 1. Basic distribution
print("TOTAL MTA RECORDS:", len(mta))

print("\nAPRP VALUE COUNTS")

print("Missing:", mta[col].isna().sum())
print("Zero:", (mta[col] == 0).sum())
print("Positive:", (mta[col] > 0).sum())
print("Negative:", (mta[col] < 0).sum())

# 2. Percentage distribution
print("\nAPRP DESCRIPTIVE STATISTICS")

display(mta[col].describe(
    percentiles=[0.01, 0.05, 0.10, 0.25,
                 0.50, 0.75, 0.90, 0.95, 0.99]
))

# 3. Distribution of positive APRP values
print("\nPOSITIVE APRP DISTRIBUTION")

display(
    mta.loc[mta[col] > 0, col].describe()
)

# 4. Most frequent APRP values
print("\nTOP 20 APRP VALUES")

display(mta[col].value_counts().head(20))

# 5. APRP distribution by annual premium
mta["APRP_CATEGORY"] = pd.cut(
    mta[col],
    bins=[-float("inf"), 0, 10, 25, 50, 100,
          float("inf")],
    labels=[
        "Negative",
        "0-10%",
        "10-25%",
        "25-50%",
        "50-100%",
        "Above 100%"
    ]
)

print("\nANNUAL PREMIUM BY APRP CATEGORY")

display(
    mta.groupby("APRP_CATEGORY", observed=False)
    ["LAST_ANN_PREM_GROSS"]
    .agg(["count", "mean", "median", "std"])
)


# In[25]:


# CORRECTED APRP SEGMENTATION
mta = df_work[df_work["MTA_FLAG"] == "Y"].copy()

# Separate negative, zero and positive values
conditions = [
    mta["MTA_APRP"] < 0,
    mta["MTA_APRP"] == 0,
    (mta["MTA_APRP"] > 0) & (mta["MTA_APRP"] <= 10),
    (mta["MTA_APRP"] > 10) & (mta["MTA_APRP"] <= 25),
    (mta["MTA_APRP"] > 25) & (mta["MTA_APRP"] <= 50),
    (mta["MTA_APRP"] > 50) & (mta["MTA_APRP"] <= 100),
    mta["MTA_APRP"] > 100
]

labels = [
    "Negative",
    "Zero",
    "0-10",
    "10-25",
    "25-50",
    "50-100",
    "Above 100"
]

mta["APRP_CATEGORY"] = np.select(
    conditions,
    labels,
    default="Missing"
)

# Verify category counts
print("APRP CATEGORY COUNTS")

display(mta["APRP_CATEGORY"].value_counts())

# Compare annual premium
print("\nANNUAL PREMIUM BY APRP CATEGORY")

display(
    mta.groupby("APRP_CATEGORY")
    ["LAST_ANN_PREM_GROSS"]
    .agg(["count", "mean", "median", "std"])
    .round(2)
)


# In[26]:


# APRP VS POLICY HISTORY
mta = df_work[df_work["MTA_FLAG"] == "Y"].copy()

history_columns = [
    "CLAIM3YEARS",
    "NCD_GRANTED_YEARS_B",
    "NCD_GRANTED_YEARS_C",
    "POL_STATUS"
]

for col in history_columns:

    print("\n" + "=" * 55)
    print("APRP ANALYSIS:", col)

    print("\nVALUE DISTRIBUTION")

    display(mta[col].value_counts(dropna=False).head(20))

    print("\nAPRP STATISTICS BY CATEGORY")

    display(
        mta.groupby(col, dropna=False)["MTA_APRP"]
        .agg(["count", "mean", "median", "std"])
        .round(2)
    )


# In[27]:


# APRP vs NCD investigation

ncd_columns = [
    'NCD_GRANTED_YEARS_B',
    'NCD_GRANTED_YEARS_C'
]

for col in ncd_columns:

    print("\n" + "="*60)
    print(f"APRP ANALYSIS BY {col}")
    print("="*60)

    temp = df_work[[col, 'MTA_APRP']].dropna(
        subset=['MTA_APRP']
    ).copy()

    summary = temp.groupby(col)['MTA_APRP'].agg(
        Count='count',
        Mean='mean',
        Median='median',
        Std='std',
        Minimum='min',
        Maximum='max'
    ).round(2)

    print("\nAPRP SUMMARY:")
    display(summary)

    # APRP value composition by NCD category

    temp['APRP_TYPE'] = 'Positive'

    temp.loc[temp['MTA_APRP'] == 0, 'APRP_TYPE'] = 'Zero'

    temp.loc[temp['MTA_APRP'] < 0, 'APRP_TYPE'] = 'Negative'

    composition = pd.crosstab(
        temp[col],
        temp['APRP_TYPE'],
        normalize='index'
    ).mul(100).round(2)

    print("\nAPRP COMPOSITION (%):")
    display(composition)

    # Visualize distribution

    import seaborn as sns
    import matplotlib.pyplot as plt

    plt.figure(figsize=(12, 5))

    sns.boxplot(
        data=temp,
        x=col,
        y='MTA_APRP'
    )

    plt.title(f'APRP Distribution by {col}')
    plt.xlabel('NCD Granted Years')
    plt.ylabel('APRP')
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.show()


# In[28]:


from scipy.stats import kruskal, spearmanr, chi2_contingency
import pandas as pd
import numpy as np

ncd_columns = [
    'NCD_GRANTED_YEARS_B',
    'NCD_GRANTED_YEARS_C'
]

for col in ncd_columns:

    print("\n" + "="*65)
    print(f"STATISTICAL VALIDATION: {col}")
    print("="*65)

    temp = df_work[[col, 'MTA_APRP']].dropna().copy()

    # 1. Kruskal-Wallis test
    groups = [
        group['MTA_APRP'].values
        for _, group in temp.groupby(col)
        if len(group) > 1
    ]

    h_stat, p_value = kruskal(*groups)

    print("\n1. KRUSKAL-WALLIS TEST")
    print("H-statistic:", round(h_stat, 4))
    print("P-value:", p_value)

    # 2. Spearman correlation
    corr, corr_p = spearmanr(
        temp[col],
        temp['MTA_APRP']
    )

    print("\n2. SPEARMAN CORRELATION")
    print("Correlation:", round(corr, 4))
    print("P-value:", corr_p)

    # 3. Chi-square test
    temp['APRP_TYPE'] = np.select(
        [
            temp['MTA_APRP'] < 0,
            temp['MTA_APRP'] == 0
        ],
        [
            'Negative',
            'Zero'
        ],
        default='Positive'
    )

    contingency = pd.crosstab(
        temp[col],
        temp['APRP_TYPE']
    )

    chi_stat, chi_p, dof, expected = chi2_contingency(
        contingency
    )

    print("\n3. CHI-SQUARE TEST")
    print("Chi-square:", round(chi_stat, 4))
    print("Degrees of freedom:", dof)
    print("P-value:", chi_p)

    print("\nEXPECTED FREQUENCIES:")
    display(pd.DataFrame(
        expected,
        index=contingency.index,
        columns=contingency.columns
    ).round(2))


# In[29]:


# Effect size calculations

from scipy.stats import chi2_contingency
import numpy as np

n = 55720

results = {
    'NCD_GRANTED_YEARS_B': {
        'H': 1902.3913,
        'Chi2': 1271.3619
    },
    'NCD_GRANTED_YEARS_C': {
        'H': 1065.8216,
        'Chi2': 1379.1597
    }
}

k = 10
min_dimension = 2

for variable, values in results.items():

    epsilon_sq = (
        values['H'] - k + 1
    ) / (n - k)

    cramers_v = np.sqrt(
        values['Chi2'] / (n * min_dimension)
    )

    print("\n", variable)
    print("Epsilon squared:", round(epsilon_sq, 4))
    print("Cramer's V:", round(cramers_v, 4))


# In[30]:


import pandas as pd
import numpy as np

# Isolate MTA records
mta = df[df['MTA_FLAG'] == 'Y'].copy()

# Variables under investigation
variables = [
    'MTA_FLAG',
    'MTA_APRP',
    'MTA_FAP',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS',
    'QUOTE_DATE'
]

print("=" * 60)
print("APRP FINAL INVESTIGATION - DATA VALIDATION")
print("=" * 60)

print("\n1. TOTAL RECORDS")
print("MTA records:", len(mta))

print("\n2. VARIABLE AVAILABILITY")

availability = pd.DataFrame({
    'Data_Type': mta[variables].dtypes.astype(str),
    'Non_Missing': mta[variables].notna().sum(),
    'Missing': mta[variables].isna().sum(),
    'Missing_Percentage':
        (mta[variables].isna().mean() * 100).round(2)
})

print(availability)

print("\n3. APRP VALUE DISTRIBUTION")

print("Zero:", (mta['MTA_APRP'] == 0).sum())
print("Positive:", (mta['MTA_APRP'] > 0).sum())
print("Negative:", (mta['MTA_APRP'] < 0).sum())

print("\n4. PREMIUM VALUE DISTRIBUTION")

print("Zero:", (mta['LAST_ANN_PREM_GROSS'] == 0).sum())
print("Positive:", (mta['LAST_ANN_PREM_GROSS'] > 0).sum())
print("Negative:", (mta['LAST_ANN_PREM_GROSS'] < 0).sum())

print("\n5. MTA_FAP AND ANNUAL PREMIUM COMPARISON")

valid = mta[['MTA_FAP', 'LAST_ANN_PREM_GROSS']].dropna()

print("Comparable records:", len(valid))
print("Equal records:",
      (valid['MTA_FAP'] == valid['LAST_ANN_PREM_GROSS']).sum())
print("Different records:",
      (valid['MTA_FAP'] != valid['LAST_ANN_PREM_GROSS']).sum())

print("\n6. SAMPLE RECORDS")

print(mta[variables].head(15).to_string())


# In[31]:


# Identify all potentially relevant MTA and premium variables

relevant_cols = [
    col for col in df.columns
    if any(term in col.upper() for term in [
        'MTA', 'PREM', 'APRP', 'FAP',
        'QUOTE', 'POLICY', 'COVER'
    ])
]

print("RELEVANT VARIABLES:")
print(relevant_cols)

print("\nVARIABLE DATA TYPES:")
print(df[relevant_cols].dtypes)

print("\nSAMPLE MTA TRANSACTIONS:")

mta = df[df['MTA_FLAG'] == 'Y']

print(
    mta[relevant_cols]
    .head(25)
    .to_string()
)


# In[32]:


# Preserve original dataset
df_raw = df.copy()

# Create working dataset
df_clean = df_raw.copy()

print("Original dataset:", df_raw.shape)
print("Working dataset:", df_clean.shape)

print("Original data preserved:", df_raw.equals(df_clean))


# In[33]:


# Complete duplicate records
duplicate_count = df_clean.duplicated().sum()

# Policy identifier investigation
print("Total records:", len(df_clean))
print("Complete duplicate records:", duplicate_count)

if 'Policy' in df_clean.columns:
    print("Unique policy identifiers:",
          df_clean['Policy'].nunique())

    print("Repeated policy identifiers:",
          df_clean['Policy'].duplicated().sum())


# In[34]:


missing_report = pd.DataFrame({
    'Data_Type': df_clean.dtypes.astype(str),
    'Missing_Count': df_clean.isnull().sum(),
    'Missing_Percentage': (
        df_clean.isnull().mean() * 100
    ).round(2),
    'Unique_Values': df_clean.nunique()
})

missing_report = missing_report.sort_values(
    by='Missing_Percentage',
    ascending=False
)

display(missing_report)


# In[35]:


date_columns = [
    'QUOTE_DATE',
    'COVER_START',
    'MTA_DATE'
]

for col in date_columns:

    if col in df_clean.columns:

        print("\nVARIABLE:", col)
        print("Current datatype:", df_clean[col].dtype)
        print("Missing values:", df_clean[col].isnull().sum())

        print("\nSample values:")
        display(df_clean[col].dropna().head(15))


# In[36]:


numeric_columns = df_clean.select_dtypes(
    include='number'
).columns

negative_report = []

for col in numeric_columns:

    negative_count = (df_clean[col] < 0).sum()

    if negative_count > 0:

        negative_report.append({
            'Variable': col,
            'Negative_Count': negative_count,
            'Minimum_Value': df_clean[col].min(),
            'Maximum_Value': df_clean[col].max()
        })

negative_report = pd.DataFrame(negative_report)

display(negative_report)


# In[37]:


date_columns = [
    'QUOTE_DATE',
    'COVER_START',
    'MTA_DATE',
    'P1_DOB'
]

for col in date_columns:

    if col in df_clean.columns:

        original = df_clean[col]

        converted = pd.to_datetime(
            original.astype('string').str.strip(),
            format='mixed',
            dayfirst=True,
            errors='coerce'
        )

        failed = original.notna() & converted.isna()

        print("\nVARIABLE:", col)
        print("Original datatype:", original.dtype)
        print("Successfully parsed:", converted.notna().sum())
        print("Missing originally:", original.isna().sum())
        print("Parsing failures:", failed.sum())

        if failed.sum() > 0:
            print("Unparsed examples:")
            display(original[failed].head(10))


# In[38]:


if 'Police' in df_clean.columns:
    print("Unique policy identifiers:")
    print(df_clean['Police'].nunique())

    print("Repeated policy identifiers:")
    print(df_clean['Police'].duplicated().sum())


# In[40]:


date_columns = [
    'QUOTE_DATE',
    'COVER_START',
    'MTA_DATE',
    'P1_DOB'
]

for col in date_columns:
    if col in df_clean.columns:
        print("\nVARIABLE:", col)
        print("Minimum date:", df_clean[col].min())
        print("Maximum date:", df_clean[col].max())
        print("Missing:", df_clean[col].isna().sum())
        print("Unique dates:", df_clean[col].nunique())


# In[41]:


date_columns = [
    'QUOTE_DATE',
    'COVER_START',
    'MTA_DATE',
    'P1_DOB'
]

for col in date_columns:
    if col in df_clean.columns:
        print("\nVARIABLE:", col)
        print("Data type:", df_clean[col].dtype)
        print("Individual data types:")
        print(df_clean[col].dropna().map(type).value_counts())


# In[42]:


for col in date_columns:

    if col in df_clean.columns:

        temp_date = pd.to_datetime(
            df_clean[col],
            errors='coerce',
            dayfirst=True
        )

        print("\nVARIABLE:", col)
        print("Minimum date:", temp_date.min())
        print("Maximum date:", temp_date.max())
        print("Missing originally:", df_clean[col].isna().sum())
        print("Invalid after conversion:",
              (df_clean[col].notna() & temp_date.isna()).sum())
        print("Unique dates:", temp_date.nunique())


# In[43]:


# Investigate COVER_START before earliest QUOTE_DATE

print("COVER_START before 2006:")

print(
    df_clean.loc[
        df_clean['COVER_START'].notna() &
        (pd.to_datetime(
            df_clean['COVER_START'],
            errors='coerce',
            dayfirst=True
        ) < '2006-01-01'),
        ['Police', 'QUOTE_DATE', 'COVER_START']
    ].head(20)
)


# In[44]:


# Create temporary datetime columns

quote_date = pd.to_datetime(
    df_clean['QUOTE_DATE'],
    errors='coerce'
)

dob = pd.to_datetime(
    df_clean['P1_DOB'],
    errors='coerce',
    dayfirst=True
)

age = (quote_date - dob).dt.days / 365.25

print("AGE SUMMARY")
print(age.describe())

print("\nPolicyholders above 100:")
print((age > 100).sum())

print("\nNegative ages:")
print((age < 0).sum())


# In[45]:


age_check = pd.DataFrame({
    'Police': df_clean['Police'],
    'QUOTE_DATE': quote_date,
    'P1_DOB': dob,
    'AGE': age
})

print(
    age_check[age_check['AGE'] > 100]
    .sort_values('AGE', ascending=False)
)


# In[46]:


cover_date = pd.to_datetime(
    df_clean['COVER_START'],
    errors='coerce',
    dayfirst=True
)

date_comparison = pd.DataFrame({
    'QUOTE_DATE': quote_date,
    'COVER_START': cover_date
})

date_comparison['DATE_DIFFERENCE_DAYS'] = (
    date_comparison['QUOTE_DATE'] -
    date_comparison['COVER_START']
).dt.days

print("DATE RELATIONSHIP")
print(
    pd.Series({
        'Cover before quote': (
            date_comparison['DATE_DIFFERENCE_DAYS'] > 0
        ).sum(),
        'Cover same as quote': (
            date_comparison['DATE_DIFFERENCE_DAYS'] == 0
        ).sum(),
        'Cover after quote': (
            date_comparison['DATE_DIFFERENCE_DAYS'] < 0
        ).sum(),
        'Missing dates': (
            date_comparison['DATE_DIFFERENCE_DAYS'].isna()
        ).sum()
    })
)

print("\nDATE DIFFERENCE SUMMARY")
print(date_comparison['DATE_DIFFERENCE_DAYS'].describe())


# In[47]:


# Rebuild date comparison
date_check = pd.DataFrame({
    'Police': df_clean['Police'],
    'QUOTE_DATE': pd.to_datetime(
        df_clean['QUOTE_DATE'], errors='coerce'
    ),
    'COVER_START': pd.to_datetime(
        df_clean['COVER_START'],
        errors='coerce',
        dayfirst=True
    )
})

date_check['DIFFERENCE_DAYS'] = (
    date_check['QUOTE_DATE'] -
    date_check['COVER_START']
)

# Classify date relationships

date_check['DATE_RELATIONSHIP'] = 'Missing'

date_check.loc[
    date_check['DIFFERENCE_DAYS'].dt.days > 0,
    'DATE_RELATIONSHIP'
] = 'Cover before quote'

date_check.loc[
    date_check['DIFFERENCE_DAYS'].dt.days == 0,
    'DATE_RELATIONSHIP'
] = 'Same date'

date_check.loc[
    date_check['DIFFERENCE_DAYS'].dt.days < 0,
    'DATE_RELATIONSHIP'
] = 'Cover after quote'

print("DATE RELATIONSHIP COUNTS")
print(date_check['DATE_RELATIONSHIP'].value_counts())

print("\nDATE DIFFERENCE SUMMARY")
print(date_check['DIFFERENCE_DAYS'].dt.days.describe())

print("\nEARLIEST COVER START RELATIVE TO QUOTE")
display(
    date_check.nsmallest(10, 'DIFFERENCE_DAYS')
)

print("\nLATEST COVER START RELATIVE TO QUOTE")
display(
    date_check.nlargest(10, 'DIFFERENCE_DAYS')
)


# In[48]:


# INVESTIGATION: EXTREME DATE DIFFERENCES

date_comparison['ABS_DIFFERENCE'] = (
    date_comparison['DATE_DIFFERENCE_DAYS'].abs()
)

print("DATE DIFFERENCE OUTLIERS")

print("\nDifferences greater than 365 days:")
print(
    (date_comparison['ABS_DIFFERENCE'] > 365).sum()
)

print("\nDifferences greater than 730 days:")
print(
    (date_comparison['ABS_DIFFERENCE'] > 730).sum()
)

print("\nLargest date differences:")

display(
    date_comparison
    .sort_values('ABS_DIFFERENCE', ascending=False)
    [['Police', 'QUOTE_DATE', 'COVER_START',
      'DATE_DIFFERENCE_DAYS', 'DATE_RELATIONSHIP']]
    .head(20)
)


# In[49]:


# REBUILD DATE COMPARISON DATAFRAME

date_comparison = pd.DataFrame({
    'Police': df_clean['Police'],
    'QUOTE_DATE': pd.to_datetime(
        df_clean['QUOTE_DATE'], errors='coerce'
    ),
    'COVER_START': pd.to_datetime(
        df_clean['COVER_START'],
        errors='coerce',
        dayfirst=True
    )
})

# Calculate date difference
# Positive = Cover started before quote
# Negative = Cover started after quote

date_comparison['DATE_DIFFERENCE_DAYS'] = (
    date_comparison['QUOTE_DATE'] -
    date_comparison['COVER_START']
).dt.days

# Classify date relationships

date_comparison['DATE_RELATIONSHIP'] = np.select(
    [
        date_comparison['DATE_DIFFERENCE_DAYS'] > 0,
        date_comparison['DATE_DIFFERENCE_DAYS'] < 0,
        date_comparison['DATE_DIFFERENCE_DAYS'] == 0
    ],
    [
        'Cover before quote',
        'Cover after quote',
        'Same date'
    ],
    default='Missing dates'
)

# Absolute date difference

date_comparison['ABS_DIFFERENCE'] = (
    date_comparison['DATE_DIFFERENCE_DAYS'].abs()
)

print("DATE COMPARISON COLUMNS:")
print(date_comparison.columns.tolist())

print("\nLARGEST DATE DIFFERENCES:")

display(
    date_comparison
    .sort_values('ABS_DIFFERENCE', ascending=False)
    [['Police', 'QUOTE_DATE', 'COVER_START',
      'DATE_DIFFERENCE_DAYS',
      'DATE_RELATIONSHIP']]
    .head(20)
)


# In[50]:


# INVESTIGATE EXTREME DATE RECORDS

# Count extreme differences by direction

print("EXTREME DATE DIFFERENCES")

print("\nCover before quote by more than 365 days:")
print(
    (date_comparison['DATE_DIFFERENCE_DAYS'] > 365).sum()
)

print("\nCover after quote by more than 365 days:")
print(
    (date_comparison['DATE_DIFFERENCE_DAYS'] < -365).sum()
)

# Inspect additional policy information

investigation_columns = [
    'Police',
    'QUOTE_DATE',
    'COVER_START',
    'MTA_DATE',
    'MTA_FLAG',
    'MTA_FAP',
    'MTA_APRP',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS'
]

available_columns = [
    col for col in investigation_columns
    if col in df_clean.columns
]

# Get 20 records with the largest date differences

extreme_indices = (
    date_comparison['ABS_DIFFERENCE']
    .nlargest(20)
    .index
)

extreme_records = df_clean.loc[
    extreme_indices, available_columns
].copy()

extreme_records['DATE_DIFFERENCE_DAYS'] = (
    date_comparison.loc[
        extreme_indices, 'DATE_DIFFERENCE_DAYS'
    ]
)

display(extreme_records)


# In[51]:


# INVESTIGATION: COVER START AFTER QUOTE

# Identify records with cover starting >365 days after quote

after_quote = date_comparison[
    date_comparison['DATE_DIFFERENCE_DAYS'] < -365
].copy()

print("TOTAL RECORDS:", len(after_quote))

# Date difference distribution
print("\nDATE GAP SUMMARY:")
print(
    after_quote['DATE_DIFFERENCE_DAYS']
    .abs()
    .describe()
)

# Inspect the 20 largest future cover-start gaps

print("\nLARGEST COVER-AFTER-QUOTE GAPS:")

display(
    after_quote
    .sort_values('DATE_DIFFERENCE_DAYS')
    [['Police', 'QUOTE_DATE', 'COVER_START',
      'DATE_DIFFERENCE_DAYS']]
    .head(20)
)

# Check quote year distribution

after_quote['QUOTE_YEAR'] = (
    after_quote['QUOTE_DATE'].dt.year
)

print("\nRECORDS BY QUOTE YEAR:")
display(
    after_quote['QUOTE_YEAR'].value_counts()
    .sort_index()
)

# Check MTA flag distribution

print("\nMTA FLAG DISTRIBUTION:")

display(
    df_clean.loc[
        after_quote.index, 'MTA_FLAG'
    ].value_counts(dropna=False)
)


# In[52]:


# INVESTIGATION: QUOTE YEAR VS COVER START YEAR

after_quote['COVER_YEAR'] = (
    after_quote['COVER_START'].dt.year
)

print("QUOTE YEAR VS COVER START YEAR")

year_comparison = pd.crosstab(
    after_quote['QUOTE_YEAR'],
    after_quote['COVER_YEAR'],
    margins=True
)

display(year_comparison)

# MTA FLAG VS EXTREME DATE DIFFERENCES

print("\nMTA FLAG VS DATE GAP")

mta_comparison = pd.crosstab(
    df_clean.loc[after_quote.index, 'MTA_FLAG'],
    after_quote['DATE_RELATIONSHIP']
    if 'DATE_RELATIONSHIP' in after_quote.columns
    else pd.Series(
        'Cover after quote',
        index=after_quote.index
    ),
    margins=True
)

display(mta_comparison)

# COVER START YEAR DISTRIBUTION

print("\nCOVER START YEAR DISTRIBUTION")

display(
    after_quote['COVER_YEAR']
    .value_counts()
    .sort_index()
)

# POLICY STATUS DISTRIBUTION

print("\nPOLICY STATUS DISTRIBUTION")

display(
    df_clean.loc[
        after_quote.index, 'POL_STATUS'
    ].value_counts(dropna=False)
)


# In[53]:


# FINAL DATE VALIDATION: GROUP COMPARISON

validation_df = date_comparison[
    ['DATE_DIFFERENCE_DAYS']
].copy()

validation_df['MTA_FLAG'] = df_clean['MTA_FLAG']
validation_df['POL_STATUS'] = df_clean['POL_STATUS']
validation_df['QUOTE_YEAR'] = (
    date_comparison['QUOTE_DATE'].dt.year
)

# Only records with both dates available
valid_dates = validation_df.dropna(
    subset=['DATE_DIFFERENCE_DAYS']
).copy()

# Identify extreme future cover-start dates
valid_dates['EXTREME_GAP'] = (
    valid_dates['DATE_DIFFERENCE_DAYS'] < -365
)

# MTA FLAG COMPARISON
print("EXTREME DATE GAP RATE BY MTA FLAG")

mta_gap_analysis = valid_dates.groupby(
    'MTA_FLAG', dropna=False
).agg(
    Total_Records=('EXTREME_GAP', 'size'),
    Extreme_Gaps=('EXTREME_GAP', 'sum'),
    Gap_Rate=('EXTREME_GAP', 'mean')
)

mta_gap_analysis['Gap_Rate'] *= 100

display(mta_gap_analysis.round(2))


# POLICY STATUS COMPARISON
print("\nEXTREME DATE GAP RATE BY POLICY STATUS")

status_gap_analysis = valid_dates.groupby(
    'POL_STATUS', dropna=False
).agg(
    Total_Records=('EXTREME_GAP', 'size'),
    Extreme_Gaps=('EXTREME_GAP', 'sum'),
    Gap_Rate=('EXTREME_GAP', 'mean')
)

status_gap_analysis['Gap_Rate'] *= 100

display(status_gap_analysis.round(2))


# QUOTE YEAR COMPARISON
print("\nEXTREME DATE GAP RATE BY QUOTE YEAR")

year_gap_analysis = valid_dates.groupby(
    'QUOTE_YEAR'
).agg(
    Total_Records=('EXTREME_GAP', 'size'),
    Extreme_Gaps=('EXTREME_GAP', 'sum'),
    Gap_Rate=('EXTREME_GAP', 'mean')
)

year_gap_analysis['Gap_Rate'] *= 100

display(year_gap_analysis.round(2))


# In[54]:


# Investigate extreme date gaps by year and policy characteristics

extreme_records = date_comparison[
    date_comparison['DATE_DIFFERENCE_DAYS'] < -365
].copy()

# Calculate delay in positive days
extreme_records['DELAY_DAYS'] = (
    -extreme_records['DATE_DIFFERENCE_DAYS']
)

# Summary of extreme records
print("EXTREME GAP SUMMARY")

print("\nDelay distribution:")
print(extreme_records['DELAY_DAYS'].describe())

# Examine records by quotation year
extreme_records['QUOTE_YEAR'] = (
    extreme_records['QUOTE_DATE'].dt.year
)

print("\nExtreme gaps by quotation year:")
display(
    extreme_records.groupby('QUOTE_YEAR')
    .agg(
        RECORDS=('Police', 'count'),
        AVG_DELAY=('DELAY_DAYS', 'mean'),
        MEDIAN_DELAY=('DELAY_DAYS', 'median'),
        MAX_DELAY=('DELAY_DAYS', 'max')
    ).round(2)
)

# Examine policy characteristics
investigation_cols = [
    'Police',
    'QUOTE_DATE',
    'COVER_START',
    'MTA_FLAG',
    'MTA_APRP',
    'MTA_FAP',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS'
]

investigation_cols = [
    col for col in investigation_cols
    if col in df_clean.columns
]

print("\nSample extreme-gap records:")
display(
    extreme_records[
        investigation_cols + ['DELAY_DAYS']
    ].head(25)
)


# In[55]:


# Reconnect extreme date-gap records with original policy attributes

investigation_cols = [
    'Police',
    'MTA_FLAG',
    'MTA_APRP',
    'MTA_FAP',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS'
]

# Check whether Police is unique in the original dataset
print("Original policy identifier checks:")
print("Total records:", len(df_clean))
print("Unique policies:", df_clean['Police'].nunique())
print("Duplicate policies:", df_clean['Police'].duplicated().sum())

# Merge policy attributes with extreme date-gap records
extreme_investigation = extreme_records.merge(
    df_clean[investigation_cols],
    on='Police',
    how='left',
    validate='one_to_one'
)

# Display selected records
print("\nSAMPLE EXTREME-GAP RECORDS")

display(
    extreme_investigation[
        [
            'Police',
            'QUOTE_DATE',
            'COVER_START',
            'DELAY_DAYS',
            'MTA_FLAG',
            'MTA_APRP',
            'MTA_FAP',
            'LAST_ANN_PREM_GROSS',
            'POL_STATUS'
        ]
    ].head(25)
)

# Check whether any policy attributes failed to match
print("\nUNMATCHED POLICY RECORDS:")

print(
    extreme_investigation['MTA_FLAG'].isna().sum()
)


# In[56]:


# FINAL DATE GAP INVESTIGATION
# Compare extreme-gap records against normal records

# Merge all date-comparable records with policy attributes
date_analysis = date_comparison.merge(
    df_clean[
        [
            'Police',
            'MTA_FLAG',
            'MTA_APRP',
            'MTA_FAP',
            'LAST_ANN_PREM_GROSS',
            'POL_STATUS'
        ]
    ],
    on='Police',
    how='left',
    validate='one_to_one'
)

# Create investigation categories
date_analysis['EXTREME_GAP'] = (
    date_analysis['DATE_DIFFERENCE_DAYS'] < -365
)

date_analysis['QUOTE_YEAR'] = (
    date_analysis['QUOTE_DATE'].dt.year
)

print("TOTAL DATE-COMPARABLE RECORDS:",
      len(date_analysis))

print("EXTREME GAP RECORDS:",
      date_analysis['EXTREME_GAP'].sum())

print("EXTREME GAP RATE:",
      round(date_analysis['EXTREME_GAP'].mean() * 100, 2), "%")


# Function to compare extreme-gap rates
def gap_summary(column):

    result = date_analysis.groupby(
        column, dropna=False
    ).agg(
        TOTAL_RECORDS=('EXTREME_GAP', 'size'),
        EXTREME_GAPS=('EXTREME_GAP', 'sum')
    )

    result['GAP_RATE_%'] = (
        result['EXTREME_GAPS'] /
        result['TOTAL_RECORDS'] * 100
    )

    return result.round(2)


print("\n1. EXTREME GAPS BY MTA FLAG")
display(gap_summary('MTA_FLAG'))

print("\n2. EXTREME GAPS BY POLICY STATUS")
display(gap_summary('POL_STATUS'))

print("\n3. EXTREME GAPS BY QUOTATION YEAR")
display(gap_summary('QUOTE_YEAR'))


# Premium comparison among MTA transactions only
mta_comparison = date_analysis[
    date_analysis['MTA_FLAG'] == 'Y'
].copy()

print("\n4. MTA PREMIUM COMPARISON")

premium_summary = mta_comparison.groupby(
    'EXTREME_GAP'
).agg(
    RECORDS=('Police', 'count'),
    APRP_COUNT=('MTA_APRP', 'count'),
    APRP_MEAN=('MTA_APRP', 'mean'),
    APRP_MEDIAN=('MTA_APRP', 'median'),
    FAP_MEAN=('MTA_FAP', 'mean'),
    FAP_MEDIAN=('MTA_FAP', 'median'),
    ANNUAL_PREMIUM_MEAN=('LAST_ANN_PREM_GROSS', 'mean'),
    ANNUAL_PREMIUM_MEDIAN=('LAST_ANN_PREM_GROSS', 'median')
).round(2)

display(premium_summary)

print("\nEXTREME GAP LABEL:")
print("True = Cover starts more than 365 days after quote")
print("False = All other date relationships")


# In[57]:


# CORRECTED DATE GAP INVESTIGATION

# Retain only records with valid date comparisons
valid_date_analysis = date_analysis[
    date_analysis['DATE_DIFFERENCE_DAYS'].notna()
].copy()

print("VALID DATE COMPARISONS:", len(valid_date_analysis))

valid_date_analysis['EXTREME_GAP'] = (
    valid_date_analysis['DATE_DIFFERENCE_DAYS'] < -365
)

print("EXTREME GAPS:",
      valid_date_analysis['EXTREME_GAP'].sum())

print("OVERALL EXTREME GAP RATE:",
      round(valid_date_analysis['EXTREME_GAP'].mean() * 100, 2), "%")


# Recalculate subgroup rates
def corrected_gap_summary(column):

    result = valid_date_analysis.groupby(
        column, dropna=False
    ).agg(
        TOTAL_RECORDS=('EXTREME_GAP', 'size'),
        EXTREME_GAPS=('EXTREME_GAP', 'sum')
    )

    result['GAP_RATE_%'] = (
        result['EXTREME_GAPS'] /
        result['TOTAL_RECORDS'] * 100
    )

    return result.round(2)


print("\n1. MTA FLAG")
display(corrected_gap_summary('MTA_FLAG'))

print("\n2. POLICY STATUS")
display(corrected_gap_summary('POL_STATUS'))

print("\n3. QUOTATION YEAR")
display(corrected_gap_summary('QUOTE_YEAR'))


# Corrected premium comparison
valid_mta = valid_date_analysis[
    valid_date_analysis['MTA_FLAG'] == 'Y'
].copy()

print("\n4. PREMIUM COMPARISON - VALID DATE RECORDS")

display(
    valid_mta.groupby('EXTREME_GAP').agg(
        RECORDS=('Police', 'count'),
        APRP_MEAN=('MTA_APRP', 'mean'),
        APRP_MEDIAN=('MTA_APRP', 'median'),
        FAP_MEAN=('MTA_FAP', 'mean'),
        FAP_MEDIAN=('MTA_FAP', 'median'),
        ANNUAL_PREMIUM_MEAN=('LAST_ANN_PREM_GROSS', 'mean'),
        ANNUAL_PREMIUM_MEDIAN=('LAST_ANN_PREM_GROSS', 'median')
    ).round(2)
)


# In[58]:


# Final date relationship validation

print("DATE RELATIONSHIP DISTRIBUTION")
print(date_comparison['DATE_RELATIONSHIP'].value_counts(dropna=False))

print("\nEXTREME GAP VALIDATION")

print("Coverage before quote >365 days:",
      (date_comparison['DATE_DIFFERENCE_DAYS'] > 365).sum())

print("Coverage after quote >365 days:",
      (date_comparison['DATE_DIFFERENCE_DAYS'] < -365).sum())

print("\nVALID DATE COMPARISONS:",
      date_comparison['DATE_DIFFERENCE_DAYS'].notna().sum())


# In[59]:


# Investigate negative premium records

premium_columns = [
    'MTA_FAP',
    'MTA_APRP',
    'LAST_ANN_PREM_GROSS'
]

for col in premium_columns:

    print("\n" + "="*50)
    print("VARIABLE:", col)

    negative_records = df_clean[df_clean[col] < 0]

    print("Negative records:", len(negative_records))

    display(
        negative_records[
            ['Police', 'MTA_FLAG', 'MTA_FAP',
             'MTA_APRP', 'LAST_ANN_PREM_GROSS',
             'POL_STATUS', 'QUOTE_DATE']
        ].head(20)
    )


# In[60]:


# INVESTIGATION: NEGATIVE PREMIUM RELATIONSHIPS

# Check whether negative FAP and annual premium
# records are identical

negative_fap = df_clean[df_clean['MTA_FAP'] < 0]
negative_annual = df_clean[df_clean['LAST_ANN_PREM_GROSS'] < 0]

print("NEGATIVE VALUE OVERLAP")
print("Negative FAP:", len(negative_fap))
print("Negative Annual Premium:", len(negative_annual))

print("Same policies:",
      set(negative_fap['Police']) == set(negative_annual['Police']))

# Check whether negative APRP records have MTA flag Y

negative_aprp = df_clean[df_clean['MTA_APRP'] < 0]

print("\nNEGATIVE APRP BY MTA FLAG")
print(negative_aprp['MTA_FLAG'].value_counts(dropna=False))

print("\nNEGATIVE APRP BY POLICY STATUS")
print(negative_aprp['POL_STATUS'].value_counts(dropna=False))

# Check premium relationship

print("\nPREMIUM RELATIONSHIP")

print(
    negative_aprp[
        ['MTA_FAP', 'MTA_APRP', 'LAST_ANN_PREM_GROSS']
    ].describe()
)

print("\nNEGATIVE APRP WITH POSITIVE ANNUAL PREMIUM:",
      ((negative_aprp['LAST_ANN_PREM_GROSS'] > 0)).sum())

print("\nNEGATIVE APRP WITH NEGATIVE ANNUAL PREMIUM:",
      ((negative_aprp['LAST_ANN_PREM_GROSS'] < 0)).sum())


# In[61]:


# FINAL NEGATIVE PREMIUM INVESTIGATION

# Verify FAP and annual premium equality

negative_fap_records = df_clean[
    df_clean['MTA_FAP'] < 0
]

print("FAP AND ANNUAL PREMIUM COMPARISON")

print(
    "Exact amount matches:",
    (negative_fap_records['MTA_FAP'] ==
     negative_fap_records['LAST_ANN_PREM_GROSS']).sum()
)

print(
    "Amount differences:",
    (negative_fap_records['MTA_FAP'] !=
     negative_fap_records['LAST_ANN_PREM_GROSS']).sum()
)

# Investigate the 23 exceptional records

exceptional_records = df_clean[
    (df_clean['MTA_APRP'] < 0) &
    (df_clean['LAST_ANN_PREM_GROSS'] < 0)
]

display(
    exceptional_records[
        ['Police', 'MTA_FLAG', 'MTA_FAP',
         'MTA_APRP', 'LAST_ANN_PREM_GROSS',
         'POL_STATUS', 'QUOTE_DATE']
    ]
)

# Compare negative APRP with non-negative APRP

print("\nMTA_APRP DISTRIBUTION BY SIGN")

print(
    pd.cut(
        df_clean['MTA_APRP'],
        bins=[-float('inf'), -0.01, 0, float('inf')],
        labels=['Negative', 'Zero', 'Positive']
    ).value_counts()
)


# In[62]:


# NUMERICAL FEATURE DISTRIBUTION

numeric_columns = df_clean.select_dtypes(
    include=['number']
).columns.tolist()

numeric_summary = df_clean[numeric_columns].describe().T

numeric_summary['Missing'] = df_clean[numeric_columns].isna().sum()

numeric_summary['Missing_Percentage'] = (
    df_clean[numeric_columns].isna().mean() * 100
).round(2)

numeric_summary['Skewness'] = (
    df_clean[numeric_columns].skew()
).round(2)

numeric_summary['Zero_Count'] = (
    (df_clean[numeric_columns] == 0).sum()
)

display(
    numeric_summary.sort_values(
        by='Skewness',
        ascending=False
    )
)


# In[63]:


# FEATURE CLASSIFICATION AND QUALITY INVESTIGATION

# Check identifier column
print("IDENTIFIER INVESTIGATION")

if 'I' in df_clean.columns:
    print("Unique identifiers:", df_clean['I'].nunique())
    print("Total records:", len(df_clean))
    print("Is unique:", df_clean['I'].is_unique)

# Check constant and fully missing variables

print("\nCONSTANT / FULLY MISSING VARIABLES")

for col in df_clean.columns:

    unique_count = df_clean[col].nunique(dropna=True)
    missing_pct = df_clean[col].isna().mean() * 100

    if unique_count <= 1 or missing_pct == 100:
        print(
            col,
            "| Unique:", unique_count,
            "| Missing %:", round(missing_pct, 2)
        )

# Investigate numerical category codes

categorical_numeric = [
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'PROP_TYPE',
    'OWNERSHIP_TYPE',
    'LISTED',
    'RISK_RATED_AREA_B',
    'RISK_RATED_AREA_C'
]

for col in categorical_numeric:

    if col in df_clean.columns:

        print("\nVARIABLE:", col)
        print("Unique values:", df_clean[col].nunique())
        print("Value distribution:")

        display(
            df_clean[col]
            .value_counts(dropna=False)
            .head(20)
        )

# Investigate zero concentrations

zero_variables = [
    'PAYING_GUESTS',
    'SPEC_ITEM_PREM',
    'SPEC_SUM_INSURED',
    'MAX_DAYS_UNOCC'
]

for col in zero_variables:

    if col in df_clean.columns:

        print("\nVARIABLE:", col)

        print("Zero count:",
              (df_clean[col] == 0).sum())

        print("Missing count:",
              df_clean[col].isna().sum())

        print("Non-zero count:",
              (df_clean[col] > 0).sum())

# Check payment frequency

if 'PAYMENT_FREQUENCY' in df_clean.columns:

    print("\nPAYMENT FREQUENCY")
    print(df_clean['PAYMENT_FREQUENCY'].value_counts(dropna=False))


# In[64]:


# MISSINGNESS PATTERN INVESTIGATION

property_columns = [
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'PROP_TYPE',
    'OWNERSHIP_TYPE',
    'LISTED',
    'BEDROOMS',
    'YEARBUILT',
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS'
]

available_columns = [
    col for col in property_columns
    if col in df_clean.columns
]

# Missing values by record

missing_pattern = df_clean[available_columns].isna()

df_clean['PROPERTY_MISSING_COUNT'] = (
    missing_pattern.sum(axis=1)
)

print("PROPERTY MISSINGNESS DISTRIBUTION")

print(
    df_clean['PROPERTY_MISSING_COUNT']
    .value_counts()
    .sort_index()
)

# Records with all property fields missing

all_missing = missing_pattern.all(axis=1).sum()

print("\nAll property fields missing:", all_missing)

# Records with no property fields missing

no_missing = (~missing_pattern).all(axis=1).sum()

print("No property fields missing:", no_missing)

# Compare missingness with premium

print("\nMISSINGNESS VS PREMIUM")

missing_premium = df_clean.groupby(
    'PROPERTY_MISSING_COUNT'
)['LAST_ANN_PREM_GROSS'].agg(
    ['count', 'mean', 'median']
)

display(missing_premium)

# Verify identifier

print("\nPOLICY IDENTIFIER CHECK")

print("Unique policies:", df_clean['Police'].nunique())
print("Duplicate policies:", df_clean['Police'].duplicated().sum())



# In[65]:


# INVESTIGATING THE TWO PROPERTY DATA POPULATIONS

# Create temporary analytical groups
analysis_group = pd.Series(
    'Complete Property Data',
    index=df_clean.index
)

analysis_group[
    df_clean['PROPERTY_MISSING_COUNT'] == 9
] = 'Missing Property Data'

# Population size
print("POPULATION DISTRIBUTION")

print(
    analysis_group.value_counts()
)

print("\nPOPULATION PERCENTAGE")

print(
    analysis_group.value_counts(normalize=True).mul(100).round(2)
)

# Quotation year comparison
print("\nQUOTE YEAR DISTRIBUTION")

quote_year = pd.to_datetime(
    df_clean['QUOTE_DATE'],
    errors='coerce'
).dt.year

display(
    pd.crosstab(
        analysis_group,
        quote_year,
        normalize='index'
    ).mul(100).round(2)
)

# MTA flag comparison
print("\nMTA FLAG DISTRIBUTION")

display(
    pd.crosstab(
        analysis_group,
        df_clean['MTA_FLAG'],
        normalize='index'
    ).mul(100).round(2)
)

# Policy status comparison
print("\nPOLICY STATUS DISTRIBUTION")

display(
    pd.crosstab(
        analysis_group,
        df_clean['POL_STATUS'],
        normalize='index'
    ).mul(100).round(2)
)

# MTA-related information availability
mta_columns = [
    'MTA_DATE',
    'MTA_FLAG',
    'MTA_APPR',
    'MTA_FAP'
]

print("\nMTA INFORMATION AVAILABILITY")

for col in mta_columns:

    if col in df_clean.columns:

        print("\n", col)

        result = df_clean.groupby(
            analysis_group
        )[col].apply(
            lambda x: x.notna().mean() * 100
        )

        print(result.round(2))

# Premium comparison
print("\nPREMIUM COMPARISON")

display(
    df_clean.groupby(analysis_group)[
        'LAST_ANN_PREM_GROSS'
    ].agg(
        ['count', 'mean', 'median', 'std', 'min', 'max']
    ).round(2)
)


# In[66]:


# INVESTIGATION: STRUCTURAL DIFFERENCES BETWEEN POPULATIONS

# Create population groups
groups = df_clean['PROPERTY_MISSING_COUNT'].map({
    0: 'Complete Property',
    9: 'Missing Property'
})

# Quotation year: ACTUAL COUNTS
quote_year = pd.to_datetime(
    df_clean['QUOTE_DATE'],
    errors='coerce'
).dt.year

print("RECORD COUNTS BY QUOTATION YEAR")

display(
    pd.crosstab(
        groups,
        quote_year,
        margins=True
    )
)

# Policy status: ACTUAL COUNTS
print("\nPOLICY STATUS BY POPULATION")

display(
    pd.crosstab(
        groups,
        df_clean['POL_STATUS'],
        margins=True
    )
)

# Annual premium availability
print("\nANNUAL PREMIUM AVAILABILITY")

premium_availability = df_clean.groupby(groups)[
    'LAST_ANN_PREM_GROSS'
].agg(
    Total_Records='size',
    Available='count'
)

premium_availability['Missing'] = (
    premium_availability['Total_Records']
    - premium_availability['Available']
)

premium_availability['Missing_Percentage'] = (
    premium_availability['Missing']
    / premium_availability['Total_Records'] * 100
)

display(premium_availability.round(2))

# MTA flag: ACTUAL COUNTS
print("\nMTA FLAG COUNTS BY POPULATION")

display(
    pd.crosstab(
        groups,
        df_clean['MTA_FLAG'],
        margins=True,
        dropna=False
    )
)

# Premium availability by quotation year
print("\nPREMIUM AVAILABILITY BY QUOTATION YEAR")

premium_by_year = pd.DataFrame({
    'GROUP': groups,
    'QUOTE_YEAR': quote_year,
    'PREMIUM_AVAILABLE':
        df_clean['LAST_ANN_PREM_GROSS'].notna()
})

display(
    premium_by_year.groupby(
        ['GROUP', 'QUOTE_YEAR']
    )['PREMIUM_AVAILABLE']
    .agg(['count', 'sum'])
)


# In[67]:


import pandas as pd
import numpy as np

# Create a consolidated data quality report
data_audit = pd.DataFrame({
    'Column': df_clean.columns,
    'Data_Type': df_clean.dtypes.astype(str).values,
    'Total_Records': len(df_clean),
    'Non_Missing': df_clean.notna().sum().values,
    'Missing': df_clean.isna().sum().values,
    'Missing_Percentage': (
        df_clean.isna().mean().values * 100
    ).round(2),
    'Unique_Values': df_clean.nunique().values
})

# Classify variables
def classify_variable(col):
    if col in ['Police']:
        return 'Identifier'
    elif pd.api.types.is_datetime64_any_dtype(df_clean[col]):
        return 'Date'
    elif pd.api.types.is_numeric_dtype(df_clean[col]):
        return 'Numerical'
    else:
        return 'Categorical / Object'

data_audit['Variable_Type'] = [
    classify_variable(col) for col in df_clean.columns
]

# Sort by missing percentage
data_audit = data_audit.sort_values(
    'Missing_Percentage',
    ascending=False
)

print("DATASET AUDIT SUMMARY")
print("Total records:", len(df_clean))
print("Total columns:", len(df_clean.columns))

display(data_audit)


# In[68]:


# FINAL DATA QUALITY AUDIT

import pandas as pd
import numpy as np

# Create a separate working copy
task1_audit = df_clean.copy()

# Convert dates for validation
task1_audit['QUOTE_DT'] = pd.to_datetime(
    task1_audit['QUOTE_DATE'], errors='coerce'
)

task1_audit['COVER_DT'] = pd.to_datetime(
    task1_audit['COVER_START'], errors='coerce', dayfirst=True
)

task1_audit['DOB_DT'] = pd.to_datetime(
    task1_audit['P1_DOB'], errors='coerce', dayfirst=True
)

# Calculate age at quotation
task1_audit['AGE_AT_QUOTE'] = (
    (task1_audit['QUOTE_DT'] - task1_audit['DOB_DT']).dt.days
    / 365.25
)

# Calculate cover start delay relative to quotation
task1_audit['DELAY_DAYS'] = (
    task1_audit['COVER_DT'] - task1_audit['QUOTE_DT']
).dt.days

# Create quality flags
task1_audit['INVALID_AGE'] = (
    (task1_audit['AGE_AT_QUOTE'] < 0) |
    (task1_audit['AGE_AT_QUOTE'] > 100)
)

task1_audit['EXTREME_COVER_DELAY'] = (
    task1_audit['DELAY_DAYS'] > 365
)

task1_audit['NEGATIVE_MTA_FAP'] = (
    task1_audit['MTA_FAP'] < 0
)

task1_audit['NEGATIVE_MTA_APRP'] = (
    task1_audit['MTA_APRP'] < 0
)

# Consolidated audit summary
quality_summary = pd.DataFrame({
    'Issue': [
        'Invalid age',
        'Cover delay greater than 365 days',
        'Negative MTA_FAP',
        'Negative MTA_APRP',
        'Missing quotation date',
        'Missing cover start date',
        'Missing date of birth'
    ],
    'Records': [
        task1_audit['INVALID_AGE'].sum(),
        task1_audit['EXTREME_COVER_DELAY'].sum(),
        task1_audit['NEGATIVE_MTA_FAP'].sum(),
        task1_audit['NEGATIVE_MTA_APRP'].sum(),
        task1_audit['QUOTE_DT'].isna().sum(),
        task1_audit['COVER_DT'].isna().sum(),
        task1_audit['DOB_DT'].isna().sum()
    ]
})

print("FINAL DATA QUALITY AUDIT")
display(quality_summary)


# In[69]:


# INVESTIGATE DATE PARSING

date_columns = ['QUOTE_DATE', 'COVER_START', 'P1_DOB']

for col in date_columns:

    print(f"\n{'='*45}")
    print("COLUMN:", col)
    print("Original data type:", df_clean[col].dtype)
    print("Original missing:", df_clean[col].isna().sum())

    print("\nOriginal sample values:")
    print(df_clean[col].dropna().astype(str).head(15).to_list())

    parsed = pd.to_datetime(
        df_clean[col],
        errors='coerce',
        dayfirst=True,
        format='mixed'
    )

    print("\nSuccessfully parsed:", parsed.notna().sum())
    print("Failed parsing:", (
        df_clean[col].notna() & parsed.isna()
    ).sum())

    print("Parsed sample:")
    print(parsed.dropna().head(10))


# In[70]:


# INVESTIGATE MISSING DATA PATTERNS

missing_check = pd.DataFrame({
    'QUOTE_DATE_MISSING': task1_audit['QUOTE_DT'].isna(),
    'COVER_START_MISSING': task1_audit['COVER_DT'].isna(),
    'DOB_MISSING': task1_audit['DOB_DT'].isna()
})

print("MISSING DATA COMBINATIONS")
display(
    missing_check.value_counts(dropna=False)
    .reset_index(name='RECORD_COUNT')
)

# Compare missing dates with property data availability
missing_check['PROPERTY_DATA_MISSING'] = (
    task1_audit['ROOF_CONSTRUCTION'].isna()
)

print("\nMISSING DATES VS PROPERTY DATA")
display(pd.crosstab(
    missing_check['PROPERTY_DATA_MISSING'],
    missing_check['QUOTE_DATE_MISSING'],
    margins=True
))

# Check whether missing cover start and DOB overlap
print("\nCOVER START AND DOB MISSINGNESS MATCH:")
print(
    (missing_check['COVER_START_MISSING'] ==
     missing_check['DOB_MISSING']).all()
)

# Check original dataset size
print("\nTOTAL RECORDS:", len(task1_audit))
print("UNIQUE POLICIES:", task1_audit['Police'].nunique())


# In[71]:


# CREATE CLEANED ANALYTICAL DATAFRAME

df_task1_clean = task1_audit.copy()

# Standardised date columns
df_task1_clean['QUOTE_DATE_CLEAN'] = df_task1_clean['QUOTE_DT']
df_task1_clean['COVER_START_CLEAN'] = df_task1_clean['COVER_DT']
df_task1_clean['DOB_CLEAN'] = df_task1_clean['DOB_DT']

# Missing data indicators
df_task1_clean['QUOTE_DATE_MISSING'] = (
    df_task1_clean['QUOTE_DT'].isna()
)

df_task1_clean['COVER_START_MISSING'] = (
    df_task1_clean['COVER_DT'].isna()
)

df_task1_clean['DOB_MISSING'] = (
    df_task1_clean['DOB_DT'].isna()
)

df_task1_clean['PROPERTY_DATA_MISSING'] = (
    df_task1_clean['ROOF_CONSTRUCTION'].isna()
)

# Data quality flags
df_task1_clean['AGE_QUALITY_FLAG'] = (
    df_task1_clean['INVALID_AGE']
)

df_task1_clean['DATE_GAP_FLAG'] = (
    df_task1_clean['EXTREME_COVER_DELAY'] |
    (df_task1_clean['DELAY_DAYS'] < -365)
)

df_task1_clean['NEGATIVE_PREMIUM_FLAG'] = (
    df_task1_clean['NEGATIVE_MTA_FAP'] |
    df_task1_clean['NEGATIVE_MTA_APRP']
)

# Final validation
print("CLEANED DATAFRAME SUMMARY")
print("Total records:", len(df_task1_clean))
print("Unique policies:", df_task1_clean['Police'].nunique())
print("Duplicate policies:", df_task1_clean['Police'].duplicated().sum())

print("\nDATE COMPLETENESS")
print("Quote dates:", df_task1_clean['QUOTE_DATE_CLEAN'].notna().sum())
print("Cover dates:", df_task1_clean['COVER_START_CLEAN'].notna().sum())
print("DOB:", df_task1_clean['DOB_CLEAN'].notna().sum())

print("\nQUALITY FLAGS")
print("Invalid age:", df_task1_clean['AGE_QUALITY_FLAG'].sum())
print("Extreme date gaps:", df_task1_clean['DATE_GAP_FLAG'].sum())
print("Negative premium records:", df_task1_clean['NEGATIVE_PREMIUM_FLAG'].sum())

print("\nFINAL SHAPE:", df_task1_clean.shape)


# In[72]:


# FINAL VARIABLE ASSESSMENT

variable_assessment = pd.DataFrame({
    'Data_Type': df_task1_clean.dtypes.astype(str),
    'Unique_Values': df_task1_clean.nunique(),
    'Missing_Count': df_task1_clean.isna().sum(),
    'Missing_Percentage': (
        df_task1_clean.isna().mean() * 100
    ).round(2)
})

variable_assessment['Zero_Count'] = [
    (df_task1_clean[col] == 0).sum()
    if pd.api.types.is_numeric_dtype(df_task1_clean[col])
    else np.nan
    for col in df_task1_clean.columns
]

variable_assessment['Assessment'] = 'Review'

variable_assessment.loc[
    variable_assessment['Missing_Percentage'] == 100,
    'Assessment'
] = 'Fully Missing'

variable_assessment.loc[
    variable_assessment['Unique_Values'] <= 1,
    'Assessment'
] = 'Constant / Non-informative'

variable_assessment.loc[
    (variable_assessment['Missing_Percentage'] > 0) &
    (variable_assessment['Missing_Percentage'] < 100),
    'Assessment'
] = 'Missing Values - Review'

print("FINAL VARIABLE ASSESSMENT")
display(variable_assessment)

print("\nVARIABLE ASSESSMENT COUNTS")
display(variable_assessment['Assessment'].value_counts())


# In[74]:


# FINAL VALIDATION

print("FINAL DATAFRAME VALIDATION")

print("\n1. DATAFRAME DIMENSIONS")
print(df_task1_clean.shape)

print("\n2. ORIGINAL VS CLEANED RECORDS")
print("Original:", len(task1_audit))
print("Cleaned:", len(df_task1_clean))

print("\n3. POLICY IDENTIFIER VALIDATION")
print("Original unique policies:",
      task1_audit['Police'].nunique())

print("Cleaned unique policies:",
      df_task1_clean['Police'].nunique())

print("\n4. ORIGINAL COLUMN PRESERVATION")
original_columns = list(task1_audit.columns)

print("Original columns:", len(original_columns))
print("Missing original columns:",
      [c for c in original_columns
       if c not in df_task1_clean.columns])

print("\n5. NEW CLEANING COLUMNS")
print([c for c in df_task1_clean.columns
       if c not in task1_audit.columns])

print("\n6. MISSING DATA SUMMARY")
print("Total missing values:",
      df_task1_clean.isna().sum().sum())

print("\n7. FINAL RECORD CHECK")
print("Records retained:",
      len(df_task1_clean) == len(task1_audit))


# In[75]:


# TASK 2: SUBSETTING DATA

# Select important analytical variables

selected_columns = [
    'Police',
    'QUOTE_DATE_CLEAN',
    'COVER_START_CLEAN',
    'DOB_CLEAN',
    'AGE_AT_QUOTE',
    'PROP_TYPE',
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'OWNERSHIP_TYPE',
    'BEDROOMS',
    'YEARBUILT',
    'RISK_RATED_AREA_B',
    'RISK_RATED_AREA_C',
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS',
    'MTA_FAP',
    'MTA_APRP',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS',
    'MTA_FLAG',
    'PROPERTY_DATA_MISSING'
]

# Create a smaller dataframe
df_task2_selected = df_task1_clean[selected_columns].copy()

# Validate the subset
print("TASK 2: SELECTED DATAFRAME")

print("Original dataframe shape:",
      df_task1_clean.shape)

print("Subset dataframe shape:",
      df_task2_selected.shape)

print("\nSelected variables:")
print(df_task2_selected.columns.tolist())

print("\nSample records:")
display(df_task2_selected.head(10))


# In[76]:


# SUBSETTING OBSERVATIONS

# Policies with complete property data
df_complete_property = df_task2_selected[
    df_task2_selected['PROPERTY_DATA_MISSING'] == False
].copy()

# Policies with missing property data
df_missing_property = df_task2_selected[
    df_task2_selected['PROPERTY_DATA_MISSING'] == True
].copy()

# Policies with MTA activity
df_mta_yes = df_task2_selected[
    df_task2_selected['MTA_FLAG'] == 'Y'
].copy()

# Live policies
df_live_policies = df_task2_selected[
    df_task2_selected['POL_STATUS'] == 'Live'
].copy()


# DISPLAY SUBSET SUMMARY

subset_summary = pd.DataFrame({
    'Subset': [
        'Complete Property Data',
        'Missing Property Data',
        'MTA Policies',
        'Live Policies'
    ],
    'Records': [
        len(df_complete_property),
        len(df_missing_property),
        len(df_mta_yes),
        len(df_live_policies)
    ],
    'Columns': [
        df_complete_property.shape[1],
        df_missing_property.shape[1],
        df_mta_yes.shape[1],
        df_live_policies.shape[1]
    ]
})

print("TASK 2: OBSERVATION SUBSETTING")
display(subset_summary)

print("\nSAMPLE: COMPLETE PROPERTY DATA")
display(df_complete_property.head())

print("\nSAMPLE: MTA POLICIES")
display(df_mta_yes.head())


# In[77]:


# MULTI-CONDITION SUBSETTING

# Live policies with complete property data
df_live_complete = df_task2_selected[
    (df_task2_selected['POL_STATUS'] == 'Live') &
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False)
].copy()

# MTA policies with complete property data
df_mta_complete = df_task2_selected[
    (df_task2_selected['MTA_FLAG'] == 'Y') &
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False)
].copy()

# Select only specific columns from the subset
df_final_subset = df_live_complete[
    [
        'Police',
        'AGE_AT_QUOTE',
        'PROP_TYPE',
        'BEDROOMS',
        'SUM_INSURED_BUILDINGS',
        'SUM_INSURED_CONTENTS',
        'LAST_ANN_PREM_GROSS',
        'POL_STATUS'
    ]
].copy()

# Validate results
print("MULTI-CONDITION SUBSETTING")

print("\nLive + Complete Property:",
      df_live_complete.shape)

print("MTA + Complete Property:",
      df_mta_complete.shape)

print("Final Selected Subset:",
      df_final_subset.shape)

print("\nFINAL SUBSET SAMPLE")
display(df_final_subset.head(10))


# In[1]:


# FINAL VALIDATION

print("TASK 2 FINAL VALIDATION")

print("\n1. POLICY IDENTIFIER CHECK")
print("Unique policies:", df_final_subset['Police'].nunique())
print("Duplicate policies:", df_final_subset['Police'].duplicated().sum())

print("\n2. FILTER VALIDATION")
print("Non-live policies:",
      (df_final_subset['POL_STATUS'] != 'Live').sum())

print("Missing property records:",
      df_live_complete['PROPERTY_DATA_MISSING'].sum())

print("\n3. DATAFRAME VALIDATION")
print("Final dataframe shape:", df_final_subset.shape)
print("Missing values:", df_final_subset.isna().sum().sum())

print("\n4. FINAL COLUMN LIST")
print(df_final_subset.columns.tolist())


# In[2]:


# Final VALIDATION

print("TASK 2 FINAL VALIDATION")

print("\n1. POLICY IDENTIFIER CHECK")
print("Unique policies:", df_final_subset['Police'].nunique())
print("Duplicate policies:", df_final_subset['Police'].duplicated().sum())

print("\n2. FILTER VALIDATION")
print("Non-live policies:",
      (df_final_subset['POL_STATUS'] != 'Live').sum())

print("Missing property records:",
      df_live_complete['PROPERTY_DATA_MISSING'].sum())

print("\n3. DATAFRAME VALIDATION")
print("Final dataframe shape:", df_final_subset.shape)
print("Missing values:", df_final_subset.isna().sum().sum())

print("\n4. FINAL COLUMN LIST")
print(df_final_subset.columns.tolist())


# In[3]:


df_live_complete = df_task2_selected[
    (df_task2_selected['POL_STATUS'] == 'Live') &
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False)
].copy()

df_mta_complete = df_task2_selected[
    (df_task2_selected['MTA_FLAG'] == 'Y') &
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False)
].copy()

df_final_subset = df_live_complete[
    [
        'Police',
        'AGE_AT_QUOTE',
        'PROP_TYPE',
        'BEDROOMS',
        'SUM_INSURED_BUILDINGS',
        'SUM_INSURED_CONTENTS',
        'LAST_ANN_PREM_GROSS',
        'POL_STATUS'
    ]
].copy()


# In[4]:


print('df_task1_clean' in globals())


# In[83]:


# CHECK AVAILABLE DATAFRAMES

for name, obj in globals().copy().items():
    if isinstance(obj, pd.DataFrame):
        print(f"{name}: {obj.shape}")


# In[84]:


# VERIFY CLEANED DATAFRAME

print("DF_CLEAN SHAPE:", df_clean.shape)
print("\nAVAILABLE COLUMNS:")
print(df_clean.columns.tolist())

print("\nCHECK REQUIRED COLUMNS:")

required_columns = [
    'Police',
    'QUOTE_DT',
    'COVER_DT',
    'DOB_DT',
    'PROP_TYPE',
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'OWNERSHIP_TYPE',
    'BEDROOMS',
    'YEARBUILT',
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS',
    'MTA_FLAG'
]

for col in required_columns:
    print(col, ":", col in df_clean.columns)


# In[85]:


# DATE AND DERIVED VARIABLE DIAGNOSTIC

date_columns = ['QUOTE_DATE', 'COVER_START', 'P1_DOB']

print("DATE COLUMN DETAILS")

for col in date_columns:
    print("\nCOLUMN:", col)
    print("Data type:", df_clean[col].dtype)
    print("Missing:", df_clean[col].isna().sum())
    print("Sample values:")
    print(df_clean[col].dropna().head(5).tolist())

print("\nDERIVED VARIABLE CHECK")

derived_columns = [
    'AGE_AT_QUOTE',
    'DELAY_DAYS',
    'INVALID_AGE',
    'EXTREME_COVER_DELAY',
    'NEGATIVE_MTA_FAP',
    'NEGATIVE_MTA_APRP'
]

for col in derived_columns:
    print(col, ":", col in df_clean.columns)


# In[86]:


# RESTORE AUDIT DATAFRAME

task1_audit = df_clean.copy()

# 1. Standardise date columns
task1_audit['QUOTE_DT'] = pd.to_datetime(
    task1_audit['QUOTE_DATE'],
    errors='coerce',
    dayfirst=True,
    format='mixed'
)

task1_audit['COVER_DT'] = pd.to_datetime(
    task1_audit['COVER_START'],
    errors='coerce',
    dayfirst=True,
    format='mixed'
)

task1_audit['DOB_DT'] = pd.to_datetime(
    task1_audit['P1_DOB'],
    errors='coerce',
    dayfirst=True,
    format='mixed'
)

# 2. Calculate age at quotation
task1_audit['AGE_AT_QUOTE'] = (
    (task1_audit['QUOTE_DT'] - task1_audit['DOB_DT']).dt.days
    / 365.25
)

# 3. Calculate cover delay
task1_audit['DELAY_DAYS'] = (
    task1_audit['COVER_DT'] - task1_audit['QUOTE_DT']
).dt.days

# 4. Create data quality flags
task1_audit['INVALID_AGE'] = (
    (task1_audit['AGE_AT_QUOTE'] < 0) |
    (task1_audit['AGE_AT_QUOTE'] > 100)
)

task1_audit['EXTREME_COVER_DELAY'] = (
    task1_audit['DELAY_DAYS'] > 365
)

task1_audit['NEGATIVE_MTA_FAP'] = (
    task1_audit['MTA_FAP'] < 0
)

task1_audit['NEGATIVE_MTA_APRP'] = (
    task1_audit['MTA_APRP'] < 0
)

# 5. Validate restoration
print("TASK 1 AUDIT RESTORATION")
print("Shape:", task1_audit.shape)

print("\nDATE COMPLETENESS")
print("Quote dates:", task1_audit['QUOTE_DT'].notna().sum())
print("Cover dates:", task1_audit['COVER_DT'].notna().sum())
print("DOB:", task1_audit['DOB_DT'].notna().sum())

print("\nDATA QUALITY FLAGS")
print("Invalid age:", task1_audit['INVALID_AGE'].sum())
print("Extreme cover delay:", task1_audit['EXTREME_COVER_DELAY'].sum())
print("Negative MTA FAP:", task1_audit['NEGATIVE_MTA_FAP'].sum())
print("Negative MTA APRP:", task1_audit['NEGATIVE_MTA_APRP'].sum())


# In[87]:


print("CURRENT AUDIT COLUMNS:")
print(task1_audit.columns.tolist())

print("\nPROPERTY MISSING COUNT EXISTS:")
print('PROPERTY_MISSING_COUNT' in task1_audit.columns)

print("\nPROPERTY DATA MISSING EXISTS:")
print('PROPERTY_DATA_MISSING' in task1_audit.columns)


# In[88]:


# RESTORE PROPERTY DATA MISSING INDICATOR

task1_audit['PROPERTY_DATA_MISSING'] = (
    task1_audit['ROOF_CONSTRUCTION'].isna()
)

# VALIDATION

print("PROPERTY DATA RESTORATION")

print(
    "Missing property records:",
    task1_audit['PROPERTY_DATA_MISSING'].sum()
)

print(
    "Complete property records:",
    (~task1_audit['PROPERTY_DATA_MISSING']).sum()
)

print(
    "Total records:",
    len(task1_audit)
)

print(
    "Column exists:",
    'PROPERTY_DATA_MISSING' in task1_audit.columns
)


# In[89]:


# VALIDATE PROPERTY DATA CLASSIFICATION

print("PROPERTY DATA FLAG VALIDATION")

print("\nFlag distribution:")
print(task1_audit['PROPERTY_DATA_MISSING'].value_counts(dropna=False))

print("\nMissing property records:",
      task1_audit['PROPERTY_DATA_MISSING'].sum())

print("Complete property records:",
      (~task1_audit['PROPERTY_DATA_MISSING']).sum())

print("\nTotal records:",
      len(task1_audit))

print("\nMissing values in classification column:",
      task1_audit['PROPERTY_DATA_MISSING'].isna().sum())


# In[90]:


# RESTORE CLEANED ANALYTICAL DATAFRAME

df_task1_clean = task1_audit.copy()

# 1. Standardised date columns
df_task1_clean['QUOTE_DATE_CLEAN'] = df_task1_clean['QUOTE_DT']
df_task1_clean['COVER_START_CLEAN'] = df_task1_clean['COVER_DT']
df_task1_clean['DOB_CLEAN'] = df_task1_clean['DOB_DT']

# 2. Missing data indicators
df_task1_clean['QUOTE_DATE_MISSING'] = (
    df_task1_clean['QUOTE_DT'].isna()
)

df_task1_clean['COVER_START_MISSING'] = (
    df_task1_clean['COVER_DT'].isna()
)

df_task1_clean['DOB_MISSING'] = (
    df_task1_clean['DOB_DT'].isna()
)

df_task1_clean['PROPERTY_DATA_MISSING'] = (
    task1_audit['PROPERTY_DATA_MISSING']
)

# 3. Data quality flags
df_task1_clean['AGE_QUALITY_FLAG'] = (
    df_task1_clean['INVALID_AGE']
)

df_task1_clean['DATE_GAP_FLAG'] = (
    df_task1_clean['EXTREME_COVER_DELAY'] |
    (df_task1_clean['DELAY_DAYS'] < -365)
)

df_task1_clean['NEGATIVE_PREMIUM_FLAG'] = (
    df_task1_clean['NEGATIVE_MTA_FAP'] |
    df_task1_clean['NEGATIVE_MTA_APRP']
)

# 4. Validation
print("RESTORED CLEANED DATAFRAME")
print("Shape:", df_task1_clean.shape)

print("\nPolicy records:",
      df_task1_clean['Police'].nunique())

print("Property data missing:",
      df_task1_clean['PROPERTY_DATA_MISSING'].sum())

print("Complete property data:",
      (~df_task1_clean['PROPERTY_DATA_MISSING']).sum())

print("\nOriginal audit preserved:",
      len(task1_audit) == len(df_task1_clean))


# In[91]:


# TASK 2: RESTORE SELECTED DATAFRAME

selected_columns = [
    'Police',
    'QUOTE_DATE_CLEAN',
    'COVER_START_CLEAN',
    'DOB_CLEAN',
    'AGE_AT_QUOTE',
    'PROP_TYPE',
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'OWNERSHIP_TYPE',
    'BEDROOMS',
    'YEARBUILT',
    'RISK_RATED_AREA_B',
    'RISK_RATED_AREA_C',
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS',
    'MTA_FAP',
    'MTA_APRP',
    'LAST_ANN_PREM_GROSS',
    'POL_STATUS',
    'MTA_FLAG',
    'PROPERTY_DATA_MISSING'
]

# Check whether all required columns exist
missing_columns = [
    col for col in selected_columns
    if col not in df_task1_clean.columns
]

if missing_columns:
    print("Missing columns:", missing_columns)

else:
    df_task2_selected = (
        df_task1_clean[selected_columns].copy()
    )

    print("TASK 2: SELECTED DATAFRAME RESTORED")

    print("Original dataframe:",
          df_task1_clean.shape)

    print("Selected dataframe:",
          df_task2_selected.shape)

    print("Selected variables:",
          len(df_task2_selected.columns))

    print("Unique policies:",
          df_task2_selected['Police'].nunique())

    print("\nFINAL COLUMN LIST:")
    print(df_task2_selected.columns.tolist())

    print("\nSAMPLE RECORDS:")
    display(df_task2_selected.head())


# In[92]:


# TASK 2: OBSERVATION SUBSETTING

# 1. Complete property data
df_complete_property = df_task2_selected[
    df_task2_selected['PROPERTY_DATA_MISSING'] == False
].copy()

# 2. Missing property data
df_missing_property = df_task2_selected[
    df_task2_selected['PROPERTY_DATA_MISSING'] == True
].copy()

# 3. MTA policies
df_mta = df_task2_selected[
    df_task2_selected['MTA_FLAG'] == 'Y'
].copy()

# 4. Live policies
df_live = df_task2_selected[
    df_task2_selected['POL_STATUS'] == 'Live'
].copy()

# VALIDATION
print("TASK 2: OBSERVATION SUBSETTING")

print("\nComplete property data:",
      df_complete_property.shape)

print("Missing property data:",
      df_missing_property.shape)

print("MTA policies:",
      df_mta.shape)

print("Live policies:",
      df_live.shape)

print("\nPROPERTY DATA RECONCILIATION")

print("Complete + Missing:",
      len(df_complete_property) + len(df_missing_property))

print("Original dataset:",
      len(df_task2_selected))

print("\nSAMPLE: COMPLETE PROPERTY DATA")
display(df_complete_property.head())

print("\nSAMPLE: MISSING PROPERTY DATA")
display(df_missing_property.head())


# In[93]:


# Live policies with complete property data
df_live_complete = df_task2_selected[
    (df_task2_selected['POL_STATUS'] == 'Live') &
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False)
].copy()

# MTA policies with complete property data
df_mta_complete = df_task2_selected[
    (df_task2_selected['MTA_FLAG'] == 'Y') &
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False)
].copy()

# Final selected subset
df_final_subset = df_live_complete[
    [
        'Police',
        'AGE_AT_QUOTE',
        'PROP_TYPE',
        'BEDROOMS',
        'SUM_INSURED_BUILDINGS',
        'SUM_INSURED_CONTENTS',
        'LAST_ANN_PREM_GROSS',
        'POL_STATUS'
    ]
].copy()

print("LIVE + COMPLETE PROPERTY:", df_live_complete.shape)
print("MTA + COMPLETE PROPERTY:", df_mta_complete.shape)
print("FINAL SELECTED SUBSET:", df_final_subset.shape)

print("\nUNIQUE POLICY IDENTIFIERS:")
print("Live + Complete:", df_live_complete['Police'].nunique())
print("MTA + Complete:", df_mta_complete['Police'].nunique())
print("Final subset:", df_final_subset['Police'].nunique())


# In[94]:


# TASK 1: DATASET OVERVIEW

print("=" * 60)
print("ORIGINAL DATASET OVERVIEW")
print("=" * 60)

print("Original Dataset Shape:", df_raw.shape)
print("Total Observations:", df_raw.shape[0])
print("Total Variables:", df_raw.shape[1])

print("\nDATA QUALITY AUDIT")
print("=" * 60)

print("Quote Dates Available:",
      task1_audit['QUOTE_DT'].notna().sum())

print("Cover Dates Available:",
      task1_audit['COVER_DT'].notna().sum())

print("DOB Available:",
      task1_audit['DOB_DT'].notna().sum())

print("Invalid Age Records:",
      task1_audit['INVALID_AGE'].sum())

print("Extreme Cover Delay Records:",
      task1_audit['EXTREME_COVER_DELAY'].sum())

print("Negative MTA FAP Records:",
      task1_audit['NEGATIVE_MTA_FAP'].sum())

print("Negative MTA APRP Records:",
      task1_audit['NEGATIVE_MTA_APRP'].sum())


# In[95]:


# TASK 1: FEATURE ASSESSMENT

print("=" * 60)
print("FEATURE ASSESSMENT")
print("=" * 60)

display(feature_assessment)

print("\nMISSING VALUE SUMMARY")
print("=" * 60)

display(missing_summary)


# In[96]:


# TASK 1: CLEANED DATAFRAME

print("=" * 60)
print("CLEANED DATAFRAME")
print("=" * 60)

print("Cleaned Dataset Shape:", df_task1_clean.shape)

display(
    df_task1_clean[
        [
            'Police',
            'QUOTE_DATE_CLEAN',
            'COVER_START_CLEAN',
            'DOB_CLEAN',
            'AGE_AT_QUOTE',
            'PROPERTY_DATA_MISSING',
            'AGE_QUALITY_FLAG',
            'DATE_GAP_FLAG',
            'NEGATIVE_PREMIUM_FLAG'
        ]
    ].head()
)


# In[97]:


# TASK 2: OBSERVATION SUBSETTING

print("=" * 60)
print("OBSERVATION SUBSET DIMENSIONS")
print("=" * 60)

print("Complete Property Data:", df_complete_property.shape)
print("Missing Property Data:", df_missing_property.shape)
print("MTA Policies:", df_mta.shape)
print("Live Policies:", df_live.shape)

print("\nPROPERTY DATA RECONCILIATION")
print("=" * 60)

print("Complete + Missing:",
      len(df_complete_property) + len(df_missing_property))

print("Original Dataset:", len(df_task2_selected))

assert (
    len(df_complete_property) + len(df_missing_property)
    == len(df_task2_selected)
)

print("\nReconciliation Successful")


# In[98]:


# TASK 2: PROPERTY DATA SAMPLES

print("=" * 60)
print("SAMPLE: COMPLETE PROPERTY DATA")
print("=" * 60)

display(df_complete_property.head())

print("\nSAMPLE: MISSING PROPERTY DATA")
print("=" * 60)

display(df_missing_property.head())


# In[99]:


# TASK 2: CONDITIONAL SUBSETTING

print("=" * 60)
print("CONDITIONAL SUBSET DIMENSIONS")
print("=" * 60)

print("Live + Complete Property:", df_live_complete.shape)
print("MTA + Complete Property:", df_mta_complete.shape)
print("Final Selected Subset:", df_final_subset.shape)

print("\nUNIQUE POLICY IDENTIFIERS")
print("=" * 60)

print("Live + Complete:",
      df_live_complete['Police'].nunique())

print("MTA + Complete:",
      df_mta_complete['Police'].nunique())

print("Final Selected Subset:",
      df_final_subset['Police'].nunique())

print("\nFINAL SELECTED DATAFRAME SAMPLE")
print("=" * 60)

display(df_final_subset.head())


# In[101]:


# VARIABLE IDENTIFICATION

print("=" * 65)
print("HOUSE AND CUSTOMER CHARACTERISTICS")
print("=" * 65)

house_variables = [
    'PROP_TYPE',
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'OWNERSHIP_TYPE',
    'BEDROOMS',
    'YEARBUILT',
    'RISK_RATED_AREA_B',
    'RISK_RATED_AREA_C',
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS'
]

customer_variables = [
    'AGE_AT_QUOTE',
    'DOB_CLEAN'
]

premium_variables = [
    'LAST_ANN_PREM_GROSS',
    'MTA_FAP',
    'MTA_APRP'
]

for group, variables in {
    "HOUSE VARIABLES": house_variables,
    "CUSTOMER VARIABLES": customer_variables,
    "PREMIUM VARIABLES": premium_variables
}.items():

    print(f"\n{group}")
    for col in variables:
        if col in df_task2_selected.columns:
            print(col, "| Available")
        else:
            print(col, "| Not available")

print("\nPOTENTIAL PAYMENT-RELATED VARIABLES")

for col in df_task2_selected.columns:
    if any(word in col.lower() for word in
           ['pay', 'arrear', 'status', 'cancel', 'lapse', 'frequency']):
        print(col, "|", df_task2_selected[col].dtype,
              "| Unique values:", df_task2_selected[col].nunique())


# In[102]:


# PAYMENT-RELATED VARIABLE INVESTIGATION

keywords = [
    'PAY', 'PREMIUM', 'ARREAR', 'DEBT',
    'CANCEL', 'LAPSE', 'STATUS',
    'FREQUENCY', 'RENEW', 'COLLECT'
]

payment_columns = [
    col for col in df_raw.columns
    if any(keyword in col.upper() for keyword in keywords)
]

print("=" * 70)
print("PAYMENT-RELATED VARIABLES IN ORIGINAL DATASET")
print("=" * 70)

for col in payment_columns:
    print("\nVariable:", col)
    print("Data type:", df_raw[col].dtype)
    print("Missing:", df_raw[col].isna().sum())
    print("Unique values:", df_raw[col].nunique())
    print("Sample values:")
    print(df_raw[col].value_counts(dropna=False).head(10))


# In[103]:


# PAYMENT METHOD AND POLICY STATUS

import pandas as pd

print("=" * 70)
print("PAYMENT METHOD DISTRIBUTION")
print("=" * 70)

print(df_raw['PAYMENT_METHOD'].value_counts(dropna=False))

print("\n" + "=" * 70)
print("POLICY STATUS DISTRIBUTION")
print("=" * 70)

print(df_raw['POL_STATUS'].value_counts(dropna=False))

print("\n" + "=" * 70)
print("PAYMENT METHOD VS POLICY STATUS")
print("=" * 70)

payment_status = pd.crosstab(
    df_raw['PAYMENT_METHOD'],
    df_raw['POL_STATUS'],
    margins=True
)

display(payment_status)

print("\nROW-WISE PERCENTAGE DISTRIBUTION")

payment_status_pct = pd.crosstab(
    df_raw['PAYMENT_METHOD'],
    df_raw['POL_STATUS'],
    normalize='index'
) * 100

display(payment_status_pct.round(2))


# In[104]:


# PAYMENT METHOD VS POLICY STATUS
# 100% STACKED BAR CHART

import matplotlib.pyplot as plt
import pandas as pd

payment_status_pct = pd.crosstab(
    df_raw['PAYMENT_METHOD'],
    df_raw['POL_STATUS'],
    normalize='index'
) * 100

# Remove Unknown if present (very small category)
payment_status_pct = payment_status_pct.drop(
    columns=['Unknown'],
    errors='ignore'
)

ax = payment_status_pct.plot(
    kind='bar',
    stacked=True,
    figsize=(10, 6),
    colormap='Set2'
)

plt.title(
    'Policy Status Distribution by Payment Method',
    fontsize=14
)
plt.xlabel('Payment Method')
plt.ylabel('Percentage of Policies (%)')
plt.xticks(rotation=0)
plt.legend(title='Policy Status', bbox_to_anchor=(1.02, 1))
plt.tight_layout()
plt.show()


# In[105]:


# PREMIUM AND PROPERTY VARIABLE SUMMARY

property_variables = [
    'PROP_TYPE',
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'OWNERSHIP_TYPE',
    'BEDROOMS',
    'YEARBUILT',
    'RISK_RATED_AREA_B',
    'RISK_RATED_AREA_C',
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS'
]

print("PREMIUM VARIABLE SUMMARY")
display(df_task2_selected['LAST_ANN_PREM_GROSS'].describe())

print("\nPROPERTY VARIABLE SUMMARY")

display(
    df_task2_selected[property_variables].describe().T
)


# In[106]:


# PREMIUM DATA QUALITY INVESTIGATION

premium = df_task2_selected['LAST_ANN_PREM_GROSS']

print("=" * 65)
print("PREMIUM DATA QUALITY")
print("=" * 65)

print("Total observations:", len(premium))
print("Available premiums:", premium.notna().sum())
print("Missing premiums:", premium.isna().sum())
print("Negative premiums:", (premium < 0).sum())
print("Zero premiums:", (premium == 0).sum())
print("Positive premiums:", (premium > 0).sum())

print("\n" + "=" * 65)
print("PREMIUM PERCENTILES")
print("=" * 65)

display(
    premium.quantile([
        0, 0.01, 0.05, 0.25, 0.50,
        0.75, 0.90, 0.95, 0.99, 1
    ])
)

print("\n" + "=" * 65)
print("NEGATIVE PREMIUM RECORDS")
print("=" * 65)

display(
    df_task2_selected.loc[
        premium < 0,
        ['Police', 'LAST_ANN_PREM_GROSS',
         'POL_STATUS', 'MTA_FLAG', 'MTA_FAP', 'MTA_APRP']
    ].head(10)
)

print("\n" + "=" * 65)
print("PREMIUM CATEGORY COUNTS")
print("=" * 65)

for col in [
    'PROP_TYPE',
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION',
    'OWNERSHIP_TYPE',
    'BEDROOMS'
]:
    print(f"\n{col}")
    print(df_task2_selected[col].value_counts(dropna=False).head(15))


# In[107]:


# PREMIUM DATA QUALITY INVESTIGATION

import pandas as pd

df = df_task2_selected.copy()

print("=" * 70)
print("PREMIUM AND PROPERTY DATA OVERLAP")
print("=" * 70)

premium_missing = df['LAST_ANN_PREM_GROSS'].isna()
property_missing = df['PROPERTY_DATA_MISSING']

print("Total observations:", len(df))

print("Premium missing AND property missing:",
      (premium_missing & property_missing).sum())

print("Premium missing AND property complete:",
      (premium_missing & ~property_missing).sum())

print("Premium available AND property missing:",
      (~premium_missing & property_missing).sum())

print("Premium available AND property complete:",
      (~premium_missing & ~property_missing).sum())

print("\n" + "=" * 70)
print("NEGATIVE PREMIUM RECORDS BY MTA FLAG")
print("=" * 70)

negative_premium = df[df['LAST_ANN_PREM_GROSS'] < 0]

display(
    negative_premium.groupby('MTA_FLAG').agg(
        Record_Count=('Police', 'count'),
        Average_Premium=('LAST_ANN_PREM_GROSS', 'mean'),
        Minimum_Premium=('LAST_ANN_PREM_GROSS', 'min')
    )
)

print("\n" + "=" * 70)
print("TOP 10 HIGHEST PREMIUM RECORDS")
print("=" * 70)

display(
    df.nlargest(10, 'LAST_ANN_PREM_GROSS')[
        [
            'Police',
            'LAST_ANN_PREM_GROSS',
            'POL_STATUS',
            'MTA_FLAG',
            'MTA_FAP',
            'MTA_APRP',
            'PROPERTY_DATA_MISSING'
        ]
    ]
)

print("\n" + "=" * 70)
print("PREMIUM RECORDS ABOVE 99TH PERCENTILE")
print("=" * 70)

p99 = df['LAST_ANN_PREM_GROSS'].quantile(0.99)

print("99th percentile:", round(p99, 2))
print("Records above 99th percentile:",
      (df['LAST_ANN_PREM_GROSS'] > p99).sum())


# In[108]:


# PREMIUM ANALYSIS DATASET

df_premium_analysis = df_task2_selected[
    (df_task2_selected['PROPERTY_DATA_MISSING'] == False) &
    (df_task2_selected['LAST_ANN_PREM_GROSS'].notna()) &
    (df_task2_selected['LAST_ANN_PREM_GROSS'] > 0)
].copy()

print("=" * 65)
print("PREMIUM ANALYSIS DATASET")
print("=" * 65)

print("Original observations:", len(df_task2_selected))
print("Premium analysis observations:", len(df_premium_analysis))

print("\nPremium summary:")
display(
    df_premium_analysis['LAST_ANN_PREM_GROSS'].describe()
)

print("\nMTA distribution:")
display(
    df_premium_analysis['MTA_FLAG'].value_counts(dropna=False)
)


# In[109]:


import matplotlib.pyplot as plt

plt.figure(figsize=(10, 6))

plt.hist(
    df_premium_analysis['LAST_ANN_PREM_GROSS'],
    bins=50,
    edgecolor='black'
)

plt.title('Distribution of Annual Gross Premium')
plt.xlabel('Annual Gross Premium')
plt.ylabel('Number of Policies')

plt.tight_layout()
plt.show()


# In[110]:


plt.figure(figsize=(10, 6))

plt.hist(
    df_premium_analysis['LAST_ANN_PREM_GROSS'],
    bins=50,
    range=(
        0,
        df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
    ),
    edgecolor='black'
)

plt.title('Annual Gross Premium Distribution – Up to 99th Percentile')
plt.xlabel('Annual Gross Premium')
plt.ylabel('Number of Policies')

plt.tight_layout()
plt.show()


# In[111]:


# PROPERTY TYPE VS ANNUAL PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

plt.figure(figsize=(14, 7))

sns.boxplot(
    data=df_premium_analysis,
    x='PROP_TYPE',
    y='LAST_ANN_PREM_GROSS'
)

plt.title(
    'Annual Gross Premium Distribution by Property Type',
    fontsize=14
)

plt.xlabel('Property Type')
plt.ylabel('Annual Gross Premium')

plt.xticks(rotation=45)
plt.tight_layout()
plt.show()


# In[112]:


# MEDIAN AND MEAN PREMIUM BY PROPERTY TYPE

property_premium_summary = (
    df_premium_analysis
    .groupby('PROP_TYPE')['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median',
        Minimum_Premium='min',
        Maximum_Premium='max'
    )
    .sort_values('Median_Premium', ascending=False)
)

display(property_premium_summary.round(2))


# In[113]:


# PROPERTY TYPE VS PREMIUM
# FOCUS ON 12 MOST FREQUENT PROPERTY TYPES

import matplotlib.pyplot as plt
import seaborn as sns

top_property_types = (
    df_premium_analysis['PROP_TYPE']
    .value_counts()
    .head(12)
    .index
)

df_property_plot = df_premium_analysis[
    df_premium_analysis['PROP_TYPE'].isin(top_property_types)
].copy()

plt.figure(figsize=(13, 7))

sns.boxplot(
    data=df_property_plot,
    x='PROP_TYPE',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False,
    order=top_property_types
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title(
    'Annual Gross Premium by Most Common Property Types',
    fontsize=14
)

plt.xlabel('Property Type')
plt.ylabel('Annual Gross Premium (up to 99th percentile)')

plt.tight_layout()
plt.show()


# In[114]:


# ROOF AND WALL CONSTRUCTION ANALYSIS

import pandas as pd

for col in ['ROOF_CONSTRUCTION', 'WALL_CONSTRUCTION']:

    print("\n" + "=" * 65)
    print(f"{col} DISTRIBUTION")
    print("=" * 65)

    display(
        df_premium_analysis[col]
        .value_counts(dropna=False)
        .rename_axis(col)
        .reset_index(name='Policy_Count')
    )


# In[115]:


# PREMIUM SUMMARY BY ROOF AND WALL CONSTRUCTION

for col in ['ROOF_CONSTRUCTION', 'WALL_CONSTRUCTION']:

    print("\n" + "=" * 65)
    print(f"PREMIUM BY {col}")
    print("=" * 65)

    summary = (
        df_premium_analysis
        .groupby(col)['LAST_ANN_PREM_GROSS']
        .agg(
            Policy_Count='count',
            Mean_Premium='mean',
            Median_Premium='median'
        )
        .sort_values('Median_Premium', ascending=False)
    )

    display(summary.round(2))


# In[116]:


# ROOF CONSTRUCTION VS PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

roof_counts = (
    df_premium_analysis['ROOF_CONSTRUCTION']
    .value_counts()
)

valid_roof_codes = roof_counts[roof_counts >= 30].index

df_roof_plot = df_premium_analysis[
    df_premium_analysis['ROOF_CONSTRUCTION'].isin(valid_roof_codes)
]

plt.figure(figsize=(12, 6))

sns.boxplot(
    data=df_roof_plot,
    x='ROOF_CONSTRUCTION',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title('Annual Gross Premium by Roof Construction')
plt.xlabel('Roof Construction Code')
plt.ylabel('Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[117]:


# WALL CONSTRUCTION VS PREMIUM

wall_counts = (
    df_premium_analysis['WALL_CONSTRUCTION']
    .value_counts()
)

valid_wall_codes = wall_counts[wall_counts >= 30].index

df_wall_plot = df_premium_analysis[
    df_premium_analysis['WALL_CONSTRUCTION'].isin(valid_wall_codes)
]

plt.figure(figsize=(12, 6))

sns.boxplot(
    data=df_wall_plot,
    x='WALL_CONSTRUCTION',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title('Annual Gross Premium by Wall Construction')
plt.xlabel('Wall Construction Code')
plt.ylabel('Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[118]:


# BEDROOMS VS ANNUAL PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

plt.figure(figsize=(11, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='BEDROOMS',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title(
    'Annual Gross Premium by Number of Bedrooms',
    fontsize=14
)

plt.xlabel('Number of Bedrooms')
plt.ylabel('Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[119]:


# PREMIUM SUMMARY BY NUMBER OF BEDROOMS

bedroom_summary = (
    df_premium_analysis
    .groupby('BEDROOMS')['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median',
        Minimum_Premium='min',
        Maximum_Premium='max'
    )
    .sort_index()
)

display(bedroom_summary.round(2))


# In[120]:


# PROPERTY AGE CREATION

df_premium_analysis['PROPERTY_AGE'] = (
    df_premium_analysis['QUOTE_DATE_CLEAN'].dt.year
    - df_premium_analysis['YEARBUILT']
)

print("PROPERTY AGE SUMMARY")

display(
    df_premium_analysis['PROPERTY_AGE'].describe()
)

print("\nINVALID PROPERTY AGE RECORDS")

print(
    (df_premium_analysis['PROPERTY_AGE'] < 0).sum()
)


# In[121]:


# PROPERTY AGE GROUPS

import pandas as pd

df_premium_analysis['PROPERTY_AGE_GROUP'] = pd.cut(
    df_premium_analysis['PROPERTY_AGE'],
    bins=[-1, 20, 40, 60, 80, 120, float('inf')],
    labels=[
        '0-20 years',
        '21-40 years',
        '41-60 years',
        '61-80 years',
        '81-120 years',
        'Above 120 years'
    ]
)

display(
    df_premium_analysis['PROPERTY_AGE_GROUP']
    .value_counts()
    .sort_index()
)


# In[122]:


#  PROPERTY AGE VS PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

df_age_plot = df_premium_analysis.dropna(
    subset=['PROPERTY_AGE_GROUP', 'LAST_ANN_PREM_GROSS']
).copy()

plt.figure(figsize=(12, 6))

sns.boxplot(
    data=df_age_plot,
    x='PROPERTY_AGE_GROUP',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False,
    order=[
        '0-20 years',
        '21-40 years',
        '41-60 years',
        '61-80 years',
        '81-120 years',
        'Above 120 years'
    ]
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title('Annual Gross Premium by Property Age')
plt.xlabel('Property Age Group')
plt.ylabel('Annual Gross Premium')

plt.xticks(rotation=25)
plt.tight_layout()
plt.show()


# In[123]:


# PREMIUM SUMMARY BY PROPERTY AGE GROUP

property_age_summary = (
    df_age_plot
    .groupby('PROPERTY_AGE_GROUP', observed=False)
    ['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median'
    )
)

display(property_age_summary.round(2))


# In[124]:


# SUM INSURED DISTRIBUTION

insured_variables = [
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS'
]

for col in insured_variables:

    print("\n" + "=" * 65)
    print(f"{col} DISTRIBUTION")
    print("=" * 65)

    print(df_premium_analysis[col].describe())

    print("\nUnique values:")
    print(df_premium_analysis[col].nunique())

    print("\nMost frequent values:")
    print(df_premium_analysis[col].value_counts().head(15))


# In[125]:


# PREMIUM BY SUM INSURED

for col in insured_variables:

    print("\n" + "=" * 65)
    print(f"PREMIUM SUMMARY BY {col}")
    print("=" * 65)

    summary = (
        df_premium_analysis
        .groupby(col, dropna=False)['LAST_ANN_PREM_GROSS']
        .agg(
            Policy_Count='count',
            Mean_Premium='mean',
            Median_Premium='median'
        )
        .sort_index()
    )

    display(summary.round(2))


# In[126]:


#  BUILDING SUM INSURED VS PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

building_summary = (
    df_premium_analysis
    .groupby('SUM_INSURED_BUILDINGS')['LAST_ANN_PREM_GROSS']
    .agg(['count', 'median'])
    .reset_index()
)

plt.figure(figsize=(9, 6))

sns.barplot(
    data=building_summary,
    x='SUM_INSURED_BUILDINGS',
    y='median'
)

plt.title('Median Annual Premium by Building Sum Insured')
plt.xlabel('Building Sum Insured')
plt.ylabel('Median Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[127]:


# CONTENTS SUM INSURED VS PREMIUM

contents_summary = (
    df_premium_analysis
    .groupby('SUM_INSURED_CONTENTS')['LAST_ANN_PREM_GROSS']
    .agg(['count', 'median'])
    .reset_index()
)

plt.figure(figsize=(11, 6))

sns.barplot(
    data=contents_summary,
    x='SUM_INSURED_CONTENTS',
    y='median'
)

plt.title('Median Annual Premium by Contents Sum Insured')
plt.xlabel('Contents Sum Insured')
plt.ylabel('Median Annual Gross Premium')

plt.xticks(rotation=45)
plt.tight_layout()
plt.show()


# In[128]:


#  CUSTOMER AGE VS ANNUAL PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

df_customer_age = df_premium_analysis.dropna(
    subset=['AGE_AT_QUOTE', 'LAST_ANN_PREM_GROSS']
).copy()

print("CUSTOMER AGE SUMMARY")

display(df_customer_age['AGE_AT_QUOTE'].describe())

print("\nINVALID AGE RECORDS")

print(
    (
        (df_customer_age['AGE_AT_QUOTE'] < 18) |
        (df_customer_age['AGE_AT_QUOTE'] > 100)
    ).sum()
)


# In[129]:


# CUSTOMER AGE GROUPS

import pandas as pd

df_customer_age['CUSTOMER_AGE_GROUP'] = pd.cut(
    df_customer_age['AGE_AT_QUOTE'],
    bins=[17, 25, 35, 45, 55, 65, 75, 100],
    labels=[
        '18-25',
        '26-35',
        '36-45',
        '46-55',
        '56-65',
        '66-75',
        '76-100'
    ]
)

display(
    df_customer_age['CUSTOMER_AGE_GROUP']
    .value_counts()
    .sort_index()
)


# In[130]:


# CUSTOMER AGE VS ANNUAL PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

age_order = [
    '18-25',
    '26-35',
    '36-45',
    '46-55',
    '56-65',
    '66-75',
    '76-100'
]

plt.figure(figsize=(12, 6))

sns.boxplot(
    data=df_customer_age,
    x='CUSTOMER_AGE_GROUP',
    y='LAST_ANN_PREM_GROSS',
    order=age_order,
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title('Annual Gross Premium by Customer Age Group')
plt.xlabel('Customer Age Group')
plt.ylabel('Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[131]:


# PREMIUM SUMMARY BY CUSTOMER AGE GROUP

customer_age_summary = (
    df_customer_age
    .groupby('CUSTOMER_AGE_GROUP', observed=False)
    ['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median'
    )
)

display(customer_age_summary.round(2))


# In[132]:


# EMPLOYMENT STATUS DISTRIBUTION

print("EMPLOYMENT STATUS DISTRIBUTION")

display(
    df_premium_analysis['P1_EMP_STATUS']
    .value_counts(dropna=False)
    .rename_axis('EMPLOYMENT_STATUS')
    .reset_index(name='Policy_Count')
)


# In[133]:


# RESTORE EMPLOYMENT STATUS FROM TASK 1 DATA

# Check that policy identifiers are unique
print("Original policy identifiers unique:",
      df_task1_clean['Police'].is_unique)

# Create a mapping using the original Task 1 dataset
employment_map = (
    df_task1_clean
    .set_index('Police')['P1_EMP_STATUS']
)

# Add employment status to the premium analysis dataset
df_premium_analysis['P1_EMP_STATUS'] = (
    df_premium_analysis['Police'].map(employment_map)
)

print("\nEMPLOYMENT STATUS RESTORATION")

print("Total observations:", len(df_premium_analysis))
print("Employment status available:",
      df_premium_analysis['P1_EMP_STATUS'].notna().sum())
print("Employment status missing:",
      df_premium_analysis['P1_EMP_STATUS'].isna().sum())

display(
    df_premium_analysis['P1_EMP_STATUS']
    .value_counts(dropna=False)
)


# In[134]:


print("EMPLOYMENT STATUS DISTRIBUTION")

display(
    df_premium_analysis['P1_EMP_STATUS']
    .value_counts(dropna=False)
    .rename_axis('EMPLOYMENT_STATUS')
    .reset_index(name='Policy_Count')
)


# In[135]:


# PREMIUM SUMMARY BY EMPLOYMENT STATUS

employment_summary = (
    df_premium_analysis
    .groupby('P1_EMP_STATUS', dropna=False)['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median'
    )
    .sort_values('Median_Premium', ascending=False)
)

display(employment_summary.round(2))


# In[136]:


# EMPLOYMENT STATUS VS ANNUAL PREMIUM

import matplotlib.pyplot as plt
import seaborn as sns

employment_order = (
    employment_summary.index.tolist()
)

plt.figure(figsize=(12, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='P1_EMP_STATUS',
    y='LAST_ANN_PREM_GROSS',
    order=employment_order,
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title('Annual Gross Premium by Employment Status')
plt.xlabel('Employment Status Code')
plt.ylabel('Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[137]:


# PAYMENT METHOD VS POLICY STATUS

# Restore payment method using policy identifier

payment_map = (
    df_task1_clean
    .set_index('Police')['PAYMENT_METHOD']
)

df_premium_analysis['PAYMENT_METHOD'] = (
    df_premium_analysis['Police'].map(payment_map)
)

print("PAYMENT METHOD DISTRIBUTION")

display(
    df_premium_analysis['PAYMENT_METHOD']
    .value_counts(dropna=False)
)

print("\nPOLICY STATUS DISTRIBUTION")

display(
    df_premium_analysis['POL_STATUS']
    .value_counts(dropna=False)
)


# In[138]:


# PAYMENT METHOD VS POLICY STATUS

payment_status_table = pd.crosstab(
    df_premium_analysis['PAYMENT_METHOD'],
    df_premium_analysis['POL_STATUS'],
    margins=True
)

display(payment_status_table)


# In[139]:


# ROW-WISE PERCENTAGE DISTRIBUTION

payment_status_percentage = (
    pd.crosstab(
        df_premium_analysis['PAYMENT_METHOD'],
        df_premium_analysis['POL_STATUS'],
        normalize='index'
    ) * 100
)

display(payment_status_percentage.round(2))


# In[140]:


# PAYMENT METHOD VS POLICY STATUS
# 100% STACKED BAR CHART

import matplotlib.pyplot as plt

payment_status_percentage.plot(
    kind='bar',
    stacked=True,
    figsize=(11, 6)
)

plt.title(
    'Policy Status Distribution by Payment Method',
    fontsize=14
)

plt.xlabel('Payment Method')
plt.ylabel('Percentage of Policies')

plt.xticks(rotation=0)
plt.legend(
    title='Policy Status',
    bbox_to_anchor=(1.02, 1),
    loc='upper left'
)

plt.tight_layout()
plt.show()


# In[141]:


# EMPLOYMENT STATUS VS POLICY STATUS

employment_status_table = pd.crosstab(
    df_premium_analysis['P1_EMP_STATUS'],
    df_premium_analysis['POL_STATUS']
)

display(employment_status_table)


# In[142]:


# ROW-WISE EMPLOYMENT STATUS VS POLICY STATUS

employment_status_percentage = (
    pd.crosstab(
        df_premium_analysis['P1_EMP_STATUS'],
        df_premium_analysis['POL_STATUS'],
        normalize='index'
    ) * 100
)

display(employment_status_percentage.round(2))


# In[143]:


# EMPLOYMENT STATUS VS POLICY STATUS
# 100% STACKED BAR CHART

employment_status_percentage.plot(
    kind='bar',
    stacked=True,
    figsize=(12, 7)
)

plt.title(
    'Policy Status Distribution by Employment Status',
    fontsize=14
)

plt.xlabel('Employment Status Code')
plt.ylabel('Percentage of Policies')

plt.xticks(rotation=0)

plt.legend(
    title='Policy Status',
    bbox_to_anchor=(1.02, 1),
    loc='upper left'
)

plt.tight_layout()
plt.show()


# In[144]:


# PAYMENT FREQUENCY DISTRIBUTION

print("PAYMENT FREQUENCY DISTRIBUTION")

display(
    df_task1_clean['PAYMENT_FREQUENCY']
    .value_counts(dropna=False)
    .rename_axis('PAYMENT_FREQUENCY')
    .reset_index(name='Policy_Count')
)

print("\nUNIQUE NON-MISSING VALUES:")

print(
    df_task1_clean['PAYMENT_FREQUENCY'].nunique()
)


# In[145]:


# PAYMENT FREQUENCY VS POLICY STATUS

payment_frequency_table = pd.crosstab(
    df_task1_clean['PAYMENT_FREQUENCY'],
    df_task1_clean['POL_STATUS'],
    dropna=False
)

display(payment_frequency_table)


# In[146]:


# MTA VS NON-MTA PREMIUM COMPARISON

mta_premium_summary = (
    df_premium_analysis
    .groupby('MTA_FLAG')['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median',
        Minimum_Premium='min',
        Maximum_Premium='max'
    )
)

display(mta_premium_summary.round(2))


# In[147]:


# MTA VS NON-MTA PREMIUM DISTRIBUTION

import matplotlib.pyplot as plt
import seaborn as sns

plt.figure(figsize=(9, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='MTA_FLAG',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99)
)

plt.title('Annual Gross Premium: MTA vs Non-MTA Policies')
plt.xlabel('MTA Flag')
plt.ylabel('Annual Gross Premium')

plt.tight_layout()
plt.show()


# In[148]:


#  SEPARATE MTA AND NON-MTA DATASETS

df_non_mta = df_premium_analysis[
    df_premium_analysis['MTA_FLAG'] == 'N'
].copy()

df_mta_only = df_premium_analysis[
    df_premium_analysis['MTA_FLAG'] == 'Y'
].copy()

print("=" * 65)
print("ANALYTICAL POPULATION VALIDATION")
print("=" * 65)

print("Total premium dataset:", len(df_premium_analysis))
print("Non-MTA policies:", len(df_non_mta))
print("MTA policies:", len(df_mta_only))

print("\nNON-MTA PREMIUM SUMMARY")
display(df_non_mta['LAST_ANN_PREM_GROSS'].describe().round(2))

print("\nMTA PREMIUM SUMMARY")
display(df_mta_only['LAST_ANN_PREM_GROSS'].describe().round(2))


# In[149]:


# MTA VS NON-MTA PREMIUM DISTRIBUTION

import matplotlib.pyplot as plt

plt.figure(figsize=(11, 6))

plt.hist(
    df_non_mta['LAST_ANN_PREM_GROSS'],
    bins=50,
    alpha=0.55,
    label='Non-MTA',
    density=True
)

plt.hist(
    df_mta_only['LAST_ANN_PREM_GROSS'],
    bins=50,
    alpha=0.55,
    label='MTA',
    density=True
)

plt.xlim(0, df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(0.99))

plt.title('Premium Distribution: MTA vs Non-MTA Policies')
plt.xlabel('Annual Gross Premium')
plt.ylabel('Density')
plt.legend()

plt.tight_layout()
plt.show()


# In[150]:


# :REMIUM DATA QUALITY

import pandas as pd
import numpy as np

premium = df_task1_clean['LAST_ANN_PREM_GROSS']

print("=" * 65)
print("PREMIUM DATA QUALITY")
print("=" * 65)

print("Total observations:", len(premium))
print("Available premiums:", premium.notna().sum())
print("Missing premiums:", premium.isna().sum())
print("Negative premiums:", (premium < 0).sum())
print("Zero premiums:", (premium == 0).sum())
print("Positive premiums:", (premium > 0).sum())

print("\nPREMIUM SUMMARY")
display(premium.describe().round(2))

print("\nPREMIUM PERCENTILES")
display(
    premium.quantile(
        [0, .01, .05, .25, .50, .75, .90, .95, .99, 1]
    ).round(2)
)

print("\nNEGATIVE PREMIUM RECORDS")
display(
    df_task1_clean.loc[
        df_task1_clean['LAST_ANN_PREM_GROSS'] < 0,
        ['Police', 'LAST_ANN_PREM_GROSS', 'POL_STATUS',
         'MTA_FLAG', 'MTA_FAP', 'MTA_APRP']
    ].head(15)
)


# In[151]:


# PREMIUM DISTRIBUTION

import matplotlib.pyplot as plt

premium_values = (
    df_task1_clean['LAST_ANN_PREM_GROSS'].dropna()
)

fig, axes = plt.subplots(1, 2, figsize=(15, 5))

axes[0].hist(premium_values, bins=50, edgecolor='black')
axes[0].set_title('Distribution of Annual Gross Premium')
axes[0].set_xlabel('Annual Gross Premium')
axes[0].set_ylabel('Number of Policies')

axes[1].hist(
    premium_values,
    bins=50,
    range=(0, premium_values.quantile(.99)),
    edgecolor='black'
)
axes[1].set_title('Annual Gross Premium Distribution - Up to 99th Percentile')
axes[1].set_xlabel('Annual Gross Premium')
axes[1].set_ylabel('Number of Policies')

plt.tight_layout()
plt.show()


# In[152]:


#  PROPERTY TYPE

property_type_summary = (
    df_premium_analysis
    .groupby('PROP_TYPE')['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median',
        Minimum_Premium='min',
        Maximum_Premium='max'
    )
    .sort_values('Median_Premium', ascending=False)
)

print("PREMIUM SUMMARY BY PROPERTY TYPE")
display(property_type_summary.round(2))

plt.figure(figsize=(14, 7))

sns.boxplot(
    data=df_premium_analysis,
    x='PROP_TYPE',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Annual Gross Premium Distribution by Property Type')
plt.xlabel('Property Type')
plt.ylabel('Annual Gross Premium')
plt.xticks(rotation=45)
plt.tight_layout()
plt.show()


# In[153]:


#  ROOF AND WALL CONSTRUCTION

construction_variables = [
    'ROOF_CONSTRUCTION',
    'WALL_CONSTRUCTION'
]

for col in construction_variables:

    print("\n" + "=" * 65)
    print(f"{col} DISTRIBUTION")
    print("=" * 65)

    display(
        df_premium_analysis[col]
        .value_counts(dropna=False)
        .rename_axis(col)
        .reset_index(name='Policy_Count')
    )

    print(f"\nPREMIUM SUMMARY BY {col}")

    summary = (
        df_premium_analysis
        .groupby(col)['LAST_ANN_PREM_GROSS']
        .agg(
            Policy_Count='count',
            Mean_Premium='mean',
            Median_Premium='median'
        )
        .sort_values('Median_Premium', ascending=False)
    )

    display(summary.round(2))

    valid_codes = (
        df_premium_analysis[col]
        .value_counts()
        .loc[lambda x: x >= 30]
        .index
    )

    plot_data = df_premium_analysis[
        df_premium_analysis[col].isin(valid_codes)
    ]

    plt.figure(figsize=(12, 6))

    sns.boxplot(
        data=plot_data,
        x=col,
        y='LAST_ANN_PREM_GROSS',
        showfliers=False
    )

    plt.ylim(
        0,
        df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
    )

    plt.title(f'Annual Gross Premium by {col}')
    plt.xlabel(f'{col} Code')
    plt.ylabel('Annual Gross Premium')
    plt.tight_layout()
    plt.show()


# In[154]:


# BEDROOMS

bedroom_summary = (
    df_premium_analysis
    .groupby('BEDROOMS')['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median',
        Minimum_Premium='min',
        Maximum_Premium='max'
    )
    .sort_index()
)

print("PREMIUM SUMMARY BY BEDROOMS")
display(bedroom_summary.round(2))

plt.figure(figsize=(11, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='BEDROOMS',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Annual Gross Premium by Number of Bedrooms')
plt.xlabel('Number of Bedrooms')
plt.ylabel('Annual Gross Premium')
plt.tight_layout()
plt.show()


# In[155]:


#  PROPERTY AGE

df_premium_analysis['PROPERTY_AGE'] = (
    df_premium_analysis['QUOTE_DATE_CLEAN'].dt.year
    - df_premium_analysis['YEARBUILT']
)

df_premium_analysis['PROPERTY_AGE_GROUP'] = pd.cut(
    df_premium_analysis['PROPERTY_AGE'],
    bins=[-1, 20, 40, 60, 80, 120, float('inf')],
    labels=[
        '0-20 years',
        '21-40 years',
        '41-60 years',
        '61-80 years',
        '81-120 years',
        'Above 120 years'
    ]
)

print("PROPERTY AGE SUMMARY")
display(
    df_premium_analysis['PROPERTY_AGE'].describe().round(2)
)

print("\nPROPERTY AGE GROUP COUNTS")
display(
    df_premium_analysis['PROPERTY_AGE_GROUP']
    .value_counts()
    .sort_index()
)

property_age_summary = (
    df_premium_analysis
    .groupby('PROPERTY_AGE_GROUP', observed=False)
    ['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median'
    )
)

print("\nPREMIUM SUMMARY BY PROPERTY AGE")
display(property_age_summary.round(2))

plt.figure(figsize=(11, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='PROPERTY_AGE_GROUP',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Annual Gross Premium by Property Age')
plt.xlabel('Property Age Group')
plt.ylabel('Annual Gross Premium')
plt.xticks(rotation=30)
plt.tight_layout()
plt.show()


# In[156]:


# SUM INSURED

insured_variables = [
    'SUM_INSURED_BUILDINGS',
    'SUM_INSURED_CONTENTS'
]

for col in insured_variables:

    print("\n" + "=" * 65)
    print(f"{col} DISTRIBUTION")
    print("=" * 65)

    display(
        df_premium_analysis[col].describe().round(2)
    )

    print("Unique values:", df_premium_analysis[col].nunique())

    print("\nMost frequent values")
    display(
        df_premium_analysis[col].value_counts().head(15)
    )

    summary = (
        df_premium_analysis
        .groupby(col)['LAST_ANN_PREM_GROSS']
        .agg(
            Policy_Count='count',
            Mean_Premium='mean',
            Median_Premium='median'
        )
        .sort_index()
    )

    print(f"\nPREMIUM SUMMARY BY {col}")
    display(summary.round(2))

    plot_data = summary.reset_index()

    plt.figure(figsize=(11, 6))

    sns.barplot(
        data=plot_data,
        x=col,
        y='Median_Premium'
    )

    plt.title(f'Median Annual Premium by {col}')
    plt.xlabel(col)
    plt.ylabel('Median Annual Gross Premium')
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.show()


# In[157]:


# CUSTOMER AGE

df_customer_age = df_premium_analysis[
    ['AGE_AT_QUOTE', 'LAST_ANN_PREM_GROSS']
].dropna().copy()

df_customer_age['CUSTOMER_AGE_GROUP'] = pd.cut(
    df_customer_age['AGE_AT_QUOTE'],
    bins=[17, 25, 35, 45, 55, 65, 75, 100],
    labels=[
        '18-25',
        '26-35',
        '36-45',
        '46-55',
        '56-65',
        '66-75',
        '76-100'
    ]
)

print("CUSTOMER AGE SUMMARY")
display(df_customer_age['AGE_AT_QUOTE'].describe().round(2))

print("\nCUSTOMER AGE GROUP COUNTS")
display(
    df_customer_age['CUSTOMER_AGE_GROUP']
    .value_counts()
    .sort_index()
)

customer_age_summary = (
    df_customer_age
    .groupby('CUSTOMER_AGE_GROUP', observed=False)
    ['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median'
    )
)

print("\nPREMIUM SUMMARY BY CUSTOMER AGE")
display(customer_age_summary.round(2))

plt.figure(figsize=(11, 6))

sns.boxplot(
    data=df_customer_age,
    x='CUSTOMER_AGE_GROUP',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Annual Gross Premium by Customer Age Group')
plt.xlabel('Customer Age Group')
plt.ylabel('Annual Gross Premium')
plt.tight_layout()
plt.show()


# In[158]:


# EMPLOYMENT STATUS

employment_map = (
    df_task1_clean
    .set_index('Police')['P1_EMP_STATUS']
)

df_premium_analysis['P1_EMP_STATUS'] = (
    df_premium_analysis['Police'].map(employment_map)
)

print("EMPLOYMENT STATUS DISTRIBUTION")

display(
    df_premium_analysis['P1_EMP_STATUS']
    .value_counts(dropna=False)
)

employment_summary = (
    df_premium_analysis
    .groupby('P1_EMP_STATUS', dropna=False)
    ['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median'
    )
    .sort_values('Median_Premium', ascending=False)
)

print("\nPREMIUM SUMMARY BY EMPLOYMENT STATUS")
display(employment_summary.round(2))

employment_order = employment_summary.index.tolist()

plt.figure(figsize=(12, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='P1_EMP_STATUS',
    y='LAST_ANN_PREM_GROSS',
    order=employment_order,
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Annual Gross Premium by Employment Status')
plt.xlabel('Employment Status Code')
plt.ylabel('Annual Gross Premium')
plt.tight_layout()
plt.show()


# In[159]:


# PAYMENT METHOD VS POLICY STATUS

payment_map = (
    df_task1_clean
    .set_index('Police')['PAYMENT_METHOD']
)

df_premium_analysis['PAYMENT_METHOD'] = (
    df_premium_analysis['Police'].map(payment_map)
)

print("PAYMENT METHOD DISTRIBUTION")

display(
    df_premium_analysis['PAYMENT_METHOD']
    .value_counts(dropna=False)
)

payment_status_table = pd.crosstab(
    df_premium_analysis['PAYMENT_METHOD'],
    df_premium_analysis['POL_STATUS'],
    margins=True
)

print("\nPAYMENT METHOD VS POLICY STATUS")
display(payment_status_table)

payment_status_percentage = (
    pd.crosstab(
        df_premium_analysis['PAYMENT_METHOD'],
        df_premium_analysis['POL_STATUS'],
        normalize='index'
    ) * 100
)

print("\nROW-WISE PERCENTAGES")
display(payment_status_percentage.round(2))

payment_status_percentage.plot(
    kind='bar',
    stacked=True,
    figsize=(11, 6)
)

plt.title('Policy Status Distribution by Payment Method')
plt.xlabel('Payment Method')
plt.ylabel('Percentage of Policies')
plt.xticks(rotation=0)
plt.legend(title='Policy Status', bbox_to_anchor=(1.02, 1))
plt.tight_layout()
plt.show()


# In[160]:


#  EMPLOYMENT STATUS VS POLICY STATUS

employment_status_table = pd.crosstab(
    df_premium_analysis['P1_EMP_STATUS'],
    df_premium_analysis['POL_STATUS']
)

print("EMPLOYMENT STATUS VS POLICY STATUS")
display(employment_status_table)

employment_status_percentage = (
    pd.crosstab(
        df_premium_analysis['P1_EMP_STATUS'],
        df_premium_analysis['POL_STATUS'],
        normalize='index'
    ) * 100
)

print("\nROW-WISE EMPLOYMENT STATUS PERCENTAGES")
display(employment_status_percentage.round(2))

employment_status_percentage.plot(
    kind='bar',
    stacked=True,
    figsize=(12, 7)
)

plt.title('Policy Status Distribution by Employment Status')
plt.xlabel('Employment Status Code')
plt.ylabel('Percentage of Policies')
plt.xticks(rotation=0)
plt.legend(title='Policy Status', bbox_to_anchor=(1.02, 1))
plt.tight_layout()
plt.show()


# SCREENSHOT 11B: PAYMENT FREQUENCY

print("\nPAYMENT FREQUENCY DISTRIBUTION")

display(
    df_task1_clean['PAYMENT_FREQUENCY']
    .value_counts(dropna=False)
    .rename_axis('PAYMENT_FREQUENCY')
    .reset_index(name='Policy_Count')
)

print(
    "\nUnique non-missing values:",
    df_task1_clean['PAYMENT_FREQUENCY'].nunique()
)

payment_frequency_table = pd.crosstab(
    df_task1_clean['PAYMENT_FREQUENCY'],
    df_task1_clean['POL_STATUS'],
    dropna=False
)

print("\nPAYMENT FREQUENCY VS POLICY STATUS")
display(payment_frequency_table)


# In[161]:


# MTA VS NON-MTA

mta_premium_summary = (
    df_premium_analysis
    .groupby('MTA_FLAG')['LAST_ANN_PREM_GROSS']
    .agg(
        Policy_Count='count',
        Mean_Premium='mean',
        Median_Premium='median',
        Standard_Deviation='std',
        Minimum_Premium='min',
        Maximum_Premium='max'
    )
)

print("MTA VS NON-MTA PREMIUM SUMMARY")
display(mta_premium_summary.round(2))

df_non_mta = df_premium_analysis[
    df_premium_analysis['MTA_FLAG'] == 'N'
].copy()

df_mta_only = df_premium_analysis[
    df_premium_analysis['MTA_FLAG'] == 'Y'
].copy()

print("\nANALYTICAL POPULATION VALIDATION")
print("Total:", len(df_premium_analysis))
print("Non-MTA:", len(df_non_mta))
print("MTA:", len(df_mta_only))
print("Reconciled:", len(df_non_mta) + len(df_mta_only)
      == len(df_premium_analysis))

plt.figure(figsize=(9, 6))

sns.boxplot(
    data=df_premium_analysis,
    x='MTA_FLAG',
    y='LAST_ANN_PREM_GROSS',
    showfliers=False
)

plt.ylim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Annual Gross Premium: MTA vs Non-MTA Policies')
plt.xlabel('MTA Flag')
plt.ylabel('Annual Gross Premium')
plt.tight_layout()
plt.show()

plt.figure(figsize=(11, 6))

plt.hist(
    df_non_mta['LAST_ANN_PREM_GROSS'],
    bins=50,
    alpha=.55,
    label='Non-MTA',
    density=True
)

plt.hist(
    df_mta_only['LAST_ANN_PREM_GROSS'],
    bins=50,
    alpha=.55,
    label='MTA',
    density=True
)

plt.xlim(
    0,
    df_premium_analysis['LAST_ANN_PREM_GROSS'].quantile(.99)
)

plt.title('Premium Distribution: MTA vs Non-MTA Policies')
plt.xlabel('Annual Gross Premium')
plt.ylabel('Density')
plt.legend()
plt.tight_layout()
plt.show()


# In[162]:


import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

pd.set_option('display.max_columns', None)
pd.set_option('display.width', 200)
pd.set_option('display.max_rows', 100)


# In[ ]:




