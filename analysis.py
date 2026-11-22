"""
ED309 Research Project: Quantitative Descriptive Analysis
Study: Attitudes Toward Foreign Language Education and Academic Experience Among Boğaziçi University Students
Description: Calculates frequencies, percentages, and descriptive statistics (mean, SD, median, min, max)
             for Questions 1-19 from the anonymized dataset.
"""

import pandas as pd
import numpy as np


# 1. IMPORTING THE DATA
# Load the dataset from the Excel spreadsheet (Sheet: Sayfa2)
file_path = "dataset.xlsx"
df_raw = pd.read_excel(file_path, sheet_name="Sayfa2")


# 2. PREPARING THE DATASET
# Remove personally identifying labels if needed and verify participant count
df_responses = df_raw.copy()
total_participants = len(df_responses)
print(f"Total number of participants: {total_participants}\n")

# Define categorical questions (Q1-Q9, Q11-Q12, Q14-Q15, Q17-Q18) and 5-point Likert scale questions (Q10, Q13, Q16, Q19)
all_quant_columns = df_responses.columns[1:20]
likert_question_indices = [10, 13, 16, 19]


# 3. ANALYZING THE RESPONSES & GENERATING RESULTS
# Store summary outputs in lists for clean export
categorical_results = []
likert_results = []

for idx, col_name in enumerate(all_quant_columns, start=1):
    print("=" * 80)
    print(f"Question {idx}: {col_name}")
    print("-" * 80)

    # Calculate frequency and percentage distribution for each response option
    freq_series = df_responses[col_name].value_counts(dropna=False)
    pct_series = (freq_series / total_participants * 100).round(2)

    summary_table = pd.DataFrame({
        "Response": freq_series.index,
        "Frequency": freq_series.values,
        "Percentage (%)": pct_series.values
    })
    print(summary_table.to_string(index=False))

    # Record frequency table rows
    for _, row in summary_table.iterrows():
        categorical_results.append({
            "Question_No": f"Q{idx}",
            "Question_Text": col_name,
            "Response": row["Response"],
            "Frequency": row["Frequency"],
            "Percentage (%)": row["Percentage (%)"]
        })

    # For 5-point Likert scale items, also compute parametric & non-parametric descriptive statistics
    if idx in likert_question_indices:
        numeric_scores = pd.to_numeric(df_responses[col_name], errors="coerce")
        mean_val = round(numeric_scores.mean(), 2)
        sd_val = round(numeric_scores.std(ddof=1), 2)
        median_val = round(numeric_scores.median(), 2)
        min_val = numeric_scores.min()
        max_val = numeric_scores.max()

        print(f"\nDescriptive Statistics (1-5 Scale) -> Mean: {mean_val}, SD: {sd_val}, Median: {median_val}, Min: {min_val}, Max: {max_val}")

        likert_results.append({
            "Question_No": f"Q{idx}",
            "Question_Text": col_name,
            "Mean": mean_val,
            "SD": sd_val,
            "Median": median_val,
            "Min": min_val,
            "Max": max_val
        })

    print("\n")


# 4. EXPORTING THE RESULTS
# Save the computed tables to an Excel output file for reporting and verification
df_freq_export = pd.DataFrame(categorical_results)
df_likert_export = pd.DataFrame(likert_results)

with pd.ExcelWriter("ed309_descriptive_results.xlsx", engine="openpyxl") as writer:
    df_freq_export.to_excel(writer, sheet_name="Frequencies_Percentages", index=False)
    df_likert_export.to_excel(writer, sheet_name="Likert_Descriptives", index=False)

print("Analysis completed successfully. Results saved to 'ed309_descriptive_results.xlsx'.")
