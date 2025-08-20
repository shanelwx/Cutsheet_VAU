# Libraries
import pandas as pd
import openpyxl
import easygui

# easygui to select files
samples_file_path = easygui.fileopenbox(title="Select the samples file", filetypes=["*.xlsx", "*.xls"])
dupes_file_path = easygui.fileopenbox(title="Select the dupes file", filetypes=["*.xlsx", "*.xls"])
standards_file_path = easygui.fileopenbox(title="Select the standards file", filetypes=["*.xlsx", "*.xls"])

# Load excel
workbook_samples = openpyxl.load_workbook(samples_file_path)
workbook_dupes = openpyxl.load_workbook(dupes_file_path)
workbook_standards = openpyxl.load_workbook(standards_file_path)

# table_data
sheet_samples = workbook_samples['Sheet']
sheet_dupes = workbook_dupes['Sheet']
sheet_standards = workbook_standards['Sheet']

# Convert the sheet to a DataFrame
df_samples = pd.DataFrame(sheet_samples.values)
df_samples.columns = df_samples.iloc[0]  # Set the first row as the header
df_samples = df_samples[1:]  # Remove the header row from the data

df_dupes = pd.DataFrame(sheet_dupes.values)
df_dupes.columns = df_dupes.iloc[0]  # Set the first row as the header
df_dupes = df_dupes[1:]  # Remove the header row from the data

df_standards = pd.DataFrame(sheet_standards.values)
df_standards.columns = df_standards.iloc[0]  # Set the first row as the header
df_standards = df_standards[1:]  # Remove the header row from the data

# Obtain hole id for output header
holeid = df_samples['Hole ID'].drop_duplicates()

# Merge dataframes and sort
id_df_samples = df_samples[['SampleID']] # Pull ids out
id_df_dupes = df_dupes[['SampleID']] # Pull ids out
id_df_standards = df_standards[['SampleID']] # Pull ids out
df_merged = pd.concat([id_df_samples, id_df_dupes, id_df_standards], ignore_index=True) # Merge
df_sorted = df_merged.sort_values(by='SampleID').reset_index(drop=True) # Sort and reset index

# Append necessary columns to df_sorted
df_join_sorted_1 = pd.merge(df_sorted, df_samples, on='SampleID', how='left') # left join df sample metadata
df_join_sorted_2 = pd.merge(df_sorted, df_dupes, on='SampleID', how='left') # left join df dupes metadata
df_join_sorted_1.update(df_join_sorted_2) # Replace df_join_sorted_1 metadata with df_join_sorted_2 for NaN values (merges dupes metadata onto df_join_sorted_1)
df_join_sorted_3 = pd.merge(df_join_sorted_1, df_standards, on='SampleID', how='left') # left join df standards metadata

# Remove unnecessary columns
df_join_sorted_3 = df_join_sorted_3.drop(columns=['Sampled By_x', 'Sampled Date_x', 'Sampled Date_y', 'Sampled By_y', 'Source ID'])

# Export to excel
export_path = easygui.diropenbox(title="Select the directory to save the cutsheet")
file_name = easygui.enterbox("Enter the name for the cutsheet file (without extension):", "Cutsheet File Name", default="Cutsheet")
file_path = f"{export_path}/{file_name}.xlsx"
df_join_sorted_3.to_excel(file_path, index=False)