# -*- coding: utf-8 -*-
"""
Created on Thu Aug  8 19:07:41 2024

@author: 310274377
November 2024: Update of v2 
IsEdge column replaced by column FractionDistanceNearestEdge

Applicable to processed CSV file(s) generated with 
Yolo script v7 icw hairmatching v_0_0_4
Including filtering options: 
    OUT = hair in before picture categorized as "atskin" or "missing value"
    
Output file: Generate a side-by-side (hair) CSV per respondent including
iso a longlist. 

"""

import os
import glob
import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog

def select_folder():
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    folder_selected = filedialog.askdirectory(initialdir="C:/Users/310274377/OneDrive - Philips/CMT/2026_Projects",title="Select a Folder to Process")
    if folder_selected and not folder_selected.endswith(os.sep):
        folder_selected += os.sep  # Add trailing slash/backslash
    return folder_selected

# Use the function to get the path
directory = select_folder()

#%%

print(f"Selected folder: {directory}")



# Define the directory containing the CSV files
#directory = 'C:/Users/310274377/OneDrive - Philips/CMT/2024_Projects/05_Splendid_wk2511'
outfolder = directory+"/post-process/"  # Replace with the desired path


# Function to archive files from the outfolder instead of deleting them
def clear_output_folder(folder_path):
    # Check if the folder exists
    if os.path.exists(folder_path):
        # Create archive folder with timestamp
        from datetime import datetime
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        archive_folder = os.path.join(folder_path, f"archive_{timestamp}")
        os.makedirs(archive_folder, exist_ok=True)
        
        # List all files in the folder (not recursive)
        files_in_folder = os.listdir(folder_path)
        moved_count = 0
        
        # Loop through the files and move them to archive
        for file in files_in_folder:
            file_path = os.path.join(folder_path, file)
            if os.path.isfile(file_path):
                import shutil
                shutil.move(file_path, os.path.join(archive_folder, file))
                moved_count += 1
        
        if moved_count > 0:
            print(f"Moved {moved_count} file(s) from {folder_path} to {archive_folder}")
        else:
            print(f"No files to archive in {folder_path}")
    else:
        print(f"The folder {folder_path} does not exist.")

# Clear the outfolder before proceeding (excluding subfolders)
clear_output_folder(outfolder)

# Define a few selections for pixelsize, filters and saving
pixelsize = 5.12  # Define the correct pixel size conversion factor
Save = "n"  # Set to "y" if you want to save the processed DataFrames
Rename ="n"

## --------------------------------------------------------------- Read distribution file --------------------------------------------------------------------------------------
# Use glob to find Excel files with "Distributionlist" in the filename (case-independent)
excel_files = glob.glob(os.path.join(directory, '*.xlsx'))
distribution_files = [f for f in excel_files if 'distributionlist' in os.path.basename(f).lower()]

if not distribution_files:
    raise FileNotFoundError(f"No Excel file containing 'Distributionlist' found in {directory}")
elif len(distribution_files) > 1:
    print(f"⚠️ Warning: Multiple distribution files found. Using first one: {os.path.basename(distribution_files[0])}")

excel_file_path = distribution_files[0]
print(f"Using distribution file: {os.path.basename(excel_file_path)}")

# Read the Excel file
df_distr = pd.read_excel(excel_file_path)
df_distr.rename(columns={'Unummer': 'IdentyficationNumber'}, inplace=True)
      
##----------------------------------------------------------------Post-processing----------------------------------------------------------------------------------------------

#%%
# Get a list of all CSV files in the directory
csv_files = glob.glob(os.path.join(directory, '**', '*.csv'), recursive=True)

# List to collect all processed DataFrames
all_processed_dfs = []

# Process each CSV file
for i, csv_file in enumerate(csv_files, start=1):
    print(f"\nProcessing file {i}/{len(csv_files)}:")
    print(csv_file)
    
    try:
        # Read the CSV file with error handling for different separators
        try:
            df = pd.read_csv(csv_file, sep=';')
        except (pd.errors.ParserError, pd.errors.EmptyDataError):
            # Try comma separator if semicolon fails
            df = pd.read_csv(csv_file, sep=',')
        
        # Validate essential columns exist
        required_columns = ['Length', 'Width', 'MatchUUID', 'MeasurementName']
        missing_cols = [col for col in required_columns if col not in df.columns]
        if missing_cols:
            print(f"  ⚠️ Skipping file - missing columns: {missing_cols}")
            continue
        
        # Check if file is empty
        if df.empty:
            print(f"  ⚠️ Skipping file - no data rows")
            continue
    
        # Multiply with pixelsize (with error handling for non-numeric values)
        df['Length'] = pd.to_numeric(df['Length'], errors='coerce') * pixelsize
        df['Width'] = pd.to_numeric(df['Width'], errors='coerce') * pixelsize
          
        # Merge df with df_firstvisit on 'FirstName' and include both 'Rechts' and 'Links' columns
        df = df.merge(df_distr[['IdentyficationNumber', 'Visit1-Links', 'Visit1-Rechts']], on='IdentyficationNumber', how='left')
        df = df.merge(df_distr[['IdentyficationNumber', 'Visit2-Links', 'Visit2-Rechts']], on='IdentyficationNumber', how='left')
        
        # Verify merge was successful (check if we have data after merge)
        if df.empty:
            print(f"  ⚠️ Skipping file - no matching IdentyficationNumber in distribution file")
            continue
        
        # Separate the attributes that should remain the same
        attribute_cols = ['MatchUUID', 'FirstName', 'LastName', 'IdentyficationNumber', 'PatientGuid', 
                         'Location', 'Visit1-Links', 'Visit1-Rechts', 'Visit2-Links', 'Visit2-Rechts', 'Model Name']
        # Only select columns that actually exist
        available_attrs = [col for col in attribute_cols if col in df.columns]
        df_other_attributes = df[available_attrs].drop_duplicates()
        
        # Pivot the DataFrame dynamically for all measurement attributes
        
        # Step 1: Create a unique identifier for duplicates in each MatchUUID and MeasurementName group
        df['duplicate_id'] = df.groupby(['MatchUUID', 'MeasurementName']).cumcount()
        
        # Define pivot attributes with their column prefixes (None = no prefix, keep original column names)
        pivot_attributes = [
            ('Length', None),  # No prefix for Length
            ('Confidence', 'Confidence_'),
            ('FractionDistanceNearestEdge', 'IsEdge_'),
            ('Label', 'Label_'),
            ('Width', 'Width_'),
            ('Angle', 'Angle_')
        ]
        
        # Dynamically pivot each attribute
        pivoted_dfs = []
        for value_col, prefix in pivot_attributes:
            if value_col in df.columns:
                try:
                    df_pivoted = df.pivot(
                        index=['MatchUUID', 'duplicate_id'], 
                        columns='MeasurementName', 
                        values=value_col
                    ).reset_index()
                    
                    # Drop duplicate_id
                    df_pivoted = df_pivoted.drop(columns='duplicate_id')
                    
                    # Apply prefix to columns (except MatchUUID)
                    if prefix:
                        df_pivoted.columns = [
                            f'{prefix}{col}' if col != 'MatchUUID' else col 
                            for col in df_pivoted.columns
                        ]
                    
                    pivoted_dfs.append(df_pivoted)
                except Exception as e:
                    print(f"⚠️ Warning: Could not pivot column '{value_col}': {e}")
        
        # Merge all pivoted DataFrames
        if pivoted_dfs:
            df_combined = pivoted_dfs[0]
            for df_pivoted in pivoted_dfs[1:]:
                df_combined = df_combined.merge(df_pivoted, on='MatchUUID', how='outer')
            
            # Merge the combined DataFrame with the other attributes
            df_merged = pd.merge(df_combined, df_other_attributes, on='MatchUUID', how='left')
        else:
            print("⚠️ Warning: No attributes could be pivoted")
            df_merged = df_other_attributes
            
        ### Clean the dataframe
        
        # Split the 'Location' column
        split_columns = df_merged['Location'].str.split(r'[\\_]', expand=True)
        split_columns.columns = ['Prefix', 'Side', 'Location1', 'Position'] # Rename the columns
        split_columns = split_columns.drop(columns=['Prefix'])# Drop the 'Prefix' column
        
        
        # Combine the new columns with the original DataFrame
        df_merged = pd.concat([df_merged, split_columns], axis=1)
        df_merged = df_merged.drop(columns=['Location'])# Drop the original 'Location' column if no longer needed
        df_merged = df_merged.rename(columns={'Location1': 'Location'}) # Rename some columns
               
        # Sort the DataFrame based on multiple columns
        df_sorted = df_merged.sort_values(by=['Side', 'Location', 'Position'])
        df_sorted['Appliance_visit1'] = df_sorted.apply(lambda row: row['Visit1-Rechts'] if row['Side'] == 'RIGHT' else row['Visit1-Links'], axis=1)
        df_sorted['Appliance_visit2'] = df_sorted.apply(lambda row: row['Visit2-Rechts'] if row['Side'] == 'RIGHT' else row['Visit2-Links'], axis=1)
        df_sorted = df_sorted.drop(columns=['Visit1-Links', 'Visit1-Rechts', 'Visit2-Links','Visit2-Rechts'])
        
        
        # Function to clean the tensor values
        def clean_tensor_values(tensor_value):
            # Only attempt to replace if the value is a string
            if isinstance(tensor_value, str):
                return tensor_value.replace('tensor(', '').replace(')', '')
            return tensor_value
        
        # Select columns that contain 'Confidence'
        columns_to_clean = df_sorted.filter(like='Confidence').columns
        # Apply the function to the relevant columns
        for col in columns_to_clean:
            df_sorted[col] = df_sorted[col].apply(clean_tensor_values).astype(float)
        
        
        # Dynamically identify label columns
        is_atskin_columns = df_sorted.filter(like='Label').columns
        
        print("Label columns found:")
        print(list(is_atskin_columns))
        print("Aantal label kolommen:", len(is_atskin_columns))
        
        # Separate before and 24hr label columns dynamically
        before_label_cols = [col for col in is_atskin_columns if 'before' in col.lower()]
        after_label_cols = [col for col in is_atskin_columns if '24hr' in col.lower()]
    
    
        # Function to determine the label (more robust - doesn't rely on column order)
        def determine_hairlabel(row):
            # Initialize the label
            label = 'hair'
            
            # Check if any 'before' column contains 'AtSkin'
            for col in before_label_cols:
                if isinstance(row[col], str) and 'AtSkin' in row[col]:
                    label = 'atskin_before'
                    return label
            
            # Check for missing YoLo hairs in before columns
            for col in before_label_cols:
                if pd.isna(row[col]):
                    label = 'hair_not_found_before'
                    return label
                    
            # Check for missing YoLo hairs in after (24hr) columns
            for col in after_label_cols:
                if pd.isna(row[col]):
                    label = 'hair_not_found_after'
                    return label
            
            return label
    
    
    # Apply the function to each row in the DataFrame and store the result in a new column
        df_sorted['Before_atskin_or_notfound'] = df_sorted.apply(determine_hairlabel, axis=1)
     
        # Create the 'In-Out' column as metadata (actual filtering happens later)
        # This helps track why rows might be excluded in the final filtering step
        df_sorted['In-Out'] = np.where(df_sorted['Before_atskin_or_notfound'] == 'hair', 'in', 'out')
        
        # Remove duplicate MatchUUIDs
        df_sorted = df_sorted.drop_duplicates(subset='MatchUUID', keep='first')
        
             
        # Get the value from the 'FirstName' column and define the file name
        filename_prefix = df['IdentyficationNumber'].iloc[0]
        file_name = f"{filename_prefix}_side-by-side_data.csv"
        
        # Save the new side-by-side file     
        if Save == "y": 
          df_sorted.to_csv(outfolder+file_name, index=False)
          print("DataFrame saved to file.")
        else:
          print("Not saved")
        # Collect the processed DataFrame
        all_processed_dfs.append(df_sorted)
    except Exception as e:
        print(f"❌ ERROR in file: {csv_file}")
        print(e)
        continue 
    

# Combine all processed DataFrames into a single DataFrame
combined_df = pd.concat(all_processed_dfs, ignore_index=True)
# Split combined_df based on unique values in 'Appliance_visit1'
split_dfs = {label: sub_df for label, sub_df in combined_df.groupby('Appliance_visit1')}


def rename_columns(df, label, other_label):
    """
    Dynamically renames columns based on label patterns.
    Searches for columns containing the label/other_label names and renames them appropriately.
    More robust than relying on column positions.
    """
    new_columns = []
    renamed_count = 0
    
    for col in df.columns:
        new_col = col
        
        # Check if this column contains the label or other_label (case-insensitive)
        col_lower = col.lower()
        label_lower = label.lower()
        other_label_lower = other_label.lower()
        
        # If column contains the label name, rename it
        if label_lower in col_lower:
            # Replace the old label name with new format
            # Handle different measurement suffixes
            if 'confidence' in col_lower:
                new_col = col.replace(label, f'Confidence_{label}')
            elif 'isedge' in col_lower or 'fractiondistance' in col_lower:
                new_col = col.replace(label, f'IsEdge_{label}')
            elif 'width' in col_lower:
                new_col = col.replace(label, f'Width_{label}')
            elif 'angle' in col_lower:
                new_col = col.replace(label, f'Angle_{label}')
            elif 'label' in col_lower:
                new_col = col.replace(label, f'Label_{label}')
            else:
                # For measurement columns (length/value columns) - case-independent check
                new_col = f'{label}_24hr' if '24hr' not in col_lower and 'before' not in col_lower else col
                if col == label or col.strip() == label:
                    new_col = f'{label}_24hr'
            renamed_count += 1
                
        # Same for other_label
        elif other_label_lower in col_lower:
            if 'confidence' in col_lower:
                new_col = col.replace(other_label, f'Confidence_{other_label}')
            elif 'isedge' in col_lower or 'fractiondistance' in col_lower:
                new_col = col.replace(other_label, f'IsEdge_{other_label}')
            elif 'width' in col_lower:
                new_col = col.replace(other_label, f'Width_{other_label}')
            elif 'angle' in col_lower:
                new_col = col.replace(other_label, f'Angle_{other_label}')
            elif 'label' in col_lower:
                new_col = col.replace(other_label, f'Label_{other_label}')
            else:
                # For measurement columns (length/value columns) - case-independent check
                new_col = f'{other_label}_24hr' if '24hr' not in col_lower and 'before' not in col_lower else col
                if col == other_label or col.strip() == other_label:
                    new_col = f'{other_label}_24hr'
            renamed_count += 1
        
        new_columns.append(new_col)
    
    df.columns = new_columns
    print(f"  Renamed {renamed_count} columns for label '{label}'")
    return df

def get_unique_labels_from_columns(df):
    """
    Extracts unique device labels from Label columns.
    Looks for patterns like 'Label_DEVICE_24hr' or 'Label_DEVICE_before' (case-independent).
    """
    label_cols = [col for col in df.columns if 'Label_' in col and ('_24hr' in col.lower() or '_before' in col.lower())]
    labels = set()
    for col in label_cols:
        # Extract device name between 'Label_' and '_24hr' or '_before' (case-independent)
        parts = col.replace('Label_', '').replace('_24hr', '').replace('_24Hr', '').replace('_before', '').replace('_Before', '')
        if parts:
            labels.add(parts)
    return list(labels)

# Get all unique labels from split_dfs (based on Appliance_visit1 column)
unique_labels = list(split_dfs.keys())
print(f"\nDetected unique Appliance values: {unique_labels}")

# Check if we have multiple visits embedded in column names (e.g., wk2606, wk2609)
# This happens when both visits are in the same rows
visit_labels_from_columns = get_unique_labels_from_columns(combined_df)
print(f"Detected visit identifiers from column names: {visit_labels_from_columns}")

# If column names show 2+ visit identifiers but Appliance shows only 1,
# then both visits are in same rows - skip splitting and renaming
if len(visit_labels_from_columns) >= 2 and len(unique_labels) == 1:
    print("\n✓ Detected multi-visit data in column names (both visits in same rows)")
    print("  Skipping Appliance-based split - will separate visits later based on column names")
    print(f"  Visit identifiers: {visit_labels_from_columns}")
    
    # Keep the combined_df as-is, don't split or rename
    combined_df.drop(columns=['Before_atskin_or_notfound'], errors='ignore', inplace=True)
    combined_df.to_csv(outfolder + "Combined_Stacked_UnCLEANED_output_inclHairmatching.csv", index=False)
    
elif len(unique_labels) >= 2:
    # Traditional case: different Appliance values, split and process separately
    print("\n✓ Detected separate Appliance groups - processing each separately")
    first_label, second_label = unique_labels[:2]

    for label in unique_labels:
        # Assign other_label dynamically
        other_label = second_label if label == first_label else first_label

        # Rename columns dynamically
        renamed_df = rename_columns(split_dfs[label], label, other_label)

        # Save the renamed DataFrame
        split_file_path = os.path.join(outfolder, f"split_FirstVisit{label}_renamed.csv")
        renamed_df.to_csv(split_file_path, index=False)

    print(f"Processed and saved: {split_file_path}")
    
    #%%
    # Step 2: Read the newly processed files
    files_to_read = [os.path.join(outfolder, file) for file in os.listdir(outfolder) if "split_" in file and file.endswith("_renamed.csv")]
    #%%
    def read_csv_with_headers(file_path, header_row=0):
        try:
            df = pd.read_csv(file_path, header=header_row)
            df['SourceFile'] = os.path.basename(file_path)
        except Exception as e:
            print(f"Error reading file {file_path}: {e}")
            return None
        return df

    dfs = []
    for file in files_to_read:
        df = read_csv_with_headers(file)
        if df is not None:
            dfs.append(df)

    combined_df = pd.concat(dfs, ignore_index=True)
    # Keep Appliance_visit1 and Appliance_visit2 for proper Device assignment later
    combined_df.drop(columns=['Before_atskin_or_notfound'], errors='ignore', inplace=True)

    combined_df.to_csv(outfolder + "Combined_Stacked_UnCLEANED_output_inclHairmatching.csv", index=False)
else:
    print("\n⚠️ Only one Appliance value and no multi-visit columns detected")
    print("  Proceeding with data as-is")
    combined_df.drop(columns=['Before_atskin_or_notfound'], errors='ignore', inplace=True)
    combined_df.to_csv(outfolder + "Combined_Stacked_UnCLEANED_output_inclHairmatching.csv", index=False)

#%% ====================== NEW FILTERING LOGIC STARTS HERE (Line 354+) ======================

# CSV inlezen
df = combined_df.copy()

# Identify columns with "Label" in their name (case-independent)
label_columns = [col for col in df.columns if 'Label' in col]
before_columns = [col for col in label_columns if 'before' in col.lower()]
hr24_columns = [col for col in label_columns if '24hr' in col.lower()]

# Dynamically detect unique labels from the dataframe columns
if 'unique_labels' not in globals() or not unique_labels:
    unique_labels = get_unique_labels_from_columns(df)
    
print(f"\n{'='*60}")
print("APPLYING NEW BELOW SKIN FILTERING LOGIC")
print(f"{'='*60}")
print(f"\nDetected device labels: {unique_labels}")
print(f"Found {len(label_columns)} Label columns:")
print(f"  Before columns: {before_columns}")
print(f"  24hr columns: {hr24_columns}")

print(f"\nOriginal dataframe shape: {df.shape}")

# Apply filters dynamically based on detected label columns
# 1. Both 'before' columns must be 'Hair'
# 2. For 24hr columns:
#    - One is NaN and the other is Hair or AtSkin, OR
#    - Both are AtSkin or Hair

if len(before_columns) >= 2 and len(hr24_columns) >= 2:
    # Use the actual column names that were detected
    before_col1, before_col2 = before_columns[0], before_columns[1]
    hr24_col1, hr24_col2 = hr24_columns[0], hr24_columns[1]
    
    # Condition 1: Both 'before' columns must be 'Hair'
    condition_both_before_hair = (df[before_col1] == 'Hair') & (df[before_col2] == 'Hair')
    
    # Condition 2: 24hr condition - (one NaN + other is Hair/AtSkin) OR (both are AtSkin) OR (both are Hair) OR (one AtSkin + other Hair)
    condition_24hr = (
        (df[hr24_col1].isna() & df[hr24_col2].isin(['Hair', 'AtSkin'])) |
        (df[hr24_col2].isna() & df[hr24_col1].isin(['Hair', 'AtSkin'])) |
        ((df[hr24_col1] == 'AtSkin') & (df[hr24_col2] == 'AtSkin')) |
        ((df[hr24_col1] == 'Hair') & (df[hr24_col2] == 'Hair')) |
        ((df[hr24_col1] == 'AtSkin') & (df[hr24_col2] == 'Hair')) |
        ((df[hr24_col1] == 'Hair') & (df[hr24_col2] == 'AtSkin'))
    )
    
    df_filtered = df[condition_both_before_hair & condition_24hr].copy()
    
    print(f"\nFiltered dataframe shape: {df_filtered.shape}")
    print(f"Rows removed: {len(df) - len(df_filtered)}")
    
    # Display breakdown of filtering
    print("\n--- Filtering Breakdown ---")
    print(f"Rows where both 'before' columns are 'Hair': {condition_both_before_hair.sum()}")
    print(f"Rows where 24hr condition is met: {condition_24hr.sum()}")
    print(f"  - One 24hr is NaN, other is Hair/AtSkin: {((df[hr24_col1].isna() & df[hr24_col2].isin(['Hair', 'AtSkin'])) | (df[hr24_col2].isna() & df[hr24_col1].isin(['Hair', 'AtSkin']))).sum()}")
    print(f"  - Both 24hr are AtSkin: {((df[hr24_col1] == 'AtSkin') & (df[hr24_col2] == 'AtSkin')).sum()}")
    print(f"  - Both 24hr are Hair: {((df[hr24_col1] == 'Hair') & (df[hr24_col2] == 'Hair')).sum()}")
    print(f"  - One 24hr is AtSkin, other is Hair: {((df[hr24_col1] == 'AtSkin') & (df[hr24_col2] == 'Hair')).sum() + ((df[hr24_col1] == 'Hair') & (df[hr24_col2] == 'AtSkin')).sum()}")
    print(f"Rows meeting both conditions: {len(df_filtered)}")
else:
    print(f"\n⚠️ WARNING: Expected at least 2 before and 2 24hr columns")
    print(f"  Found {len(before_columns)} before columns and {len(hr24_columns)} 24hr columns")
    print("Skipping filtering - using all rows")
    df_filtered = df.copy()

# Optional: Show some examples of filtered data
print("\n--- Sample of Filtered Data ---")
print(df_filtered[label_columns].head(10))


# Add corrected length columns based on the actual column structure
def add_corrected_length_columns_v2(df, hr24_columns):
    """
    Adds corrected length columns with two different approaches using actual column names.
    Works with column names like 'Label_24hr_wk2606_Eng_CMT1_1_Rocket'.
    """
    
    for label_col in hr24_columns:
        # Extract the corresponding length column name by removing 'Label_' prefix
        # From 'Label_24hr_...' get '24hr_...' then find matching length column
        length_col = label_col.replace('Label_', '')
        
        # Check if the length column exists
        if length_col in df.columns:
            # Type 1: Set to 0 only if label is "AtSkin" (exclude below skin)
            corrected_col_name = f"Length_corrected_{length_col}"
            df[corrected_col_name] = np.where(
                df[label_col] == "AtSkin",
                0,
                df[length_col]
            )
            
            # Type 2: Set to 0 if label is "AtSkin" OR NaN (include below skin assumption)
            corrected_col_name_inclbelow = f"Length_corrected_inclbelow_{length_col}"
            df[corrected_col_name_inclbelow] = np.where(
                (df[label_col] == "AtSkin") | (df[label_col].isna()),
                0,
                df[length_col]
            )
        else:
            print(f"  ⚠️ Warning: Length column '{length_col}' not found for label column '{label_col}'")
    
    return df


# Apply the corrected length function using actual column names
print("\n--- Adding Corrected Length Columns ---")
df_filtered = add_corrected_length_columns_v2(df_filtered, hr24_columns)

print("\n--- Corrected Length Columns Added ---")
corrected_cols = [col for col in df_filtered.columns if 'Length_corrected' in col]
print(f"New columns: {corrected_cols}")
print("\nSample of corrected length data:")
display_cols = label_columns + [col for col in df_filtered.columns if 'Length_corrected' in col or ('_24hr' in col and 'Label' not in col and 'Length' not in col)]
print(df_filtered[display_cols].head(10))

# Save the filtered dataframe
filtered_df = df_filtered.copy()  # Rename for consistency
filtered_df.to_csv(outfolder + "Combined_Stacked_Cleaned_output_inclHairmatching.csv", index=False)
print(f"\nFiltered dataframe saved to: {outfolder}Combined_Stacked_Cleaned_output_inclHairmatching.csv")

# Step 4: Dynamically identify the two sets of measurement columns
# Extract unique measurement suffixes from 24hr columns (excluding 'Label_')
# These represent VISIT identifiers (e.g., wk2606 = Visit 1, wk2609 = Visit 2)
measurement_suffixes = []
for col in hr24_columns:
    # Extract identifier by removing 'Label_' prefix and time suffixes
    # Handle both patterns:
    #   - Label_wk2608_CMT_2CV_1_24hr (24hr at end)
    #   - Label_24hr_wk2608_CMT_2CV_1 (24hr at beginning after Label_)
    suffix = col.replace('Label_', '')  # Remove Label_ prefix
    
    # Remove time-related suffixes (case-insensitive approach)
    for time_pattern in ['_24hr', '_24Hr', '_Before', '_before', '24hr_', '24Hr_', 'Before_', 'before_']:
        suffix = suffix.replace(time_pattern, '')
    
    # Clean up any double underscores or leading/trailing underscores
    suffix = suffix.replace('__', '_').strip('_')
    
    if suffix and suffix not in measurement_suffixes:
        measurement_suffixes.append(suffix)

# Get the two visit identifiers from the column patterns
visit_ids = list(set(measurement_suffixes))[:2]  # Get unique visit identifiers
print(f"\nDetected visit identifiers in columns: {visit_ids}")

# Determine which visit_id corresponds to Visit 1 vs Visit 2
# Primary method: Check numerical suffix in identifier (_1 = Visit 1, _2 = Visit 2)
# Fallback: Check which identifier appears in "FirstVisit" source files
visit1_id = None
visit2_id = None

if len(visit_ids) >= 2:
    # First, try to assign based on numerical suffix in identifier
    for visit_id in visit_ids:
        if visit_id.endswith('_1'):
            visit1_id = visit_id
            print(f"  {visit_id}: Assigned to Visit 1 (ends with '_1')")
        elif visit_id.endswith('_2'):
            visit2_id = visit_id
            print(f"  {visit_id}: Assigned to Visit 2 (ends with '_2')")
    
    # If suffix-based assignment didn't work, try week number comparison
    if not visit1_id or not visit2_id:
        print("  No numerical suffixes found, trying week number comparison...")
        import re
        week_numbers = {}
        for visit_id in visit_ids:
            # Extract week number (e.g., 'wk2606' -> 2606)
            match = re.search(r'wk(\d+)', visit_id, re.IGNORECASE)
            if match:
                week_numbers[visit_id] = int(match.group(1))
        
        if len(week_numbers) == 2:
            # Sort by week number - earlier week is Visit 1
            sorted_visits = sorted(week_numbers.items(), key=lambda x: x[1])
            visit1_id = sorted_visits[0][0]
            visit2_id = sorted_visits[1][0]
            print(f"  {visit1_id} (wk{week_numbers[visit1_id]}): Assigned to Visit 1 (earlier week)")
            print(f"  {visit2_id} (wk{week_numbers[visit2_id]}): Assigned to Visit 2 (later week)")
    
    # If still not assigned and SourceFile column exists, use FirstVisit file counting as fallback
    if (not visit1_id or not visit2_id) and 'SourceFile' in filtered_df.columns:
        print("  Week numbers not found, using SourceFile analysis...")
        for visit_id in visit_ids:
            if visit_id == visit1_id or visit_id == visit2_id:
                continue  # Skip already assigned
            
            # Find rows where this visit_id has data
            visit_label_cols = [col for col in hr24_columns if visit_id in col]
            if visit_label_cols:
                # Check if rows with data for this visit_id come from FirstVisit files
                rows_with_data = filtered_df[filtered_df[visit_label_cols[0]].notna()]
                firstvisit_count = rows_with_data['SourceFile'].str.contains('FirstVisit', na=False, case=False).sum()
                
                print(f"  {visit_id}: {firstvisit_count} rows from FirstVisit files")
                
                if firstvisit_count > len(rows_with_data) / 2:  # Majority are FirstVisit
                    if not visit1_id:
                        visit1_id = visit_id
                else:
                    if not visit2_id:
                        visit2_id = visit_id
    
    # If one wasn't assigned, assign it
    if visit1_id and not visit2_id:
        visit2_id = [v for v in visit_ids if v != visit1_id][0]
    elif visit2_id and not visit1_id:
        visit1_id = [v for v in visit_ids if v != visit2_id][0]
    
    print(f"\nVisit mapping determined:")
    print(f"  Visit 1 identifier: {visit1_id}")
    print(f"  Visit 2 identifier: {visit2_id}")
    
    # Get all columns for each visit
    column_names = filtered_df.columns
    visit1_cols = [col for col in column_names if visit1_id in col and visit2_id not in col]
    visit2_cols = [col for col in column_names if visit2_id in col and visit1_id not in col]
    
    print(f"Visit 1 ({visit1_id}): {len(visit1_cols)} columns")
    print(f"Visit 2 ({visit2_id}): {len(visit2_cols)} columns")
    
    if len(visit1_cols) == 0 or len(visit2_cols) == 0:
        print("⚠️ WARNING: Could not separate columns by visit identifier")
        print(f"  Visit 1 columns: {len(visit1_cols)}, Visit 2 columns: {len(visit2_cols)}")
else:
    print("⚠️ WARNING: Could not detect two visit identifiers")
    visit1_id, visit2_id = "Visit1", "Visit2"
    visit1_cols = []
    visit2_cols = []

# Create DataFrames with dynamic labels - ensure all necessary columns are included
base_cols = ['MatchUUID', 'FirstName', 'LastName', 'IdentyficationNumber', 'PatientGuid', 
             'Model Name', 'Side', 'Location', 'Position', 'In-Out', 'SourceFile', 
             'Appliance_visit1', 'Appliance_visit2']

# Only include base columns that exist
available_base_cols = [col for col in base_cols if col in filtered_df.columns]

if len(visit1_cols) > 0 and len(visit2_cols) > 0:
    # Create two dataframes: one for Visit 1 data, one for Visit 2 data
    visit1_df = filtered_df[available_base_cols + visit1_cols].copy()
    visit2_df = filtered_df[available_base_cols + visit2_cols].copy()
    
    # Device is determined by Side + Visit from the original distribution file
    # If we have Appliance_visit1 and Appliance_visit2 columns, use them
    if 'Appliance_visit1' in visit1_df.columns:
        visit1_df['Device'] = visit1_df['Appliance_visit1']
    else:
        # Fallback: extract from SourceFile
        def extract_appliance_from_sourcefile(source_file):
            for appliance in unique_labels:
                if appliance in source_file:
                    return appliance
            return "Unknown"
        visit1_df['Device'] = visit1_df['SourceFile'].apply(extract_appliance_from_sourcefile)
    
    if 'Appliance_visit2' in visit2_df.columns:
        visit2_df['Device'] = visit2_df['Appliance_visit2']
    else:
        # Fallback: extract from SourceFile
        visit2_df['Device'] = visit2_df['SourceFile'].apply(extract_appliance_from_sourcefile)
    
    # Add Visit column
    visit1_df['Visit'] = 1
    visit2_df['Visit'] = 2
    
    # Drop the original Appliance columns as they're now in Device
    visit1_df.drop(columns=['Appliance_visit1', 'Appliance_visit2'], errors='ignore', inplace=True)
    visit2_df.drop(columns=['Appliance_visit1', 'Appliance_visit2'], errors='ignore', inplace=True)

    # Rename columns dynamically - remove visit-specific suffixes
    visit1_df.columns = [col.replace(visit1_id, '').replace('__', '_').strip('_') if visit1_id in col else col for col in visit1_df.columns]
    visit2_df.columns = [col.replace(visit2_id, '').replace('__', '_').strip('_') if visit2_id in col else col for col in visit2_df.columns]

    # Stack the DataFrames
    stacked_df = pd.concat([visit1_df, visit2_df], ignore_index=True)
    
    stacked_df.to_csv(outfolder + "Combined_Stacked_Cleaned_output_inclHairmatching_1.csv", sep=';', index=False, decimal=',')

    print(f"\nFinal stacked dataset saved to: {outfolder}Combined_Stacked_Cleaned_output_inclHairmatching_1.csv")
    print(f"Stacked dataframe shape: {stacked_df.shape}")
else:
    print("\n⚠️ ERROR: Could not create stacked output - no device columns identified")
    print("Saving filtered dataframe only")

print(f"\n{'='*60}")
print("PROCESSING COMPLETE!")
print(f"{'='*60}")

