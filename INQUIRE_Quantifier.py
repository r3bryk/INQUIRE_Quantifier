import pandas as pd
import tkinter as tk
from tkinter.filedialog import askopenfilename
import pandas as pd
import numpy as np
from datetime import datetime
import os
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.worksheet.dimensions import ColumnDimension
import xlsxwriter
import warnings
warnings.filterwarnings("ignore", category=pd.errors.PerformanceWarning)
import re



##########################################################################################
################################ Loading Input Files #####################################
##########################################################################################

# Creating the file opening dialogue window
root = tk.Tk()
root.withdraw()  # Prevents the tkinter window from coming up

# Opening the file
file_path = askopenfilename(title='Select CSV, TXT, or Excel file for processing...')
root.destroy()  # Closing the window

if not file_path:
    raise ValueError("WARNING: No file selected.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

# Print start time and save it as start_time variable
start_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
print(" ")
print(150 * "*")
print(f"Processing started at: {start_time}")
print(150 * "-")

# Load the input file based on its extension
print(f"Loading the input file {file_path}...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
if file_path.endswith('.xlsx'):
    df = pd.read_excel(file_path, engine='openpyxl')
elif file_path.endswith('.csv'):
    df = pd.read_csv(file_path, low_memory=False)
elif file_path.endswith('.txt'):
    df = pd.read_csv(file_path, delimiter='\t')
else:
    raise ValueError("Unsupported file format. Please select a CSV, TXT, or Excel file.")

print("File loaded successfully.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
print(150 * "-")

# Check the first few rows
print("Input file info: ")
print(df.info())
print(150 * "-")
print("First 5 rows: ")
print(df.head())
print(150 * "-")

# Load sample weight and IS/RS data file
print("Select file with sample weight & IS/RS information...")
root = tk.Tk()
root.withdraw()
info_path = askopenfilename(title='Select file with sample weight & IS/RS information...')
root.destroy()

if not info_path:
    raise ValueError("WARNING: No file with sample weight & IS/RS information selected.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

print(f"Loading the sample weight & IS/RS info file {info_path}...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
if info_path.endswith('.xlsx'):
    info_df = pd.read_excel(info_path, engine='openpyxl', index_col=0)
elif info_path.endswith('.csv'):
    info_df = pd.read_csv(info_path, index_col=0)
elif info_path.endswith('.txt'):
    info_df = pd.read_csv(info_path, delimiter='\t', index_col=0)
else:
    raise ValueError("Unsupported file format for info file.")

print("Info file loaded successfully.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
print(150 * "-")

# Check the first few rows
print("Sample weight & IS/RS file info: ")
print(info_df.info())
print(150 * "-")
print("First 5 rows: ")
print(info_df.head())
print(150 * "-")



##########################################################################################
############################# Median Ratios Calculation ##################################
##########################################################################################

# Ask user whether to calculate median area ratios
user_input_mrc = input(
    "Would you like to calculate median area ratios?\n"
    "0 = No\n"
    "1 = Yes\n"
    "Type your choice and press Enter: "
).strip()
print(" ")

if user_input_mrc == '0':
    print(f"Skipping median area ratios calculation.")
    print(150 * "-")
    pass
else:
    # Cutoff
    # cutoff = 18250
    user_cutoff = input("Enter area cutoff value (positive number, e.g., 18250): ").strip()
    cutoff = int(user_cutoff)
    print("Cutoff value:", cutoff)
    print(150 * "-")

    # Column specification
    umu_blank_cols = ['Blank_01_241112_012', 'Blank_02_241113_026', 'Blank_03_241114_044', 'Blank_04_241115_064']
    all_blank_cols = ['Blank_01_241112_012', 'Blank_02_241113_026', 'Blank_03_241114_044', 'Blank_04_241115_064',
                    'CZ_FB_01_241112_017', 'CZ_FB_02_241115_058', 'CZ_FB_03_241113_027', 'EE_FB_01_241112_022',
                    'EE_FB_02_241112_021', 'EE_FB_03_241114_048', 'IT_FB_02_241113_031', 'NL_FB_01_241115_052',
                    'NL_FB_02_241113_035', 'NL_FB_03_241113_032', 'PT_FB_01_241115_060', 'PT_FB_02_241115_059',
                    'PT_FB_03_241115_055', 'SI_FB_01_241112_018', 'SI_FB_02_241112_014', 'SI_FB_03_241112_016',
                    'UK_FB_01_241113_028', 'UK_FB_02_241112_020']
    field_blank_cols = ['CZ_FB_01_241112_017', 'CZ_FB_02_241115_058', 'CZ_FB_03_241113_027', 'EE_FB_01_241112_022',
                    'EE_FB_02_241112_021', 'EE_FB_03_241114_048', 'IT_FB_02_241113_031', 'NL_FB_01_241115_052',
                    'NL_FB_02_241113_035', 'NL_FB_03_241113_032', 'PT_FB_01_241115_060', 'PT_FB_02_241115_059',
                    'PT_FB_03_241115_055', 'SI_FB_01_241112_018', 'SI_FB_02_241112_014', 'SI_FB_03_241112_016',
                    'UK_FB_01_241113_028', 'UK_FB_02_241112_020']
    nist_cols = ['CZ_Blank_NIST_241023_098', 'EE_Blank_NIST_241023_106', 'IT_Blank_NIST_241023_102', 'NL_Blank_NIST_241022_094', 
                'PT_Blank_NIST_241023_108', 'SI_Blank_NIST_241023_104', 'UK_Blank_NIST_241023_100']
    cols_2_check = ["Area_Mean_Ratio(UMU)", "Area_Median_Ratio(UMU)", "Area_Median_Ratio(FB)", "Area_Median(Samples)", "Area_Median(UMU blanks)", "Area_Median(FB)"]

    # Specify column name after which real sample peak area columns list begins
    # start_col = 'NORMAN_241030_195'
    col_name = input(
        "Enter the name of the column after which real sample peak area columns start. \n"
        "NB! Think of excluding QC & reference standard samples. \n"
    ).strip()

    # Validate that the column exists in df
    if col_name not in df.columns:
        raise KeyError(f"WARNING: Column '{col_name}' not found in DataFrame. Please check spelling and try again.\n")

    # Get the index of the column after which real sample peak area columns start
    start_col = df.columns.get_loc(col_name) + 1

    print(f"Real sample peak area columns will be taken starting from index {start_col} (after '{col_name}').\n")
    sample_cols_for_df = df.columns[start_col:]

    # Exclude NIST, 'FB', and UMU blank columns
    real_sample_cols = [
        col for col in sample_cols_for_df
        if 'FB' not in col and col not in umu_blank_cols and col not in nist_cols
    ]
    N_real_samples = len(real_sample_cols)
    print(f"N_real_samples: {N_real_samples}. \nShould be 174 samples. \nNB! There are 7 NIST blanks, 18 FBs & 4 UMU blanks that are excluded from real samples.\n")

    # Run only if any of these columns are missing
    if not all(col in df.columns for col in cols_2_check):
        # Rename Area_Mean_Ratio to Area_Mean_Ratio(UMU)
        if "Area_Mean_Ratio" in df.columns:
            df.rename(columns={'Area_Mean_Ratio': 'Area_Mean_Ratio(UMU)'}, inplace=True)

        # Insert 'Area_Median_Ratio(UMU)' after 'Area_Mean_Ratio(UMU)'
        median_ratio_index = df.columns.get_loc('Area_Mean_Ratio(UMU)') + 1
        if 'Area_Median_Ratio(UMU)' not in df.columns:
            df.insert(median_ratio_index, 'Area_Median_Ratio(UMU)', np.nan)

        # Insert 'Area_Median_Ratio(FB)' after 'Area_Median_Ratio(UMU)'
        if 'Area_Median_Ratio(FB)' not in df.columns:
            df.insert(median_ratio_index + 1, 'Area_Median_Ratio(FB)', np.nan)

        # Insert 'Area_Median(Samples)' after 'Area_Median_Ratio(UMU)'
        if 'Area_Median(Samples)' not in df.columns:
            df.insert(median_ratio_index, 'Area_Median(Samples)', np.nan)

        # Insert 'Area_Median(UMU blanks)' after 'Area_Median_Ratio(UMU)'
        if 'Area_Median(UMU blanks)' not in df.columns:
            df.insert(median_ratio_index + 1, 'Area_Median(UMU blanks)', np.nan)

        # Insert 'Area_Median(FB)' after 'Area_Median_Ratio(UMU)'
        if 'Area_Median(FB)' not in df.columns:
            df.insert(median_ratio_index + 3, 'Area_Median(FB)', np.nan)

        # Calculate Area_Median(Samples)
        df['Area_Median(Samples)'] = df[real_sample_cols].apply(
            lambda row: row[row > cutoff].median(), axis=1
        )

        # Calculate Area_Median(UMU blanks)
        df['Area_Median(UMU blanks)'] = df[umu_blank_cols].apply(
            lambda row: row[row > 0].median(), axis=1
        )

        # Calculate Area_Median(FB)
        df['Area_Median(FB)'] = df[field_blank_cols].apply(
            lambda row: row[row > 0].median(), axis=1
        )

        # Calculate ratios
        df['Area_Median_Ratio(UMU)'] = (
            df['Area_Median(Samples)'] / df['Area_Median(UMU blanks)']
        ).round(0).astype('Int64')

        df['Area_Median_Ratio(FB)'] = (
            df['Area_Median(Samples)'] / df['Area_Median(FB)']
        ).round(0).astype('Int64')

        print(f"Calculated Area_Median_Ratio(UMU) and Area_Median_Ratio(FB).\n")
    else:
        print("Skipped median/ratio calculations — columns already present in input file.")
        print(150 * "-")



##########################################################################################
########################## Total Component Area Calculation ##############################
##########################################################################################

# Total Component Area = XIC Area * Total Intensity / XIC Intensity; Total Intensity = Sum(All Intensities)
# NB! Quant masses are used as current areas correspond to quant masses not base masses
# Switch ON/OFF total component area calculation
# calculate_total_area = True  # Set to True if you want to calculate total component area
calculate_total_area = input(
    "Would you like to calculate total component areas?\n"
    "0 = No\n"
    "1 = Yes\n"
    "Type your choice and press Enter: "
).strip()
print(" ")

if calculate_total_area == '0':
    print(f"Skipping total component areas calculation.")
    print(150 * "-")
    pass
else:
    # Calculate total component areas
    # if calculate_total_area:
    print("Calculating total component areas based on quant mass intensities...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

    # Ask user to specify the column name after which sample peak area columns start
    col_name = input(
        "Enter the name of the column after which sample peak area columns start. \n"
        "NB! Use the last column with raw peak areas if raw peak areas to be preserved. \n"
        "E.g., '_INIT' such as UK_HH_25_241105_277_INIT. \n"
    ).strip()

    # Validate that the column exists in df
    if col_name not in df.columns:
        raise KeyError(f"WARNING: Column '{col_name}' not found in DataFrame. Please check spelling and try again.\n")

    # Get the index of the column after which sample peak area columns start
    sample_start_idx = df.columns.get_loc(col_name) + 1

    print(f"Sample peak area columns will be taken starting from index {sample_start_idx} (after '{col_name}').\n")
    sample_cols = df.columns[sample_start_idx:]

    def recalculate_areas(row):
        # Use 'Spectrum_Sync2D' if available, otherwise use 'Spectrum'
        spectrum = row.get('Spectrum_Sync2D') or row.get('Spectrum')
        quant_mass = row['Quant mass']
        base_mass = row['Base mass']

        # Replace invalid quant_mass values (NaN, 0, non-numeric) with base_mass
        try:
            quant_mass_val = float(quant_mass)
            if quant_mass_val <= 0:
                quant_mass_val = float(base_mass)
        except (ValueError, TypeError):
            quant_mass_val = float(base_mass)

        if pd.isna(spectrum) or pd.isna(quant_mass_val):
            return [np.nan] * len(sample_cols)
        
        spectrum = spectrum.strip()
        mz_intensity = {}

        # Format 1: (mz|intensity)(mz|intensity)
        if '(' in spectrum and '|' in spectrum:
            pairs = spectrum.strip('()').split(')(')
            for pair in pairs:
                if '|' in pair:
                    try:
                        mz, intensity = pair.split('|')
                        mz_intensity[float(mz)] = float(intensity)
                    except ValueError:
                        continue

        # Format 2: mz:intensity mz:intensity
        elif ':' in spectrum and '(' not in spectrum:
            pairs = spectrum.split()
            for pair in pairs:
                if ':' in pair:
                    try:
                        mz, intensity = pair.split(':')
                        mz_intensity[float(mz)] = float(intensity)
                    except ValueError:
                        continue

        if not mz_intensity:
            return [np.nan] * len(sample_cols)
        
        total_intensity = sum(mz_intensity.values())
        
        # Check if quant_mass_val is present in spectrum, otherwise use base_mass
        if quant_mass_val not in mz_intensity:
            quant_mass_val = float(base_mass)

        quant_intensity = mz_intensity.get(quant_mass_val, np.nan)

        if pd.isna(total_intensity) or pd.isna(quant_intensity) or quant_intensity == 0:
            return [np.nan] * len(sample_cols)

        recalculated_areas = row[sample_cols] * total_intensity / quant_intensity
        return recalculated_areas.values.tolist()

    # Recalculate areas
    recalculated_values = df.apply(recalculate_areas, axis=1, result_type='expand')
    recalculated_values.columns = [f"{col}_TotalArea" for col in sample_cols]
    df = pd.concat([df, recalculated_values], axis=1)

    print("Total component area calculation completed.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    print(150 * "-")



##########################################################################################
################### Mass, Concentration, and Recovery Calculations #######################
##########################################################################################

################################## Mass Calculation ######################################
# Specify if quantification/reference standard (QS) file to be used for quantification
use_reference_standards_input = input(
    "Will any reference/quantification standard (QS) information be used for quantification?\n"
    "0 = No\n"
    "1 = Yes\n"
    "Type your choice and press Enter: "
).strip()   
print(" ")

use_reference_standards = use_reference_standards_input == "1"

# Open file dialog to select the quantification standard file if quantification/reference standards to be used
if use_reference_standards:
    print("Select file with reference standard (Mix #1 & #2) information...")
    root = tk.Tk()
    root.withdraw()  # Prevents the tkinter window from coming up

    file_path_qs = askopenfilename(title='Select file with reference standard (Mix #1 & #2) information...')
    root.destroy()  # Closing the window

    if not file_path_qs:
        raise ValueError("WARNING: No reference standard info file selected.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

    print(f"Loading the reference standard info file {file_path_qs}...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    if file_path_qs.endswith('.xlsx'):
        df_qs = pd.read_excel(file_path_qs, engine='openpyxl', index_col=0)
    elif file_path_qs.endswith('.csv'):
        df_qs = pd.read_csv(file_path_qs, index_col=0)
    elif file_path_qs.endswith('.txt'):
        df_qs = pd.read_csv(file_path_qs, delimiter='\t', index_col=0)
    else:
        raise ValueError("Unsupported file format for reference standard info file.")

    print("Reference standard info file loaded successfully.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'), "\n")

    # Get reference names from df_qs
    if 'Name_Sync2D' in df_qs.columns:
        reference_names = df_qs['Name_Sync2D'].dropna().unique().tolist()
        print(f"Total reference standards found in reference standard info file: \n{len(reference_names)}\n")
    else:
        reference_names = []
        print("WARNING: 'Name_Sync2D' column not found in reference standard info file.")
        print(150 * "!")
else:
    reference_names = []  # QS not used

# Determine sample peak area columns
sample_area_cols = [col for col in df.columns if '_TotalArea' in col]
sample_names = [col.replace('_TotalArea', '') for col in sample_area_cols]

# New RI cutoff values established by PH based on data review
def select_IS(ri):
    if 955 <= ri <= 2200:
        return 'Acenaphthene-d10'
    elif 2201 <= ri <= 3000:
        return 'Perylene-D12'
    elif 3001 <= ri <= 4000: # Was 3642 - too small value in some cases, e.g., for Alkane_C36
        return 'Dibenz[a,h]anthracene-D14'
    return None

def select_RS(ri, sample):
    if 955 <= ri <= 2210:
        if sample in ['EE_HH_09_241028_166']:
            return '13C12-PCB188'
        return '13C12-PCB97'
    elif 2211 <= ri <= 4000: # Was 3642 - too small value in some cases, e.g., for Alkane_C36
        return '13C12-PCB188'    
    return None

# Mass calculation (excluding rows with 'IS' or 'RS' in 'Keep')
print("Calculating feature masses based on spiked IS or reference standards if available...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
print(f"It will take a while...\n")

mass_cols = []
used_qs_names = set()
missing_qs_names = set()

for sample, col in zip(sample_names, sample_area_cols):
    new_col = col.replace('_TotalArea', '_Mass, ng')
    if new_col not in df.columns:
        mass_cols.append(new_col)  # Only track new ones

    for idx, row in df.iterrows():
        if str(row.get('Keep')).upper() in ['IS', 'RS']:
            df.at[idx, new_col] = np.nan
            continue

        name = row['Name']
        ri = row.get('R.I. calc')
        IS = select_IS(ri)
        RS = select_RS(ri, sample)
        
        if not IS or IS not in df['Name'].values:
            df.at[idx, new_col] = np.nan
            continue

        IS_area = df.loc[df['Name'] == IS, f"{sample}_TotalArea"].values
        if len(IS_area) == 0 or IS_area[0] in [0, np.nan]:
            df.at[idx, new_col] = np.nan
            continue

        area_feat = row[col]
        spike_vol_sample = info_df.at['IS / RS spike, µL', sample]
        C_IS = info_df.at[IS, sample]

        # Use quantification reference standard if available and needed        
        if use_reference_standards and name in reference_names:
            df_qs_row = df_qs[df_qs['Name_Sync2D'] == name]
            if not df_qs_row.empty:
                df_qs_row = df_qs_row.iloc[0]
                conc_qs = df_qs_row.get('C(ref. std), ng/uL', np.nan)
                standard_class = df_qs_row.get('Standard_INQUIRE', '')

                standard_mix_mapping = {
                    'Mix #1': 'INQUIRE_Mix_1_241026_142',
                    'Mix #2': 'INQUIRE_Mix_2_241021_077'
                }
                qs_col = standard_mix_mapping.get(standard_class)

                if f"{qs_col}_TotalArea" not in df.columns:
                    print(f"WARNING: QS column {qs_col}_TotalArea not found for {name}")
                    print(150 * "!")
                    df.at[idx, new_col] = np.nan
                    continue

                area_x_qs = df.loc[df['Name'] == name, f"{qs_col}_TotalArea"].values
                area_is_qs = df.loc[df['Name'] == IS, f"{qs_col}_TotalArea"].values

                if any(len(x) == 0 for x in [area_x_qs, area_is_qs]):
                    print(f"WARNING: Missing area(s) in QS for {name} or IS ({IS})")
                    print(150 * "!")
                    df.at[idx, new_col] = np.nan
                    continue

                spike_vol_qs = info_df.at['IS / RS spike, µL', qs_col]
                qs_volume_mL = df_qs_row.get('V(ref. std+IS+RS), mL', np.nan)
                qs_volume_uL = qs_volume_mL * 1000 if not pd.isna(qs_volume_mL) else np.nan

                if any(pd.isna(x) or x == 0 for x in [area_feat, conc_qs, IS_area[0], area_x_qs[0], area_is_qs[0], spike_vol_sample, spike_vol_qs, qs_volume_uL]):
                    df.at[idx, new_col] = np.nan
                else:
                    df.at[idx, new_col] = (area_feat / IS_area[0]) * (area_is_qs[0] / area_x_qs[0]) * (spike_vol_sample / spike_vol_qs) * (conc_qs * qs_volume_uL)
                    # df.at[idx, new_col] = (area_feat / IS_area[0]) * (area_is_qs[0] / area_x_qs[0]) * conc_qs # Incorrect
                    used_qs_names.add(name)

            else:
                print(f"WARNING: Reference standard {name} listed but not found in df_qs.")
                print(150 * "!")
                df.at[idx, new_col] = np.nan
                missing_qs_names.add(name)

        else:
            if not RS or RS not in df['Name'].values:
                df.at[idx, new_col] = np.nan
                continue

            RS_area = df.loc[df['Name'] == RS, f"{sample}_TotalArea"].values
            C_RS = info_df.at[RS, sample]

            if any(pd.isna(x) or x == 0 for x in [area_feat, spike_vol_sample, C_IS, C_RS, IS_area[0], RS_area[0]]):
                df.at[idx, new_col] = np.nan
            else:
                # df.at[idx, new_col] = (area_feat * C_IS * spike_vol_sample / IS_area[0]) * (RS_area[0] / (C_RS * spike_vol_sample)) # Using RS correction
                df.at[idx, new_col] = area_feat * (C_IS * spike_vol_sample) / IS_area[0]

print("Feature masses calculation completed.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'), "\n")
print("Matching mass columns,", len(mass_cols), "columns: \n", mass_cols, "\n")
print(f"Total reference standard features quantified using QS: {len(used_qs_names)}\n")
if used_qs_names:
    print("Quantified features from QS,", len(used_qs_names), "features: \n", sorted(used_qs_names))
else:
    print("WARNING: No reference standard features were quantified using the QS file.")
if missing_qs_names:
    print("WARNING: Reference standards in QS but not found in df:\n", sorted(missing_qs_names))
    print(150 * "-")
print(150 * "-")
print("DF with MASSES: ")
print(df)
print(150 * "-")



################ Concentration Calculation (Normalized to 1 g of Sample) #################
print("Normalizing to 1 g of sample...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'), "\n")
mass_cols = list(dict.fromkeys(col for col in df.columns if col.endswith('_Mass, ng'))) # Find all _Mass columns and remove duplicates 
print("Matching mass columns,", len(mass_cols), "columns:\n", mass_cols, "\n")
duplicates = [col for col in df.columns if df.columns.tolist().count(col) > 1]
print("Duplicate columns,", len(duplicates), "columns:\n", duplicates, "\n")

conc_cols = []
for mass_col in mass_cols:
    sample = mass_col.replace('_Mass, ng', '')
    new_col = f"{sample}_Conc, ng/g"
    conc_cols.append(new_col)

    if sample not in info_df.columns:
        raise KeyError(f"WARNING: Sample '{sample}' not found in info_df columns.")

    weight = info_df.at['Weight, g', sample]

    if weight == 0 or pd.isna(weight):
        df[new_col] = df[mass_col].copy()
    else:
        df[new_col] = df[mass_col] / weight

print("Normalization completed.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
print(150 * "-")



############################ Concentration Conversion to µg/g ############################
# Specify whether to run the conversion or not
choice = input(
    "Do you want to perform ng/g → µg/g conversion?\n"
    "0 = No\n"
    "1 = Yes\n"
    "Type your choice and press Enter: "
).strip() 
print(" ")

if choice.strip() not in ["0", "1"]:
    print("WARNING: Invalid input — skipping ng/g → µg/g conversion.")
    print(150 * "-")
    do_mcg_conversion = False
elif choice.strip() == "0":
    print("ng/g → µg/g conversion skipped by user.")
    print(150 * "-")
    do_mcg_conversion = False
else:
    # Proceed with the conversion
    do_mcg_conversion = True

# If user chose no (0) or invalid input, skip this code block
if not do_mcg_conversion:
    # Continue gracefully with the next sections of the script
    pass
else:
    print("Converting concentrations to µg/g (micrograms per 1 g of sample)...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'), "\n")

    # Check if "_Conc, µg/g" columns already exist
    existing_mcg_cols = [col for col in df.columns if col.endswith("_Conc, µg/g")]

    if len(existing_mcg_cols) > 0:
        print("µg/g columns already exist — skipping conversion.")
        print("Existing µg/g columns:", existing_mcg_cols)
        print(150 * "-")
        # Continue without running conversion
        pass
    else:
        # Find all ng/g concentration columns
        conc_ngg_cols = [col for col in df.columns if col.endswith("_Conc, ng/g")]
        print("ng/g concentration columns found,", len(conc_ngg_cols), "columns:\n", conc_ngg_cols, "\n")

        if not conc_ngg_cols:
            print("WARNING: No ng/g columns found — skipping conversion.")
            print(150 * "-")
            pass
        else:
            # Determine the insertion point: immediately after the last ng/g column
            last_ngg_pos = max(df.columns.get_loc(col) for col in conc_ngg_cols)
            insert_position = last_ngg_pos + 1  # Insert new columns block after the last ng/g column

            # Create new µg/g columns
            new_cols = {}
            for conc_col in conc_ngg_cols:
                sample = conc_col.replace("_Conc, ng/g", "")
                new_col = f"{sample}_Conc, µg/g"

                # Perform conversion safely (ng/g → µg/g = divide by 1000)
                with np.errstate(divide='ignore', invalid='ignore'):
                    new_vals = df[conc_col] / 1000

                new_cols[new_col] = new_vals

            # Insert all µg/g columns together in the correct location
            for i, (colname, values) in enumerate(new_cols.items()):
                df.insert(insert_position + i, colname, values)

            print("Conversion to µg/g (micrograms per 1 gram sample) completed.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
            print(150 * "-")



################### Rounding Sample Area and Mass/Concentrtion Values ####################
for col in df.columns:
    # Sample areas and "_TotalArea" columns
    if any(col.endswith(suffix) for suffix in sample_names + [f"{s}_TotalArea" for s in sample_names]):
        df[col] = df[col].round(0).astype('Int64')  # Round to integer
    # Mass and ng/g concentration columns
    elif col.endswith('_Mass, ng') or col.endswith('_Conc, ng/g'):
        # Use 2 decimal places for values ≥ 1 & 2 significant digits for values < 1
        df[col] = df[col].apply(
            lambda x: (
                float(f"{x:.2f}") if x >= 1 else float(f"{x:.2g}")
            ) if pd.notna(x) else np.nan
        )
    # µg/g concentration columns
    elif col.endswith('_Conc, µg/g'):
        # Round to 3 significant figures
        df[col] = df[col].apply(
            lambda x: float(f"{x:.3g}") if pd.notna(x) else np.nan
        )



##################### Recovery Calculation Using RS for IS Compounds #####################
print("Calculating recovery values...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'), "\n")
recovery_records = []

qs_samples = ['INQUIRE_Mix_1_241026_142', 'INQUIRE_Mix_2_241021_077']

for IS in ['Naphthalene-D8', 'Acenaphthene-d10', 'Perylene-D12', 'Dibenz[a,h]anthracene-D14']:
    if IS not in df['Name'].values:
        continue

    ri_values = df.loc[df['Name'] == IS, 'R.I. calc'].values
    if len(ri_values) == 0:
        continue
    ri = ri_values[0]

    for sample in sample_names:
        RS = select_RS(ri, sample)
        if RS not in df['Name'].values:
            continue

        try:
            area_IS_sample = df.loc[df['Name'] == IS, f"{sample}_TotalArea"].values[0]
            area_RS_sample = df.loc[df['Name'] == RS, f"{sample}_TotalArea"].values[0]
            C_IS_sample = info_df.at[IS, sample]
            C_RS_sample = info_df.at[RS, sample]
            vol_IS_sample = vol_RS_sample = info_df.at['IS / RS spike, µL', sample]
        except (KeyError, IndexError):
            continue

        for qs in qs_samples:
            try:
                area_IS_qs = df.loc[df['Name'] == IS, f"{qs}_TotalArea"].values[0]
                area_RS_qs = df.loc[df['Name'] == RS, f"{qs}_TotalArea"].values[0]
                C_IS_qs = info_df.at[IS, qs]
                C_RS_qs = info_df.at[RS, qs]
                vol_IS_qs = vol_RS_qs = info_df.at['IS / RS spike, µL', qs]
            except (KeyError, IndexError):
                continue

            # Ensure all values are valid
            all_values = [
                area_IS_sample, area_RS_sample, area_IS_qs, area_RS_qs,
                C_IS_sample, C_RS_sample, C_IS_qs, C_RS_qs,
                vol_IS_sample, vol_RS_sample, vol_IS_qs, vol_RS_qs
            ]
            if any(pd.isna(x) or x <= 0 for x in all_values):
                continue

            try:
                recovery = (
                    (area_IS_sample / (C_IS_sample * vol_IS_sample)) / (area_RS_sample / (C_RS_sample * vol_RS_sample))
                    *
                    (area_RS_qs / (C_RS_qs * vol_RS_qs)) / (area_IS_qs / (C_IS_qs * vol_IS_qs))
                ) * 100
            except ZeroDivisionError:
                continue

            if recovery < 0 or recovery > 1000:
                continue

            recovery_records.append({
                'IS name': IS,
                'Sample': sample,
                'QS': qs,
                'Recovery (%)': recovery
            })

# Create recovery DataFrame
recovery_df = pd.DataFrame(recovery_records)
print("recovery_df: ")
print(recovery_df)
print(150 * "-")

# Calculate average recovery per IS
average_recoveries = (
    recovery_df
    .groupby(['IS name', 'QS'])['Recovery (%)']
    .mean()
    .reset_index()
)
average_recoveries['Sample'] = 'Average'
average_recoveries = average_recoveries[['IS name', 'Sample', 'QS', 'Recovery (%)']]

# Combine and sort recovery_df with average rows in desired IS order
IS_order = ['Naphthalene-D8', 'Acenaphthene-d10', 'Perylene-D12', 'Dibenz[a,h]anthracene-D14']

# Sort both by IS_order and Sample
average_recoveries['IS name'] = pd.Categorical(average_recoveries['IS name'], categories=IS_order, ordered=True)
recovery_df['IS name'] = pd.Categorical(recovery_df['IS name'], categories=IS_order, ordered=True)
average_recoveries = average_recoveries.sort_values(['IS name'])
recovery_df = recovery_df.sort_values(['IS name', 'Sample'])

# Combine and format
recovery_df_sorted = pd.concat([average_recoveries, recovery_df], ignore_index=True)
recovery_df_sorted['Recovery (%)'] = recovery_df_sorted['Recovery (%)'].round(0).astype('Int64')

# Pivot to one row per IS-Sample with two QS columns
pivot_df = recovery_df_sorted.pivot_table(
    index=['IS name', 'Sample'],
    columns='QS',
    values='Recovery (%)',
    observed=False  # Explicitly preserve current behavior
).reset_index()

# Sort columns so Mix #1 and Mix #2 appear in order
pivot_df.columns.name = None  # Remove pandas auto-label
pivot_df = pivot_df.rename(columns={
    'INQUIRE_Mix_1_241026_142': 'Recovery Mix 1 (%)',
    'INQUIRE_Mix_2_241021_077': 'Recovery Mix 2 (%)'
})

# Re-order columns
pivot_df = pivot_df[['IS name', 'Sample', 'Recovery Mix 1 (%)', 'Recovery Mix 2 (%)']]

# Put 'Average' first
pivot_df['is_avg'] = pivot_df['Sample'] == 'Average'
pivot_df_sorted = pivot_df.sort_values(['is_avg', 'IS name', 'Sample'], ascending=[False, True, True]).drop(columns='is_avg')

# Calculate average recovery for Mix #1 & Mix #2
pivot_df_sorted.insert(
    pivot_df_sorted.columns.get_loc('Recovery Mix 2 (%)') + 1,
    'Recovery Average (%)',
    pivot_df_sorted[['Recovery Mix 1 (%)', 'Recovery Mix 2 (%)']].mean(axis=1).round(0).astype('Int64')
)

# Save to Excel and format file
base_path, ext = os.path.splitext(file_path)
pivot_output_path = f"{base_path}_Quant_Recoveries.xlsx"
with pd.ExcelWriter(pivot_output_path, engine='xlsxwriter') as writer:
    pivot_df_sorted.to_excel(writer, index=False, sheet_name='Recoveries')
    workbook  = writer.book
    worksheet = writer.sheets['Recoveries']
    worksheet.set_zoom(80)  # Set zoom to 80%
    
    # Create header format: wrap text, left-top aligned
    header_format = workbook.add_format({
        'align': 'left',
        'valign': 'top',
        'text_wrap': True,
        'bold': True
    })
    # Write headers manually with format
    for col_num, value in enumerate(pivot_df_sorted.columns.values):
        worksheet.write(0, col_num, value, header_format)
    # Set header row height (row 0)
    worksheet.set_row(0, 45)
    # Freeze the top row
    worksheet.freeze_panes(1, 0)

    # Autofit column widths based on content only
    for i, col in enumerate(pivot_df_sorted.columns):
        max_len = 0
        # Iterate through column values
        for val in pivot_df_sorted[col]:
            if pd.notna(val):
                max_len = max(max_len, len(str(val)))
        # Set column width (add small extra space)
        worksheet.set_column(i, i, max_len + 2)

print(f"Done calculating recovery values.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
print(f"Recovery values saved to: \n{pivot_output_path}")
print(150 * "-")



##########################################################################################
########################### Additional Data Manipulations ################################
##########################################################################################

############## Populate 'R.I. lib' with R.I. Values & Calculate R.I. delta ###############
# Ask user whether to populate 'R.I. lib' with R.I. values & calculate R.I. delta
choice = input(
    "Would you like to populate 'R.I. lib' with R.I. values & calculate R.I. delta?\n"
    "0 = No\n"
    "1 = Yes\n"
    "Type your choice and press Enter: "
).strip()
print(" ")

if choice not in ["0", "1"]:
    print("WARNING: Invalid input — skipping R.I. processing.")
    print(150 * "-")
    run_ri = False
elif choice == "0":
    print("R.I. processing skipped by user.")
    print(150 * "-")
    run_ri = False
else:
    run_ri = True

# Skip entire section and continue script
if not run_ri:
    pass
else:
    print("Populating 'R.I. lib' with R.I. values & calculating R.I. delta...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    # Insert 'R.I. source' column after 'R.I. delta'
    if 'R.I. source' not in df.columns:
        delta_idx = df.columns.get_loc('R.I. delta') + 1
        df.insert(delta_idx, 'R.I. source', pd.Series([np.nan] * len(df), dtype=object))

    # Fill missing 'R.I. lib' values and determine 'R.I. source'
    for idx, row in df.iterrows():
        # Skip row entirely if both R.I. lib and R.I. source already exist ---
        if pd.notna(row['R.I. lib']) and pd.notna(row['R.I. source']):
            continue

        # If R.I. lib exists but R.I. source is missing, do NOT overwrite, just skip
        if pd.notna(row['R.I. lib']) and pd.isna(row['R.I. source']):
            continue
        
        # Fill from alternative RI columns
        if pd.notna(row['RI_Semi-Std_NP']):
            df.at[idx, 'R.I. lib'] = row['RI_Semi-Std_NP']
            df.at[idx, 'R.I. source'] = 'Semi-Std_NP'
        elif pd.notna(row['RI_Std_NP']):
            df.at[idx, 'R.I. lib'] = row['RI_Std_NP']
            df.at[idx, 'R.I. source'] = 'Std_NP'
        elif pd.notna(row['RI_AI']):
            df.at[idx, 'R.I. lib'] = row['RI_AI']
            df.at[idx, 'R.I. source'] = 'AI'
        # If all are NaN, leave both columns as is (NaN)

    # Calculate R.I. delta after R.I. lib values are filled
    df['R.I. delta'] = df.apply(
        lambda row: row['R.I. calc'] - row['R.I. lib']
        if pd.notna(row['R.I. calc']) and pd.notna(row['R.I. lib'])
        else np.nan,
        axis=1
    )

    print("Done populating 'R.I. lib' with R.I. values & calculating R.I. delta...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    print(150 * "-")



########################### Retrieve CAS_Consensus Values ################################
# Function to validate and format CAS numbers as strings
def format_cas(cas_value):
    if pd.isna(cas_value):
        return np.nan
    # Proper CAS format: 2–7 digits-2 digits-1 digit
    cas_str = str(cas_value).strip()
    match = re.fullmatch(r'\d{2,7}-\d{2}-\d', cas_str)
    return cas_str if match else np.nan

# Ask user whether to retireve CAS_Consensus values
choice = input(
    "Would you like to retireve CAS_Consensus values based on CAS and CAS_PubChem (both must exist)?\n"
    "0 = No\n"
    "1 = Yes\n"
    "Type your choice and press Enter: "
).strip()
print(" ")

if choice not in ["0", "1"]:
    print("WARNING: Invalid input — skipping CAS_Consensus retrieval.")
    print(150 * "-")
    run_cas = False
elif choice == "0":
    print("CAS_Consensus retrieval skipped by user.")
    print(150 * "-")
    run_cas = False
else:
    run_cas = True

# Skip entire section and continue script if 0
if not run_cas:
    pass
else:
    print(f"Starting CAS_Consensus retrieval... {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    # Check for available CAS columns
    has_cas = 'CAS' in df.columns
    has_pubchem = 'CAS_PubChem' in df.columns

    # If neither CAS column exists, skip
    if not has_cas and not has_pubchem:
        print("WARNING: No CAS and/or CAS_PubChem columns found — skipping CAS consensus retrieval.")
    else:
        # Insert 'CAS_Consensus' column after 'CAS'
        if 'CAS_Consensus' not in df.columns:
            if has_cas:
                insert_idx = df.columns.get_loc('CAS') + 1
            elif has_pubchem:
                insert_idx = df.columns.get_loc('CAS_PubChem') + 1
            else:
                insert_idx = len(df.columns)
            df.insert(insert_idx, 'CAS_Consensus', np.nan)

        # Format CAS and CAS_PubChem columns properly if they are availbale
        if has_cas:
            df['CAS'] = df['CAS'].apply(format_cas)
        if has_pubchem:
            df['CAS_PubChem'] = df['CAS_PubChem'].apply(format_cas)

        # Copy all values from 'CAS_PubChem' (if available) to 'CAS_Consensus'
        if has_pubchem:
            df['CAS_Consensus'] = df['CAS_PubChem']

        # Fill missing values in 'CAS_Consensus' with values from 'CAS' if available
        if has_cas:
            mask_missing = df['CAS_Consensus'].isna() & df['CAS'].notna()
            df.loc[mask_missing, 'CAS_Consensus'] = df.loc[mask_missing, 'CAS']

        print(f"CAS_Consensus retrieval completed. {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print(150 * "-")



####################### Drop Specific Columns (If They Exist) ############################
# List of columns to drop
cols_to_drop = [
    'Merged features', 'Concerns', 'Edited', 'EDIT', 'Quality', 'Duplicate',
    'Delete', '0 count', 'Area ave.', 'RI Est, RI AI'
]
print("Searching for columns to drop:")
print(cols_to_drop, "\n")

# Determine which columns actually exist
dropped_cols = [col for col in cols_to_drop if col in df.columns]
# Drop only existing columns
df.drop(columns=dropped_cols, inplace=True)

if dropped_cols:
    print("Columns dropped:")
    print(dropped_cols)
else:
    print("WARNING: No columns from the list were found in the DataFrame.")
print(150 * "-")



##########################################################################################
######################### Print, Save & Format Processed Files ###########################
##########################################################################################

###################### Function to Format Processed Excel Files ##########################
def apply_excel_formatting(file_path, cutoff_value):
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    # Create fills
    fills = {
        "pale_yellow": PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid"),
        "pale_blue": PatternFill(start_color="CCFFFF", end_color="CCFFFF", fill_type="solid"),
        "pale_orange": PatternFill(start_color="FFE5CC", end_color="FFE5CC", fill_type="solid"),
        "pale_fuchsia": PatternFill(start_color="FFCCE5", end_color="FFCCE5", fill_type="solid"),
        "pale_red": PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid"),
        "light_grey": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),
        "dark_grey": PatternFill(start_color="FF808080", end_color="FF808080", fill_type="solid"),
        "deep_yellow": PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid"),
        "green": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    }

    # Map of column header to fill
    col_color_map = {
        "ID": "pale_yellow",
        "Med RT1 (sec)": "pale_blue",
        "Med RT2 (sec)": "pale_blue",
        "R.I. calc": "pale_orange",
        "DN": "pale_fuchsia",
        "DF (%)": "pale_fuchsia",
        "Samples": "pale_red",
        "Base mass": "light_grey",
        "Class": "green"
    }

    # Find header row and build column index
    header = [cell.value for cell in ws[1]]
    col_idx = {col: idx + 1 for idx, col in enumerate(header)}

    # Highlight full columns based on header
    for colname, fillkey in col_color_map.items():
        if colname in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[colname])
            for row in range(1, ws.max_row + 1):
                ws[f"{col_letter}{row}"].fill = fills[fillkey]
    
    # Prevent Excel from converting CAS# to date/time
    if "CAS" in col_idx:
        col_letter = openpyxl.utils.get_column_letter(col_idx["CAS"])
        for row in range(2, ws.max_row + 1):
            cell = ws[f"{col_letter}{row}"]
            cell.number_format = "@"

    # Headers alignment and row height
    for cell in ws[1]:
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws.row_dimensions[1].height = 60

    # Freeze top row
    ws.freeze_panes = "A2"

    # Set zoom level to 80%
    ws.sheet_view.zoomScale = 80

    # Set column width to 2.8
    width_2_8_cols = [
        "Merged features", "Concerns", "Edited", "EDIT", "Quality", "Duplicate", "Delete", "Source",
        "QM vs. BM", "CL", "CL Sync2D", "RI Est, RI AI", "CommonName", "TargetHit", "NormanHit", 
        "Priority", "Priority_1", "Priority_2", "Priority_3", "Priority_4", "Ranking", "Samples"
    ]
    for col in width_2_8_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 2.8

    # Set column width to 4.56
    width_4_6_cols = [
        "Quant mass", "Base mass", "Int(QM):Int(BM) (%)", "DN", "DN blanks", "DN UMU blanks",
        "DF (%)", "DF blanks (%)", "DF UMU blanks (%)", "DN CZ", "DF CZ (%)", "DN EE", "DF EE (%)",
        "DN IT", "DF IT (%)", "DN NL", "DF NL (%)", "DN PT", "DF PT (%)", "DN SI", "DF SI (%)",
        "DN UK", "DF UK (%)", "DN unknowns", "DF unknowns (%)", "Med RT2 (sec)", "Min RT2 (sec)",
        "Mean RT2 (sec)", "Max RT2 (sec)", "%RSD RT1", "%RSD RT2"
    ]
    for col in width_4_6_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 4.6

    # Set column width to 5
    width_5_cols = ["0 count", "M.W.", "Similarity", "Reverse", "Probability (%)", "R.I. delta"]
    for col in width_5_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 5
    
    # Set column width to 6
    width_6_cols = ["R.I. calc", "R.I. lib", "RI_Semi-Std_NP", "RI_Std_NP", "RI_AI"]
    for col in width_6_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 6

    # Set column width to 8
    width_8_cols = ["Med RT1 (sec)", "Min RT1 (sec)", "Mean RT1 (sec)", "Max RT1 (sec)"]
    for col in width_8_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 8

    # Set column width to 52
    width_52_cols = ["Name", "Reason"]
    for col in width_52_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 52

    # Set column width to 40
    width_40_cols = ["Class Sync2D", "Lib. search review", "Uses", "Use Classification"]
    for col in width_40_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            ws.column_dimensions[col_letter].width = 40

    # Auto-adjust selected columns (approximate by content length)
    auto_cols = ["ID", "Area ave.", "Formula", "CAS", "CAS_Consensus", "R.I. source", "Keep", "Classifications", "LOD", 
                "Area_Mean(UMU blanks)", "Area_Mean(Samples)", "Area_Mean_Ratio(UMU)", "Area_Median(Samples)", 
                "Area_Median(UMU blanks)", "Area_Median_Ratio(UMU)", "Area_Median(FB)", "Area_Median_Ratio(FB)", 
                "Class", "Class_PH", "Class_NORMAN", "Class_FUse", "Class_ChemExpo", "DTXSID_PubChem"]
    for col in auto_cols:
        if col in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx[col])
            max_length = 0
            for row in ws.iter_rows(min_row=2, min_col=col_idx[col], max_col=col_idx[col]):
                for cell in row:
                    try:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
            adjusted_width = min(max_length + 2, 100)
            ws.column_dimensions[col_letter].width = adjusted_width

    # Priority column
    if "Priority" in col_idx:
        col = openpyxl.utils.get_column_letter(col_idx["Priority"])
        ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", ColorScaleRule(
            start_type='num', start_value=0, start_color='F8696B',
            mid_type='num', mid_value=1, mid_color='FFEB84',
            end_type='num', end_value=2, end_color='63BE7B'))

    # Ranking column
    if "Ranking" in col_idx:
        col = openpyxl.utils.get_column_letter(col_idx["Ranking"])
        ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", ColorScaleRule(
            start_type='num', start_value=0, start_color='F8696B',
            mid_type='num', mid_value=1, mid_color='FFEB84',
            end_type='num', end_value=2, end_color='63BE7B'))

    # Values after “Samples”
    if "Samples" in col_idx:
        start_col = col_idx["Samples"] + 1
        for col in range(start_col, ws.max_column + 1):
            col_letter = openpyxl.utils.get_column_letter(col)
            header_value = ws[f"{col_letter}1"].value
            if header_value is None:
                continue
            range_str = f"{col_letter}2:{col_letter}{ws.max_row}"
            # 0 → grey
            ws.conditional_formatting.add(range_str, CellIsRule(operator='equal', formula=['0'], fill=fills["dark_grey"]))
            # -cutoff → deep yellow
            ws.conditional_formatting.add(range_str, CellIsRule(operator='equal', formula=[str(cutoff_value)], fill=fills["deep_yellow"]))
            ws.conditional_formatting.add(range_str, CellIsRule(operator='lessThan', formula=['0'], fill=fills["deep_yellow"]))
            # > 0 → green
            ws.conditional_formatting.add(range_str, CellIsRule(operator='greaterThan', formula=['0'], fill=fills["green"]))
    else:
        # Ask user to specify the column name after which sample peak area columns start
        col_name = input("Enter the name of the column after which sample peak area columns start: ").strip()

        # Validate that the column exists in df
        if col_name not in df.columns:
            raise KeyError(f"WARNING: Column '{col_name}' not found in DataFrame. Please check spelling and try again.\n")

        # Get the index of the column after which sample peak area columns start
        start_col = df.columns.get_loc(col_name) + 1
        print(f"Sample peak area columns will be taken starting from index {start_col} (after '{col_name}').")
        for col in range(start_col, ws.max_column + 1):
            col_letter = openpyxl.utils.get_column_letter(col)
            header_value = ws[f"{col_letter}1"].value
            if header_value is None:
                continue
            range_str = f"{col_letter}2:{col_letter}{ws.max_row}"
            # 0 → grey
            ws.conditional_formatting.add(range_str, CellIsRule(operator='equal', formula=['0'], fill=fills["dark_grey"]))
            # -cutoff → deep yellow
            ws.conditional_formatting.add(range_str, CellIsRule(operator='equal', formula=[str(cutoff_value)], fill=fills["deep_yellow"]))
            ws.conditional_formatting.add(range_str, CellIsRule(operator='lessThan', formula=['0'], fill=fills["deep_yellow"]))
            # > 0 → green
            ws.conditional_formatting.add(range_str, CellIsRule(operator='greaterThan', formula=['0'], fill=fills["green"]))

    # Save workbook
    wb.save(file_path)
    print(f"Formatting applied and saved to: \n{file_path}\n")



######### Save Final Concentration Table with Metadata and Only '_Conc' Columns ##########
print(f"Saving file with concentrations only. {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")

base_path, ext = os.path.splitext(file_path)
# metadata_cols = list(df.columns[:df.columns.get_loc('Samples') + 1])
col_name_metadata = input(
    "Enter the name of the column where metadata ends (inclusive): "
).strip()

# Validate that the column exists in df
if col_name_metadata not in df.columns:
    raise KeyError(f"WARNING: Column '{col_name_metadata}' not found in DataFrame. Please check spelling and try again.\n")

print(f"Metadata columns will be taken up to '{col_name_metadata}' (inclusive).\n")
metadata_cols = list(df.columns[:df.columns.get_loc(col_name_metadata) + 1])

# ng/g columns (already collected earlier)
ngg_cols = conc_cols
# µg/g concentration columns
mcg_cols = [col for col in df.columns if col.endswith("_Conc, µg/g")]
# Combine ng/g + µg/g while preserving order
all_conc_cols = ngg_cols + mcg_cols
# Build export table
conc_only_df = pd.concat([df[metadata_cols], df[all_conc_cols]], axis=1)
# Save file
conc_output_path = f"{base_path}_Quant_Conc.xlsx"
conc_only_df.to_excel(conc_output_path, index=False)

print(f"Done saving file with concentrations only. {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
print(f"File with concentrations only saved to: \n{conc_output_path}")
print(150 * "-")



############# Save Full Processed File & Apply Excel File Formatting Function ############
if file_path:
    print(f"Writing data to the output file... {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    base, ext = os.path.splitext(file_path)
    processed_path = f"{base}_Quant_All.xlsx"
    df.to_excel(processed_path, index=False, engine='openpyxl')

    # Apply formatting to processed data files
    print(f"Applying formatting to the processed data files... {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
    apply_excel_formatting(processed_path, cutoff_value=-18250)

    # Save and format the additional concentration-only file
    conc_only_df.to_excel(conc_output_path, index=False, engine='openpyxl')
    apply_excel_formatting(conc_output_path, cutoff_value=-18250)

    print(f"Done applying formatting to the processed data files. {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
    print(f"Formatted full processed data file saved to: \n{processed_path}")
    print(150 * "-")
else:
    print(150 * "!")
    print("WARNING: No file selected.")
    print(150 * "!")

# QC printing
print("Out DF — Concentrations: ")
print(conc_only_df)
print(150 * "-")
print("Out DF — Full: ")
print(df)
print(150 * "-")

print(f"Processing start time: {start_time}")
print(f"Processing end time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(150 * "*")
print(150 * "*")
