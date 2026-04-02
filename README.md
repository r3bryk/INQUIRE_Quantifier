# INQUIRE_Quantifier.py

## Description

`INQUIRE_Quantifier.py` is a comprehensive quantitative data processing script designed for GC×GC/LC-MS workflows. It performs multi-step data transformation, including:

- Median ratio calculations for feature filtering
- Total component area recalculation based on spectral intensities
- Mass quantification using internal standards (IS) and optional reference standards (QS)
- Concentration normalization to sample weight
- Recovery calculations for quality control
- Optional metadata enrichment (RI, CAS consensus)
- Automated Excel export with extensive formatting

The script is highly interactive and requires user input at multiple stages to control processing logic.

**NB!** The script is tailored to specific input files formatting. It must be edited to be used for any other case.

## What does the script do

The script does the following:

1. Loads input files via GUI selection. Prompts the user to select:

- Main analytical dataset (`.xlsx`, `.csv`, `.txt`)
- Sample weight and IS/RS information file (semi-quantification)
- Optionally: Reference standard (QS) file (quantification).

2. Input validation and inspection:

- Verifies file formats
- Prints: DataFrame structure (`df.info()`) and first 5 rows of each input file
- Stops execution if files are not selected.

3. Median area ratios calculation (optional). If enabled by the user:

- Defines column groups: `UMU blanks, Field blanks (FB), NIST blanks, Real sample columns (user-defined start point)`.
- Calculates: `Area_Median(Samples)` → median of sample areas above cutoff; `Area_Median(UMU blanks)`, `Area_Median(FB)`.
- Computes ratios: `Area_Median_Ratio(UMU)`; `Area_Median_Ratio(FB)`.
- Inserts required columns if missing: `"Area_Median(Samples)", "Area_Median(UMU blanks)", "Area_Median(FB)", "Area_Median_Ratio(UMU)", "Area_Median_Ratio(FB)"`.

4. Total component area calculation (optional). If enabled:

- Uses spectral data: `"Spectrum_Sync2D"` (preferred) or `"Spectrum"`.
- Parses spectrum formats: `(mz|intensity)(mz|intensity)` or `mz:intensity mz:intensity`.
- Computes: `Total intensity = sum of all fragment intensities` and `Quant mass intensity`.
- Recalculates peak areas: `Total Area = Raw Area × (Total Intensity / Quant Mass Intensity)`.
- Appends new columns: `*_TotalArea` for each sample.

5. Mass calculation (core functionality).

- Determines internal standard (IS) and reference standard (RS) based on: `"R.I. calc"` (retention index) and predefined `RI ranges`.
- Uses: `IS-based quantification` and/or optional `QS-based correction` (if enabled)
- Calculates mass per feature: `Mass (ng) = Area_feature × (C_IS × spike_volume / Area_IS)` or with QS correction: `Mass ∝ (Area_feature / Area_IS_sample) × (Area_IS_QS / Area_feature_QS) × scaling factors`
- Skips rows marked as `"IS"` or `"RS"` in `"Keep"` column or missing required values.
- Outputs: `*_Mass, ng` columns.

6. Concentration calculation (ng/g).

- Uses sample weights from info file `"Weight, g"`.
- Computes `Conc (ng/g) = Mass (ng) / Sample weight (g)`
- Outputs: `*_Conc, ng/g` columns.

7. Optional concentration conversion (µg/g). If enabled:

- `Conc (µg/g) = Conc (ng/g) / 1000`
- Adds `*_Conc, µg/g` columns
- Avoids duplication if already present.

8. Data rounding and formatting. Applies:

- Integer rounding for areas
- Adaptive rounding for mass and concentration
- Significant figures for µg/g values.

9. Recovery calculation.

- Calculates recovery (%) for IS compounds using RS correction: `Recovery ∝ (IS/RS ratio in sample) / (IS/RS ratio in QS)`
- Outputs: Recovery per sample and QS mix and average recovery per IS
- Saves separate Excel file `*_Quant_Recoveries.xlsx`.

10. Retention Index processing (optional):

- Populates `"R.I. lib"` in a stepwise fashion from `"RI_Semi-Std_NP"` or `"RI_Std_NP"` or `"RI_AI"`
- Adds `"R.I. source"`
- Calculates: `R.I. delta = R.I. calc − R.I. lib`.

11. CAS consensus (optional):

- Validates CAS format (`NNNNNN-NN-N`)
- Combines: `"CAS"` and `"CAS_PubChem"`
- Outputs: `"CAS_Consensus"`.

12. Column cleanup (optional): Drops predefined irrelevant columns if present.

13. Output generation.

- Full processed dataset: `*_Quant_All.xlsx`
- Concentration-only dataset: `*_Quant_Conc.xlsx`. Includes metadata columns (user-defined cutoff) and only concentration columns.

14. Applies extensive Excel formatting using `openpyxl`:

- Column coloring by type
- Conditional formatting (e.g., intensity thresholds)
- Column width adjustments
- Header formatting
- Freeze panes and zoom.

## Prerequisites

Before using the script, several applications/tools have to be installed:

1. Visual Studio Code; https://code.visualstudio.com/download.
2. Python 3; https://www.python.org/downloads/windows/.
3. Python Extension in Visual Studio Code > Extensions (`Ctrl + Shift + X`) > Search “python” > Press `Install`.

Then, the required packages, i.e. `pandas`, `numpy`, `xlsxwriter`, and `openpyxl`, must be installed as follows:
Visual Studio Code > Terminal > New Terminal > In terminal, type `pip install pandas numpy openpyxl xlsxwriter` > Press `Enter`.

## How to use the script

To use the script, the following steps must be executed:

1. Run the script:

- Right mouse click anywhere in Visual Studio Code script file > Run Python > Run Python File in Terminal or press `play` button in the top-right corner.

2. Select input files:

- A file dialog window will appear
- Select main dataset
- Select sample weight / IS file
- Optionally select QS file
- Click `Open`.

3. Respond to prompts:

- Enable/disable processing steps
- Provide column names
- Provide cutoff values.

## Notes and recommendations

**Input data requirements**

1. Main analytical dataset - Mandatory columns:

- `"Name"`
- `"Quant mass"`
- `"Base mass"`
- Strongly required: `"Spectrum"` or `"Spectrum_Sync2D"`, `"R.I. calc"`, `"Keep"`
- Sample data: Multiple sample peak area columns
- Optional but recommended: `"CAS"`, `"CAS_PubChem"`, `"RI_Semi-Std_NP"`, `"RI_Std_NP"`, `"RI_AI"`.

2. Sample weight & IS/RS file:

- `"Weight, g"`
- `"IS / RS spike, µL"`
- Sample names (must match dataset)

3. Reference standard (QS) file (optional) - Mandatory columns

- `"Name_Sync2D"`
- `"C(ref. std), ng/uL"`
- `"Standard_INQUIRE"`
- `"V(ref. std+IS+RS), mL"`

**Limitations**

- No fuzzy matching.
- Hardcoded blank/sample column names in some steps.
- Heavy reliance on user input correctness.
- Performance may be slow for large datasets.

## License

[![MIT License](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/license/mit)

Intended for academic and research use.
