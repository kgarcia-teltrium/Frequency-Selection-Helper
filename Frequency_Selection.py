import os
import pandas as pd

# ==========================================================
# FILE PATHS
# ==========================================================

CSV_FILE = "HALTV (Pegasus)_Frequency_Selection_7192_7234.952_Uplink_0.csv"
IGNORE_FILE = "IgnoreList_2.0.xlsx"

MISSION_COLUMN = "Mission Spacecrafts"
OVERLAP_COLUMN = "Number of Overlapping Missions"

# ==========================================================
# CREATE UNIQUE OUTPUT FILE
# ==========================================================

base_name = "HALTV (Pegasus)_Frequency_Selection_7192_7234.952_Uplink_0"

OUTPUT_FILE = f"{base_name}.xlsx"

counter = 1

while os.path.exists(OUTPUT_FILE):
    OUTPUT_FILE = f"{base_name}_{counter}.xlsx"
    counter += 1

# ==========================================================
# NORMALIZATION FUNCTION
# ==========================================================

def normalize(name):
    return (
        str(name)
        .upper()
        .replace("(", "")
        .replace(")", "")
        .replace("[", "")
        .replace("]", "")
        .replace("-", " ")
        .replace("_", " ")
        .strip()
    )

# ==========================================================
# LOAD IGNORE LIST
# ==========================================================

ignore_missions = set()

print("Loading Ignore List...")

xls = pd.ExcelFile(IGNORE_FILE)

available_analysis_sheets = [
    sheet
    for sheet in xls.sheet_names
    if sheet in ["Lunar Analysis", "SPC Analysis"]
]

if not available_analysis_sheets:
    raise ValueError(
        "Could not find 'Lunar Analysis' or 'SPC Analysis' sheets."
    )

print("\nAvailable Analysis Sheets:")

for i, sheet in enumerate(available_analysis_sheets, start=1):
    print(f"{i}. {sheet}")

while True:

    try:

        choice = int(
            input("\nSelect analysis sheet (1 or 2): ")
        )

        if 1 <= choice <= len(available_analysis_sheets):

            selected_sheet = (
                available_analysis_sheets[choice - 1]
            )

            break

        print("Invalid selection.")

    except ValueError:

        print("Please enter a valid number.")

print(f"\nUsing sheet: {selected_sheet}")

# ==========================================================
# LOAD SELECTED SHEET
# ==========================================================

df_sheet = pd.read_excel(
    xls,
    sheet_name=selected_sheet
)

mission_col = None
action_col = None

for col in df_sheet.columns:

    col_lower = str(col).strip().lower()

    if "mission" in col_lower and "name" in col_lower:
        mission_col = col

    if col_lower == "action":
        action_col = col

if mission_col is None:
    raise ValueError(
        f"Mission column not found in '{selected_sheet}'."
    )

if action_col is None:
    raise ValueError(
        f"Action column not found in '{selected_sheet}'."
    )

ignored_rows = df_sheet[
    df_sheet[action_col]
    .fillna("")
    .astype(str)
    .str.contains("ignore", case=False, na=False)
]

for mission in ignored_rows[mission_col].dropna():

    ignore_missions.add(
        normalize(mission)
    )

print(
    f"Loaded {len(ignore_missions)} ignored missions"
)

# ==========================================================
# LOAD CSV
# ==========================================================

print("Loading Frequency Selection CSV...")

df = pd.read_csv(CSV_FILE)

if MISSION_COLUMN not in df.columns:

    raise ValueError(
        f"Column '{MISSION_COLUMN}' not found.\n"
        f"Available columns:\n{list(df.columns)}"
    )

# ==========================================================
# CLEAN MISSIONS
# ==========================================================

rows_to_keep = []

mission_entries_removed = 0

for _, row in df.iterrows():

    original_missions = str(
        row[MISSION_COLUMN]
    )

    missions = [
        mission.strip()
        for mission in original_missions.split(",")
        if mission.strip()
    ]

    remaining_missions = []
    removed_missions = []

    for mission in missions:

        if normalize(mission) in ignore_missions:

            removed_missions.append(mission)
            mission_entries_removed += 1

        else:

            remaining_missions.append(mission)

    # ======================================================
    # KEEP EVERY ROW
    # ======================================================

    row[MISSION_COLUMN] = ", ".join(
        remaining_missions
    )

    # ======================================================
    # AUDIT COLUMNS
    # ======================================================

    row["Original Mission Spacecrafts"] = (
        original_missions
    )

    row["Removed Missions"] = (
        ", ".join(removed_missions)
    )

    row["Number of Removed Missions"] = (
        len(removed_missions)
    )

    row["Analysis Sheet Used"] = (
        selected_sheet
    )

    # ======================================================
    # UPDATE OVERLAP COUNT
    # ======================================================

    if OVERLAP_COLUMN in row.index:

        row[OVERLAP_COLUMN] = (
            len(remaining_missions)
        )

    rows_to_keep.append(row)

clean_df = pd.DataFrame(rows_to_keep)

# ==========================================================
# REORDER COLUMNS
# ==========================================================

cols = clean_df.columns.tolist()

mission_idx = cols.index(MISSION_COLUMN)

cols.remove("Original Mission Spacecrafts")
cols.remove("Removed Missions")
cols.remove("Number of Removed Missions")
cols.remove("Analysis Sheet Used")

cols.insert(
    mission_idx + 1,
    "Original Mission Spacecrafts"
)

cols.insert(
    mission_idx + 2,
    "Removed Missions"
)

cols.insert(
    mission_idx + 3,
    "Number of Removed Missions"
)

cols.insert(
    mission_idx + 4,
    "Analysis Sheet Used"
)

clean_df = clean_df[cols]

# ==========================================================
# SAVE OUTPUT
# ==========================================================

print("Saving Excel output...")

with pd.ExcelWriter(
    OUTPUT_FILE,
    engine="openpyxl"
) as writer:

    clean_df.to_excel(
        writer,
        sheet_name="Filtered",
        index=False
    )

# ==========================================================
# SUMMARY
# ==========================================================

print("\nDone!")
print("=" * 60)
print(f"Using analysis sheet: {selected_sheet}")
print(f"Total rows processed: {len(df)}")
print(f"Rows written: {len(clean_df)}")
print(f"Mission entries removed: {mission_entries_removed}")
print(f"Unique ignored missions loaded: {len(ignore_missions)}")
print(f"Output file: {OUTPUT_FILE}")
print("=" * 60)