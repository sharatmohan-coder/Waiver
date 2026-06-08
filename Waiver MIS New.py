import glob
import os
import pandas as pd

# ==========================================
# 1. Paths & File Loading
# ==========================================
file_path = r"C:\Users\sharat.mohan_credits\Desktop\Waiver MIS\Python\Raw Waiver Data\waiver_data.csv"
# Pointing to the FOLDER containing multiple CSV lookup files
lookup_folder = r"C:\Users\sharat.mohan_credits\Desktop\Waiver MIS\Python\Output Files"
output_path = r"C:\Users\sharat.mohan_credits\Desktop\Waiver MIS\Python\Result Data\waiver_result.xlsx"

print("Loading raw waiver data...")
df = pd.read_csv(file_path)

# ==========================================
# 2. Create pivot-style grouped DataFrame
# ==========================================
pivot_df = df.pivot_table(
    index="reference",
    columns="allocationtype",
    values="waivedamount",
    aggfunc="sum",
    fill_value=0
)

# ==========================================
# 3–5. Lookup columns through "reference"
# ==========================================
lookup_cols = df[["reference", "fintype", "receiptdate", "remarks"]].drop_duplicates()
pivot_df = pivot_df.reset_index().merge(lookup_cols, on="reference", how="left").set_index("reference")

# ==========================================
# NEW STEP: Multi-File Lookup for Partner Loan ID
# ==========================================
print("Matching Partner Loan IDs across multiple lookup files...")

# Get a unique set of reference IDs/LANs present in your current waiver data
# This acts as a fast RAM filter to drop unneeded data instantly
active_references = set(pivot_df.index.astype(str).str.strip().unique())

# Find all CSV files inside the lookup folder
all_lookup_files = glob.glob(os.path.join(lookup_folder, "*.csv"))
lookup_chunks = []

if all_lookup_files:
    for file in all_lookup_files:
        print(f" Scanning lookup file: {os.path.basename(file)}...")
        try:
            # Only pull the target columns to keep RAM usage extremely low
            for chunk in pd.read_csv(file, dtype=str, usecols=["LAN", "Partner Loan ID"], chunksize=50000):
                # Standardize LAN strings and drop nulls to prevent mismatching
                chunk.dropna(subset=["LAN"], inplace=True)
                chunk["LAN"] = chunk["LAN"].astype(str).str.strip()

                # Keep only rows where the LAN matches a reference in your active waiver data
                filtered_chunk = chunk[chunk["LAN"].isin(active_references)]

                if not filtered_chunk.empty:
                    lookup_chunks.append(filtered_chunk)
        except Exception as e:
            print(f"  Skipping file {os.path.basename(file)} due to error: {e}")

    # Combine all found matches
    if lookup_chunks:
        master_lookup = pd.concat(lookup_chunks, ignore_index=True)
        master_lookup.drop_duplicates(subset=["LAN"], inplace=True)

        # Reset index to bring 'reference' out safely as a column for processing
        pivot_df = pivot_df.reset_index()

        # --- FIX: Explicitly match data types to string to avoid merge crashes ---
        pivot_df["reference"] = pivot_df["reference"].astype(str).str.strip()
        master_lookup["LAN"] = master_lookup["LAN"].astype(str).str.strip()

        # Merge the found Partner Loan IDs back into your main pivot table
        pivot_df = pivot_df.merge(
            master_lookup,
            left_on="reference",
            right_on="LAN",
            how="left"
        )

        # Clean up mapping columns and restore index
        pivot_df.drop(columns=["LAN"], errors="ignore", inplace=True)
        pivot_df.set_index("reference", inplace=True)
        print(" Successfully matched Partner Loan IDs.")
    else:
        print(" No matching Partner Loan IDs found across any files. Leaving column blank.")
        pivot_df["Partner Loan ID"] = pd.NA
else:
    print(f"Warning: No CSV files found in {lookup_folder}. Leaving column blank.")
    pivot_df["Partner Loan ID"] = pd.NA

# ==========================================
# 6. Create "KSF POS Waiver" column
# ==========================================
# Assuming 'PRI' and 'FUTPRI' are allocation types
if "PRI" in pivot_df.columns and "FUTPRI" in pivot_df.columns:
    pivot_df["KSF POS Waiver"] = pivot_df["PRI"] + pivot_df["FUTPRI"]
else:
    pivot_df["KSF POS Waiver"] = 0  # fallback if those columns don't exist
# B. NEW: Create "KSF Interest" column (FUTPFT + PFT)
if "FUTPFT" in pivot_df.columns and "PFT" in pivot_df.columns:
    pivot_df["KSF Interest"] = pivot_df["FUTPFT"] + pivot_df["PFT"]
else:
    pivot_df["KSF Interest"] = 0

# C. NEW: Create "KSF Charges" column (FUTPFT + PFT)
if "BOUNCE" in pivot_df.columns and "FEE" in pivot_df.columns:
    pivot_df["KSF Charges"] = pivot_df["BOUNCE"] + pivot_df["FEE"] + pivot_df["MANADV"] + pivot_df["ODC"]
else:
    pivot_df["KSF Charges"] = 0
# ==========================================
# 7. Save result to Excel
# ==========================================
os.makedirs(os.path.dirname(output_path), exist_ok=True)
pivot_df.to_excel(output_path)

print("\nWaiver MIS result saved successfully at:", output_path)