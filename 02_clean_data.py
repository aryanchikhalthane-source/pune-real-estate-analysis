"""Cleans data/raw/pune_housing_raw.csv -> data/cleaned/pune_housing_cleaned.csv and writes a cleaning log."""
import re, json, numpy as np, pandas as pd
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
raw = pd.read_csv(ROOT / "data/raw/pune_housing_raw.csv", dtype=str)
log = {"raw_rows": len(raw)}

# 1. duplicates
before = len(raw); raw = raw.drop_duplicates(subset="listing_id"); log["duplicates_removed"] = before - len(raw)

# 2. locality: trim, title-case, unify spellings
ALIAS = {"Hinjawadi": "Hinjewadi", "Hinjewadi Phase 1": "Hinjewadi", "Pimple-Saudagar": "Pimple Saudagar",
         "Koregaon-Park": "Koregaon Park", "Viman-Nagar": "Viman Nagar", "Kalyani-Nagar": "Kalyani Nagar"}
loc = raw["locality"].str.strip().str.title().replace(ALIAS)
log["locality_values_standardised"] = int((raw["locality"].fillna("") != loc.fillna("")).sum())
raw["Locality"] = loc

# 3. property type / possession / BHK
raw["Property_Type"] = raw["property_type"].str.strip().str.title().replace({"Flat": "Apartment"})
pm = {"ready to move": "Ready to Move", "rtm": "Ready to Move", "under construction": "Under Construction",
      "under-construction": "Under Construction", "uc": "Under Construction"}
raw["Possession"] = raw["possession"].str.strip().str.lower().map(pm).fillna("Not Specified")
log["possession_missing_labelled_not_specified"] = int((raw["Possession"] == "Not Specified").sum())
raw["BHK"] = raw["bhk"].str.extract(r"(\d)", expand=False).astype(int)
raw["BHK_Label"] = raw["BHK"].astype(str) + " BHK"

# 4. area -> numeric sqft
raw["Area_sqft"] = pd.to_numeric(raw["area"].str.replace(r"[^\d.]", "", regex=True), errors="coerce")

# 5. price -> Rs Lakh (handles Cr / Crore / Lac / Lakh / L)
def to_lakh(s):
    if pd.isna(s): return np.nan
    m = re.match(r"\s*([\d.,]+)\s*([A-Za-z]*)", s)
    if not m: return np.nan
    v = float(m.group(1).replace(",", "")); u = m.group(2).lower()
    return v * 100 if u.startswith("cr") else v
raw["Price_Lakh"] = raw["price"].map(to_lakh)

# 6. missing values: price / area / locality cannot be imputed honestly -> drop
miss = raw[["Price_Lakh", "Area_sqft", "Locality"]].isna().any(axis=1)
log["rows_dropped_missing_price_area_or_locality"] = int(miss.sum()); raw = raw[~miss]

# 7. derived column + outlier rule
raw["Price_per_sqft"] = (raw["Price_Lakh"] * 1e5 / raw["Area_sqft"]).round(0)
bad = (raw["Area_sqft"] < 250) | (raw["Area_sqft"] > 6000) | (raw["Price_per_sqft"] < 2500) | (raw["Price_per_sqft"] > 35000)
log["outliers_removed"] = int(bad.sum()); raw = raw[~bad]

# 8. bands
ag = pd.cut(raw["Area_sqft"], [0, 600, 900, 1200, 1600, 2200, 1e9],
            labels=["Below 600", "600-900", "900-1200", "1200-1600", "1600-2200", "Above 2200"], right=False)
bb = pd.cut(raw["Price_Lakh"], [0, 50, 75, 100, 150, 250, 1e9],
            labels=["Under 50L", "50L-75L", "75L-1Cr", "1Cr-1.5Cr", "1.5Cr-2.5Cr", "Above 2.5Cr"], right=False)
raw["Area_Group"], raw["Budget_Band"] = ag.astype(str), bb.astype(str)

out = raw[["listing_id", "Locality", "Property_Type", "BHK_Label", "BHK", "Area_sqft", "Price_Lakh",
           "Price_per_sqft", "Possession", "Area_Group", "Budget_Band"]].rename(columns={"listing_id": "Listing_ID"})
out["Area_sqft"] = out["Area_sqft"].astype(int); out["Price_Lakh"] = out["Price_Lakh"].round(2)
out = out.sort_values("Listing_ID").reset_index(drop=True)
log["clean_rows"] = len(out)
(ROOT / "data/cleaned").mkdir(exist_ok=True)
out.to_csv(ROOT / "data/cleaned/pune_housing_cleaned.csv", index=False)
json.dump(log, open(ROOT / "data/cleaned/cleaning_log.json", "w"), indent=2)
print(json.dumps(log, indent=2))
