"""
Generates a deliberately MESSY raw Pune housing-listings dataset.

IMPORTANT: this is SIMULATED data. Locality price levels are calibrated to
approximate Pune market ranges (Rs/sqft), but individual rows are random.
To use real data, drop a Kaggle/99acres export into data/raw/ and adapt
scripts/02_clean_data.py (column names are mapped at the top of that file).
"""
import numpy as np, pandas as pd
from pathlib import Path

rng = np.random.default_rng(2026)
OUT = Path(__file__).resolve().parent.parent / "data" / "raw" / "pune_housing_raw.csv"

# locality: (approx base price per sqft in Rs, popularity weight)
LOC = {
 "Koregaon Park": (17500, 2), "Kalyani Nagar": (13200, 3), "Model Colony": (14000, 1.5),
 "Aundh": (11800, 4), "Kothrud": (11200, 5), "Baner": (10800, 7), "Pashan": (10000, 3),
 "Viman Nagar": (10400, 4), "Magarpatta": (9900, 3), "Bavdhan": (9500, 3),
 "Balewadi": (9600, 5), "Kharadi": (8900, 7), "Mundhwa": (8700, 3),
 "Pimple Nilakh": (8400, 2.5), "Wakad": (8100, 8), "Pimple Saudagar": (7900, 4),
 "Sinhgad Road": (7500, 4), "Hinjewadi": (7300, 9), "Hadapsar": (7000, 6),
 "Kondhwa": (6800, 3.5), "Undri": (6300, 3), "Ravet": (6200, 4), "Narhe": (6000, 2.5),
 "Moshi": (5400, 3), "Wagholi": (5200, 6),
}
ALIASES = {  # messy spellings seen in raw listings
 "Hinjewadi": ["Hinjawadi", "Hinjewadi Phase 1", "hinjewadi"],
 "Pimple Saudagar": ["Pimple-Saudagar", "pimple saudagar"],
 "Kharadi": ["kharadi ", "Kharadi "], "Wakad": ["WAKAD", "wakad "],
 "Baner": ["baner", "Baner "], "Koregaon Park": ["Koregaon-Park", "koregaon park"],
 "Kothrud": ["kothrud", "Kothrud "], "Viman Nagar": ["Viman-Nagar", "viman nagar"],
 "Hadapsar": ["hadapsar ", "HADAPSAR"], "Kalyani Nagar": ["Kalyani-Nagar"],
}
names = list(LOC); w = np.array([LOC[n][1] for n in names]); w = w / w.sum()

N = 5900
loc = rng.choice(names, N, p=w)
ptype = rng.choice(["Apartment", "Builder Floor", "Villa", "Penthouse"], N, p=[.78, .10, .07, .05])
bhk = np.empty(N, int)
for i, t in enumerate(ptype):
    if t in ("Villa", "Penthouse"): bhk[i] = rng.choice([3, 4], p=[.55, .45])
    else: bhk[i] = rng.choice([1, 2, 3, 4], p=[.18, .43, .30, .09])
AREA = {1: (380, 650), 2: (650, 1100), 3: (1050, 1650), 4: (1650, 2900)}
area = np.array([rng.integers(*AREA[b]) for b in bhk]) // 5 * 5
area = np.where(ptype == "Villa", (area * 1.3).astype(int) // 5 * 5, area)
poss = rng.choice(["Ready to Move", "Under Construction"], N, p=[.55, .45])

bhk_f = {1: 1.05, 2: 1.0, 3: .99, 4: 1.06}
type_f = {"Apartment": 1.0, "Builder Floor": .95, "Villa": 1.05, "Penthouse": 1.25}
ppsf = np.array([LOC[l][0] * bhk_f[b] * type_f[t] * (0.93 if p == "Under Construction" else 1.0)
                 for l, b, t, p in zip(loc, bhk, ptype, poss)])
ppsf *= rng.lognormal(0, 0.11, N)
price_lakh = area * ppsf / 1e5

df = pd.DataFrame({"listing_id": [f"PN{100000+i}" for i in range(N)], "locality": loc,
                   "property_type": ptype, "bhk": bhk, "area": area, "price": price_lakh, "possession": poss})

# ---- make it messy ----
def fmt_price(v):
    if v >= 100:
        return rng.choice([f"{v/100:.2f} Cr", f"{v/100:.2f} Crore", f"{v:.1f} Lac"])
    return rng.choice([f"{v:.1f} Lac", f"{v:.1f} Lakh", f"{v:.0f} L"])
def fmt_area(a):
    return rng.choice([f"{a:,} sqft", f"{a} Sq.ft", f"{a}", f"{a} sq ft", f"{a:,}"])
def fmt_bhk(b):
    return rng.choice([f"{b} BHK", f"{b}BHK", f"{b} bhk"], p=[.7, .2, .1])
def fmt_loc(l):
    if l in ALIASES and rng.random() < .22: return rng.choice(ALIASES[l])
    return l
def fmt_type(t):
    if t == "Apartment": return rng.choice(["Apartment", "apartment", "Flat"], p=[.8, .1, .1])
    return t
def fmt_poss(p):
    if p == "Ready to Move": return rng.choice(["Ready to Move", "ready to move", "RTM"], p=[.85, .1, .05])
    return rng.choice(["Under Construction", "Under-Construction", "UC"], p=[.85, .1, .05])

raw = pd.DataFrame({"listing_id": df.listing_id,
    "locality": [fmt_loc(x) for x in df.locality], "property_type": [fmt_type(x) for x in df.property_type],
    "bhk": [fmt_bhk(x) for x in df.bhk], "area": [fmt_area(x) for x in df.area],
    "price": [fmt_price(x) for x in df.price], "possession": [fmt_poss(x) for x in df.possession]})
raw = raw.astype(object)

def blank(col, frac):
    idx = rng.choice(N, int(N * frac), replace=False); raw.loc[idx, col] = np.nan
blank("price", .012); blank("area", .018); blank("possession", .010); blank("locality", .004)

# outliers / typos
for i in rng.choice(N, 12, replace=False): raw.loc[i, "area"] = rng.choice(["12", "45 sqft", "98000"])
for i in rng.choice(N, 8, replace=False): raw.loc[i, "price"] = rng.choice(["0.5 Lac", "950 Cr"])

# exact duplicate listings
dups = raw.sample(230, random_state=1)
raw = pd.concat([raw, dups]).sample(frac=1, random_state=3).reset_index(drop=True)
OUT.parent.mkdir(parents=True, exist_ok=True)
raw.to_csv(OUT, index=False)
print("raw rows:", len(raw), "->", OUT)
