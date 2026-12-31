"""Turn EXIOBASE 3 (2022, product-by-product) into the numbers the Excel model needs.

Run:  python exiobase_multipliers.py [path to IOT_2022_pxp.zip]

Data: EXIOBASE 3.10.1, https://zenodo.org/records/18937492
Output:
  exiobase_results.json   10-sector world table + multipliers for the products we buy
  sector_mapping.csv      which of the 200 products went into which of the 10 sectors
"""
import csv
import io
import json
import os
import sys
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd

ZIP = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("EXIOBASE_ZIP", str(Path("data") / "IOT_2022_pxp.zip"))
HERE = Path(__file__).resolve().parent

# 10 sectors, listed explicitly by product position (0-199) so the mapping can be audited.
# The products we actually buy keep their own sector, so aggregation does not distort them.
SECTORS = {
    "Computers": [118],
    "Paper products": [61],
    "Other goods (pens)": [124],
    "Retail trade": [154],
    "Business, IT and R&D services": [*range(168, 172)],
    "Agriculture and mining": [*range(0, 19), *range(31, 42)],
    "Energy supply": [*range(19, 31), *range(63, 85), *range(90, 95), *range(127, 148)],
    "Other industry and construction": [*range(42, 61), 62, *range(85, 90), *range(95, 118),
                                        *range(119, 124), 125, 126, 149, 150],
    "Transport": [*range(156, 163)],
    "Other services and waste": [148, *range(151, 154), 155, *range(163, 168), *range(172, 200)],
}
PRODUCTS = {  # products we look at in full detail
    "computers": "Office machinery and computers (30)",
    "paper": "Paper and paper products",
    "other_goods": "Furniture; other manufactured goods n.e.c. (36)",
    "retail": "Retail  trade services, except of motor vehicles and motorcycles; repair services of personal and household goods (52)",
    "business": "Other business services (74)",
}
EU27 = "AT BE BG CY CZ DE DK EE ES FI FR GR HR HU IE IT LT LU LV MT NL PL PT RO SE SI SK".split()
GWP = {"CO2": 1, "CH4": 29.8, "N2O": 273, "SF6": 25200, "NF3": 17400, "HFC": 1, "PFC": 1}  # IPCC AR6, 100 years

z = zipfile.ZipFile(ZIP)
x_table = pd.read_csv(z.open("x.txt"), sep="\t")
regions = x_table["region"].to_numpy()
products = x_table["sector"].to_numpy()
x = x_table["indout"].to_numpy(float)
n = len(x)
n_products = n // len(set(regions))
names = list(products[:n_products])
assert n == 9800 and n_products == 200

owner = {}
for sector, idx in SECTORS.items():
    for i in idx:
        assert i not in owner, f"product {i} mapped twice"
        owner[i] = sector
assert len(owner) == 200, sorted(set(range(200)) - set(owner))
with open(HERE / "sector_mapping.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["product", "sector"])
    for i, name in enumerate(names):
        w.writerow([name, owner[i]])

print("reading emissions...")
air = pd.read_csv(z.open("air_emissions/F.txt"), sep="\t", header=[0, 1], index_col=0)
assert list(air.columns.get_level_values(1)) == list(products)
air = air.fillna(0)  # the last column (zero output) has blanks

# DATA ERROR in the source file: US public administration is given 94 Gt CO2e of HFC and
# 15 Gt of SF6, about twice the whole world's greenhouse emissions. Both cells are removed.
BAD = ("US", "Public administration and defence services; compulsory social security services (75)")
for gas_row in ("HFC - air", "SF6 - air"):
    gt = air.loc[gas_row, BAD] * (25200 if gas_row.startswith("SF6") else 1) / 1e12
    assert gt > 10, "expected anomaly not found: check the data version"
    print(f"  removing anomaly: {gas_row}, {BAD[0]} public administration, {gt:.0f} Gt CO2e")
    air.loc[gas_row, BAD] = 0
ghg = np.zeros(n)
used = []
for stressor in air.index:
    gas = stressor.split(" - ")[0]
    if gas in GWP and "biogenic" not in stressor:  # "CO2_bio" etc. do not match and are left out
        ghg += GWP[gas] * air.loc[stressor].to_numpy(float)
        used.append(stressor)
print(f"  {len(used)} greenhouse gas rows, world total {ghg.sum() / 1e12:.1f} Gt CO2e")
assert 35 < ghg.sum() / 1e12 < 65, "world total is not plausible"

print("reading transactions (about a minute)...")
Z = np.empty((n, n))
pos = 0
for chunk in pd.read_csv(z.open("Z.txt"), sep="\t", header=None, skiprows=3, chunksize=700):
    assert chunk.iloc[0, 1] == products[pos]
    Z[pos:pos + len(chunk)] = chunk.iloc[:, 2:].to_numpy(float)
    pos += len(chunk)
assert pos == n

# 10-sector world table
sector_names = list(SECTORS)
G = np.zeros((len(sector_names), n))
for k in range(n):
    G[sector_names.index(owner[k % 200]), k] = 1
Z9 = G @ Z @ G.T
x9 = G @ x
e9 = G @ ghg

print("solving the full 9800 x 9800 model...")
safe = np.where(x > 0, x, 1.0)
r = np.where(x > 0, ghg / safe, 0.0)  # kg CO2e per M EUR, direct
A = Z / safe
A[:, x <= 0] = 0
del Z
M = -A.T
del A
M[np.diag_indices(n)] += 1
m = np.linalg.solve(M, r)  # kg CO2e per M EUR, whole supply chain
del M


def weighted(product, keep):
    mask = (products == product) & keep
    return float((m[mask] * x[mask]).sum() / x[mask].sum() / 1e6)  # kg per EUR


areas = {
    "World": np.ones(n, bool),
    "China": regions == "CN",
    "EU-27": np.isin(regions, EU27),
    "Italy": regions == "IT",
}
detail = {key: {area: weighted(name, keep) for area, keep in areas.items()} for key, name in PRODUCTS.items()}

m9 = np.linalg.solve((np.eye(len(x9)) - Z9 / x9).T, e9 / x9) / 1e6
print("\nkg CO2e per EUR, 10-sector world table")
for s, v in zip(sector_names, m9):
    print(f"  {s:40s} {v:.3f}")
print("\nkg CO2e per EUR, full detail")
for key, v in detail.items():
    print(f"  {key:12s}", "  ".join(f"{a} {b:.3f}" for a, b in v.items()))

json.dump({
    "source": "EXIOBASE 3.10.1, IOT 2022 product-by-product, https://zenodo.org/records/18937492",
    "gwp": "IPCC AR6 GWP100, biogenic CO2 excluded",
    "correction": "Removed implausible HFC (94 Gt) and SF6 (15 Gt) entries for US public administration",
    "world_total_gt": float(ghg.sum() / 1e12),
    "sectors": sector_names,
    "Z_meur": Z9.tolist(),
    "x_meur": x9.tolist(),
    "emissions_kt": (e9 / 1e6).tolist(),
    "multipliers_by_area": detail,
}, open(HERE / "exiobase_results.json", "w", encoding="utf-8"), indent=1)
print("\nsaved exiobase_results.json and sector_mapping.csv")
