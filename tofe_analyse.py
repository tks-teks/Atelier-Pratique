import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path

# Mets ton fichier dans le même dossier que ce script
INPUT_FILE = "deofe_cameroun-1.xlsx"

OUT_DIR = Path("tofe_outputs")
OUT_DIR.mkdir(parents=True, exist_ok=True)

xl = pd.ExcelFile(INPUT_FILE)
print("Sheets:", xl.sheet_names)


df_raw = xl.parse(xl.sheet_names[0], skiprows=2)
print(df_raw.columns)

def normalize_col(c: str) -> str:
    c = str(c).strip()
    c = re.sub(r"\s+", " ", c)
    return c

df_raw.columns = [normalize_col(c) for c in df_raw.columns]
df = df_raw.copy()

year_col = None
for c in df.columns:
    if re.search(r"année|annee|year", c, re.IGNORECASE):
        year_col = c
        break

if year_col is None:
    first = df.columns[0]
    if pd.to_numeric(df[first], errors="coerce").dropna().between(1900, 2100).mean() > 0.6:
        year_col = first

if year_col is None:
    raise ValueError("Impossible d'identifier la colonne des années. Renomme-la en 'Année'.")

df = df.rename(columns={year_col: "Année"})
df["Année"] = pd.to_numeric(df["Année"], errors="coerce").astype("Int64")

def to_num(s):
    if pd.isna(s):
        return np.nan
    s = str(s).strip()
    s = s.replace("\u202f", "").replace("\xa0", "").replace(" ", "")
    s = s.replace(",", ".")
    s = re.sub(r"[^0-9\.\-]", "", s)
    return pd.to_numeric(s, errors="coerce")

for c in df.columns:
    if c != "Année":
        df[c] = df[c].apply(to_num)

df = df.dropna(subset=["Année"]).sort_values("Année").reset_index(drop=True)

print("\nColonnes détectées:", list(df.columns))
print(df.head())

def find_col(regex_list):
    candidates = []
    for c in df.columns:
        if c == "Année":
            continue
        score = 0
        for rgx in regex_list:
            if re.search(rgx, c, re.IGNORECASE):
                score += 1
        if score > 0:
            candidates.append((score, c))
    candidates.sort(reverse=True)
    return candidates[0][1] if candidates else None

col_recettes_tot = find_col([r"recettes?\s*tot", r"total\s*recettes", r"recettes\s+et\s+dons"])
col_petrole = find_col([r"p[ée]tro", r"hydrocarb", r"oil"])
col_non_petrole = find_col([r"non\s*p[ée]tro", r"hors\s*p[ée]tro", r"non\s*oil", r"recettes?\s*fiscales?\s*hors"])

print("\n[Auto-detection]")
print("Recettes totales:", col_recettes_tot)
print("Recettes pétrolières:", col_petrole)
print("Recettes non pétrolières:", col_non_petrole)

def add_growth(series: pd.Series):
    return pd.DataFrame({
        "valeur": series,
        "croissance_%": series.pct_change() * 100,
        "moyenne_mobile_3": series.rolling(3).mean(),
    })

kpi_tables = {}
if col_recettes_tot:
    kpi_tables["recettes_totales"] = add_growth(df.set_index("Année")[col_recettes_tot])
if col_petrole:
    kpi_tables["recettes_petrolieres"] = add_growth(df.set_index("Année")[col_petrole])
if col_non_petrole:
    kpi_tables["recettes_non_petrolieres"] = add_growth(df.set_index("Année")[col_non_petrole])
if col_recettes_tot and col_petrole:
    share = (df[col_petrole] / df[col_recettes_tot]) * 100
    kpi_tables["part_petrole_%"] = pd.DataFrame({"part_petrole_%": share.values}, index=df["Année"].values)

def save_line_plot(x, y, title, ylabel, filename):
    plt.figure()
    plt.plot(x, y, marker="o")
    plt.title(title)
    plt.xlabel("Année")
    plt.ylabel(ylabel)
    plt.grid(True, linestyle="--", linewidth=0.5)
    plt.tight_layout()
    plt.savefig(OUT_DIR / filename, dpi=200)
    plt.close()

if col_recettes_tot:
    save_line_plot(df["Année"], df[col_recettes_tot],
                   "TOFE Cameroun — Recettes totales",
                   "Milliards FCFA", "recettes_totales.png")
if col_petrole:
    save_line_plot(df["Année"], df[col_petrole],
                   "TOFE Cameroun — Recettes pétrolières",
                   "Milliards FCFA", "recettes_petrolieres.png")
if col_non_petrole:
    save_line_plot(df["Année"], df[col_non_petrole],
                   "TOFE Cameroun — Recettes non pétrolières",
                   "Milliards FCFA", "recettes_non_petrolieres.png")
if col_recettes_tot and col_petrole:
    save_line_plot(df["Année"], (df[col_petrole] / df[col_recettes_tot]) * 100,
                   "TOFE Cameroun — Part du pétrole dans les recettes",
                   "%", "part_petrole.png")

out_xlsx = OUT_DIR / "tofe_analyse_resume.xlsx"
with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="data_clean")
    for name, tab in kpi_tables.items():
        tab.to_excel(writer, sheet_name=name[:31])

print("\n✅ Terminé ! Sorties dans:", OUT_DIR.resolve())
print(" -", out_xlsx.resolve())
print(" - Graphiques:", [p.name for p in OUT_DIR.glob('*.png')])