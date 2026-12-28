"""Construit translations.json pour le site à partir du glossaire WCO_Dashboard_Translations_Template.xlsx
et d'une feuille de correspondance Seizure Watch (catégories, produits, transports, dissimulations).
Sortie : {"map": {valeur Seizure Watch: clé CEN}, "lbl": {libellé EN: [FR, ES]}}"""
import sys, json, pathlib, pandas as pd

GLOSSARY = sys.argv[1]
SW_SHEET = sys.argv[2]          # DimSeizureWatch.xlsx (feuille à coller dans le glossaire)
OUT = sys.argv[3]

x = pd.ExcelFile(GLOSSARY)
lbl = {}

def add(en, fr, es):
    en, fr, es = str(en).strip(), str(fr).strip(), str(es).strip()
    if en and en != "nan":
        lbl[en] = [fr or en, es or en]

# Dimensions CEN : EN -> FR / ES
for sh in ["DimCommodity", "DimItrCommodityL1", "DimCommodityL1", "DimConveyance", "DimConcealment",
           "DimLocationType", "DimDetection", "DimDirection", "DimUnit"]:
    if sh in x.sheet_names:
        d = pd.read_excel(x, sh, keep_default_na=False)
        for _, r in d.iterrows():
            add(r["EN"], r["FR"], r["ES"])

# Pays : Name_EN -> Name_FR / Name_ES
c = pd.read_excel(x, "DimCountry", keep_default_na=False)
for _, r in c.iterrows():
    add(r["Name_EN"], r["Name_FR"], r["Name_ES"])

# Feuille Seizure Watch : valeur SW -> clé CEN (optionnelle) + libellés
sw = pd.read_excel(SW_SHEET, keep_default_na=False)
mapping = {}
for _, r in sw.iterrows():
    key, cen = str(r["Key"]).strip(), str(r["CEN_Key"]).strip()
    if cen:
        mapping[key] = cen            # la valeur SW est remplacée par la clé CEN dans les données
    if str(r["EN"]).strip():
        add(r["EN"], r["FR"], r["ES"])  # sinon elle garde son libellé propre, traduit ici

# Classification CEN des drogues appliquée aux données Seizure Watch : libellés des catégories et des produits
drugs = pathlib.Path(SW_SHEET).parent / "DimSeizureWatchDrugs.xlsx"
if drugs.exists():
    for _, r in pd.read_excel(drugs, sheet_name="CEN_categories", keep_default_na=False).iterrows():
        add(r["Label_EN"], r["Label_FR"], r["Label_ES"])
    for _, r in pd.read_excel(drugs, sheet_name="Mapping", keep_default_na=False).iterrows():
        add(r["Label_EN"], r["Label_FR"], r["Label_ES"])

# Libellés de marchandise produits par les règles d'extraction (DimCommodityKeywords.xlsx)
keywords = pathlib.Path(SW_SHEET).parent / "DimCommodityKeywords.xlsx"
if keywords.exists():
    for _, r in pd.read_excel(keywords, keep_default_na=False).iterrows():
        add(r["Label"], r.get("Label FR", ""), r.get("Label ES", ""))

# Signaux e-commerce : nom technique du signal -> raison affichée (EN), et sa traduction
sig = {}
signals = pathlib.Path(SW_SHEET).parent / "DimEcommerceSignals.xlsx"
if signals.exists():
    for _, r in pd.read_excel(signals, keep_default_na=False).iterrows():
        key = "postal_express" if r["Signal"] == "coded_postal" else r["Signal"]
        if key not in sig:
            sig[key] = r["Reason_EN"]
            add(r["Reason_EN"], r["Reason_FR"], r["Reason_ES"])

json.dump({"map": mapping, "lbl": lbl, "sig": sig}, open(OUT, "w"), ensure_ascii=False)
print(f"{len(mapping)} mapped values, {len(lbl)} labels -> {OUT}")
