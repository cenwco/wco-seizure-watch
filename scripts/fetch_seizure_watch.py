"""Reprise provisoire des données publiques de Seizure Watch, converties au format d'événements du site.

Deux fichiers publics du dépôt de G. Retief sont lus :
- docs/events.csv : un événement (une saisie dédoublonnée) par ligne, avec la catégorie et le produit principal ;
- data/seizure_watch.db : la base SQLite des articles, seule à porter le sous-type des drogues de synthèse
  (Captagon, Fentanyl, MDMA...) que le CSV ne reprend pas.

Les drogues sont ensuite reclassées selon la nomenclature CEN (feuille DrugsData du modèle de chargement
nCEN/CEN : catégorie et niveau 1), d'après la table de correspondance sources/DimSeizureWatchDrugs.xlsx.
Sera remplacé par collect.py + extract_rules.py quand le collecteur maison sera en place."""
import sys, re, io, json, sqlite3, tempfile, pathlib
import pandas as pd, requests

RAW = "https://raw.githubusercontent.com/glretief-ux/Seizure-watch-/main/"
ROOT = pathlib.Path(__file__).resolve().parents[1]
MAPPING = ROOT / "sources" / "DimSeizureWatchDrugs.xlsx"

# Sources officielles reconnues au nom de domaine du média : douanes, police, parquet, organisations internationales
OFFICIAL = re.compile(r"customs|douane|aduana|police|polizei|policia|gendarmerie|\.gov|\.gob\.|revenue|hmrc|cbp\.|afp\.gov|guardia|carabinieri|finanz|zoll|interpol|europol|unodc|olaf", re.I)
SIGNALS = ROOT / "sources" / "DimEcommerceSignals.xlsx"


def s(v):
    return None if pd.isna(v) else str(v)


# Sous-types de drogues de synthèse, repris du lexique de Seizure Watch, pour relire le titre
# quand la base ne porte pas le sous-type. L'ordre est l'ordre de priorité en cas de doublon.
def rx(*parts):
    return re.compile("|".join(parts), re.I)

SUBTYPES = [
    ("Captagon", rx(r"captagon", r"fenetylline", "كبتاجون", "كابتاجون", "كبتاغون", "كابتاغون", "kaptagon", "каптагон")),
    ("Fentanyl", rx(r"fentanyl", r"fentanil", "فنتانيل", "фентанил", "芬太尼")),
    ("Nitazenes", rx(r"nitazene", r"isotonitazene", r"metonitazene")),
    ("N-methylephedrone (mephedrone)", rx(r"n-?methylephedrone", r"mephedrone", r"\b4-?mmc\b", r"\bmcat\b", r"meow\s+meow", "мефедрон")),
    ("Cathinones", rx(r"cathinone", r"methylone", r"\bmdpv\b", r"alpha-?pvp", r"flakka", r"bath\s+salts", r"\b3-?mmc\b", "卡西酮")),
    ("Synthetic cannabinoids", rx(r"synthetic\s+cannabinoid", r"\bspice\b", r"\bk2\b", r"mdmb", r"cannabinoides?\s+sint[eé]ticos?", "спайс")),
    ("MDMA/ecstasy", rx(r"\bmdma\b", r"ecstasy", r"[eé]xtasis", r"ekstazi", "اكستاسي", "экстази", "摇头丸", r"\bmolly\b", r"\bxtc\b")),
    ("Amphetamine", rx(r"(?<!meth)amphetamine", r"anfetamina", r"amfetamin", "امفيتامين", "أمفيتامين", r"(?<!мет)амфетамин", r"(?<!methyl)\bspeed\b")),
    ("Ketamine", rx(r"ketamine", r"ketamin", "кетамин", "كيتامين", "氯胺酮")),
    ("Tramadol", rx(r"tramadol", "ترامادول", "трамадол", "曲马多")),
    ("Pregabalin", rx(r"pregabalin", r"lyrica")),
    ("Oxycodone", rx(r"oxycodone", r"oxycontin")),
    ("LSD", rx(r"\blsd\b", r"\bacid tabs?\b")),
    ("Synthetic opioids", rx(r"synthetic\s+opioid", r"\bnps\b", r"psychoactive", r"new psychoactive")),
]

def subtype_from_text(txt):
    for name, pat in SUBTYPES:
        if pat.search(txt):
            return name
    return None


def load_subtypes():
    """Sous-type majoritaire par événement, lu dans la base SQLite publique (environ 60 Mo)."""
    r = requests.get(RAW + "data/seizure_watch.db", timeout=180)
    r.raise_for_status()
    tmp = tempfile.NamedTemporaryFile(suffix=".db", delete=False)
    tmp.write(r.content); tmp.close()
    con = sqlite3.connect(tmp.name)
    a = pd.read_sql("select event_id, drug_type, concealment_detail from articles where relevant=1 and event_id is not null", con)
    con.close()
    sub = a.dropna(subset=["drug_type"]).groupby("event_id")["drug_type"].agg(lambda x: x.mode().iloc[0]).to_dict()
    detail = a.dropna(subset=["concealment_detail"]).groupby("event_id")["concealment_detail"].agg(lambda x: "; ".join(set(x))).to_dict()
    return sub, detail


def load_signals():
    """Signaux e-commerce (feuille DimEcommerceSignals) : un motif par signal, un point chacun.
    Le score d'un cas est le nombre de signaux distincts trouvés, plafonné à 3 ; les raisons sont gardées
    pour être affichées et relues (validation hebdomadaire)."""
    d = pd.read_excel(SIGNALS, keep_default_na=False)
    return [(r["Signal"], re.compile(r["Pattern"], re.I), int(r["Points"])) for _, r in d.iterrows()]


PARCEL_WORDS = re.compile(r"parcel|mail|post|colis|paquet|package|encomienda|correo", re.I)

def ecommerce_score(txt, transport, detail, signals):
    """Score 0 à 3 et liste des signaux. Le codage Post/express du moteur ne vaut que si le détail de
    dissimulation nomme un colis ou le courrier : le mot "courier" seul désigne souvent une mule, pas la
    poste. Ce signal et le signal postal dans le texte comptent pour un seul (même information)."""
    found = set()
    for name, pat, pts in signals:
        if name == "coded_postal":
            if pat.search(transport or "") and PARCEL_WORDS.search(detail or ""):
                found.add("postal_express")
        elif pat.search(txt):
            found.add(name)
    return min(3, len(found)), sorted(found)


def load_mapping():
    """Table de correspondance (SW_drug, SW_subtype) -> catégorie CEN, niveau 1 CEN, libellé affiché."""
    m = pd.read_excel(MAPPING, sheet_name="Mapping", keep_default_na=False)
    c = pd.read_excel(MAPPING, sheet_name="CEN_categories", keep_default_na=False)
    # La catégorie CEN "Psy drugs" s'affiche sous son nom complet "Psychotropic substances"
    cat_label = dict(zip(c["CEN_category"], c["Label_EN"]))
    out = {}
    for _, r in m.iterrows():
        cen_cat = r["CEN_category"] or None
        out[(r["SW_drug"], r["SW_subtype"])] = (cat_label.get(cen_cat, cen_cat), r["CEN_level1"] or None, r["Label_EN"] or None)
    return out


def classify(drug, sub, mapping):
    """Catégorie CEN, niveau 1 CEN et libellé : le couple exact d'abord, puis la drogue seule."""
    return mapping.get((drug or "", sub or "")) or mapping.get((drug or "", "")) or (None, None, drug)


def main(out):
    d = pd.read_csv(io.StringIO(requests.get(RAW + "docs/events.csv", timeout=60).text))
    d = d[d["Date"].notna()]
    subtypes, details = load_subtypes()
    mapping = load_mapping()
    signals = load_signals()
    rows, n_sub, n_ecom = [], 0, {0: 0, 1: 0, 2: 0, 3: 0}
    for _, r in d.iterrows():
        txt = " ".join(str(x) for x in [r["Headline"], r["Headline (English)"], r["Modus operandi"], r["Concealment"], r["Transport type"]] if pd.notna(x))
        out_ = s(r["Outlets"]) or ""
        cat, dtype = s(r["Category"]), s(r["Drug type"])
        score, reasons = ecommerce_score(txt, s(r["Transport type"]), details.get(r["Event ID"]), signals)
        n_ecom[score] += 1
        row = {"d": r["Date"], "c": s(r["Seizure country"]), "co": cat, "c1": dtype,
               "cv": s(r["Transport type"]), "cc": s(r["Concealment"]),
               "q": None if pd.isna(r["Total quantity (kg)"]) else float(r["Total quantity (kg)"]), "u": "kg",
               # e : cas e-commerce (score 2 ou plus) ; es : score 0 à 3 ; er : signaux trouvés
               "e": 1 if score >= 2 else 0, "es": score, "er": reasons or None, "o": s(r["Origin"]), "de": s(r["Destination"]),
               "url": s(r["Link"]), "src": out_.split(",")[0] if out_ else None,
               "st": "customs" if OFFICIAL.search(out_) else "media",
               "mo": (s(r["Headline (English)"]) or s(r["Headline"]) or "")[:160]}
        if cat == "Drug":
            # Drogues : catégorie CEN en c1, niveau 1 CEN en c2, libellé Seizure Watch détaillé en c3
            # Sous-type : la base d'abord, sinon le titre et le résumé relus avec le lexique
            sub = subtypes.get(r["Event ID"]) or (subtype_from_text(txt) if dtype == "NSA" else None)
            if sub: n_sub += 1
            cen_cat, cen_l1, label = classify(dtype, sub, mapping)
            row["c1"] = cen_cat or label        # faute de catégorie CEN, le libellé reste lisible
            row["c2"] = cen_l1
            row["c3"] = label
        rows.append({k: v for k, v in row.items() if v not in (None, "", 0) or k == "e"})
    json.dump(rows, open(out, "w"), ensure_ascii=False, separators=(",", ":"))
    print(f"{len(rows)} events written to {out}; synthetic-drug subtype found for {n_sub} events")
    print("e-commerce score distribution:", n_ecom)


if __name__ == "__main__":
    main(sys.argv[1])
