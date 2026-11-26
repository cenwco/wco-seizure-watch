"""Reprise provisoire : lit le fichier public events.csv de Seizure Watch et le convertit
au format d'événements du site. Sera remplacé par collect.py + extract_rules.py."""
import sys, re, json, pandas as pd, requests, io

URL = "https://raw.githubusercontent.com/glretief-ux/Seizure-watch-/main/docs/events.csv"
OFFICIAL = re.compile(r"customs|douane|aduana|police|polizei|policia|gendarmerie|\.gov|\.gob\.|revenue|hmrc|cbp\.|afp\.gov|guardia|carabinieri|finanz|zoll|interpol|europol|unodc|olaf", re.I)
# Règle e-commerce de l'ITR, approchée par mots-clés dans le texte de l'article
ECOM = re.compile(r"\b(parcel|postal|post office|mail|courier|express|package|colis|paquete|encomienda|paquet|e-?commerce|online)\b", re.I)

def s(v):
    return None if pd.isna(v) else str(v)

def main(out):
    d = pd.read_csv(io.StringIO(requests.get(URL, timeout=60).text))
    d = d[d["Date"].notna()]
    rows = []
    for _, r in d.iterrows():
        txt = " ".join(str(x) for x in [r["Headline"], r["Headline (English)"], r["Modus operandi"], r["Concealment"], r["Transport type"]] if pd.notna(x))
        out_ = s(r["Outlets"]) or ""
        row = {"d": r["Date"], "c": s(r["Seizure country"]), "co": s(r["Category"]), "c1": s(r["Drug type"]),
               "cv": s(r["Transport type"]), "cc": s(r["Concealment"]),
               "q": None if pd.isna(r["Total quantity (kg)"]) else float(r["Total quantity (kg)"]), "u": "kg",
               "e": 1 if ECOM.search(txt) else 0, "o": s(r["Origin"]), "de": s(r["Destination"]),
               "url": s(r["Link"]), "src": out_.split(",")[0] if out_ else None,
               "st": "customs" if OFFICIAL.search(out_) else "media",
               "mo": (s(r["Headline (English)"]) or s(r["Headline"]) or "")[:160]}
        rows.append({k: v for k, v in row.items() if v not in (None, "", 0) or k == "e"})
    json.dump(rows, open(out, "w"), ensure_ascii=False, separators=(",", ":"))
    print(f"{len(rows)} events written to {out}")

if __name__ == "__main__":
    main(sys.argv[1])
