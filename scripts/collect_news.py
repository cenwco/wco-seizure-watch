"""Collecte quotidienne des actualités e-commerce (articles qui ne sont pas forcément des saisies :
rapports, réglementation, opérations, tendances) à partir de deux types de sources :
- les requêtes Google News (flux RSS, sans clé) listées dans sources/DimNewsQueries.xlsx ;
- les flux RSS institutionnels listés dans sources/news_feeds.yaml.

Chaque article reçoit un score e-commerce (même feuille de signaux que les saisies, appliquée au titre
et au chapeau), un type (feuille DimNewsTypes, première règle qui correspond), une nature de source
(officielle, internationale, média) et un identifiant de dédoublonnage par titre normalisé.
Les articles des 30 derniers jours sont écrits dans data/processed/news_latest.json ; l'historique est
accumulé dans data/processed/news_archive.jsonl (une ligne par article, jamais réécrit).

Aucune dépendance au-delà de requests, pandas et pyyaml : l'analyse RSS se fait avec la bibliothèque
standard, pour que l'action GitHub reste légère."""
import sys, re, json, html, pathlib, unicodedata, datetime as dt, urllib.parse
import xml.etree.ElementTree as ET
import pandas as pd, requests, yaml

ROOT = pathlib.Path(__file__).resolve().parents[1]
SIGNALS = ROOT / "sources" / "DimEcommerceSignals.xlsx"
QUERIES = ROOT / "sources" / "DimNewsQueries.xlsx"
TYPES = ROOT / "sources" / "DimNewsTypes.xlsx"
FEEDS = ROOT / "sources" / "news_feeds.yaml"
ARCHIVE = ROOT / "data" / "processed" / "news_archive.jsonl"
UA = {"User-Agent": "Mozilla/5.0 (compatible; WCO-SeizureWatch/0.5; +https://cenwco.github.io/wco-seizure-watch/)"}
WINDOW_DAYS = 30

OFFICIAL = re.compile(r"customs|douane|aduana|police|polizei|policia|gendarmerie|\.gov|\.gob\.|revenue|hmrc|cbp\.|abf\.gov|guardia|carabinieri|finanz|zoll|border", re.I)
INTERNATIONAL = re.compile(r"wcoomd|europol|interpol|unodc|euipo|oecd|ocde|upu\.int|europa\.eu|wto\.org|iccwbo|fatf", re.I)


def norm(s):
    """Clé de dédoublonnage : minuscules, sans accents, sans ponctuation, 12 premiers mots."""
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().lower()
    return " ".join(re.sub(r"[^a-z0-9 ]+", " ", s).split()[:12])


def parse_rss(xml_text):
    """Un flux RSS 2.0 ou Atom -> liste de dicts (title, link, published, summary, source)."""
    items = []
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return items
    ns = {"atom": "http://www.w3.org/2005/Atom"}
    for it in root.iter("item"):                                    # RSS 2.0
        g = lambda tag: (it.findtext(tag) or "").strip()
        src = it.find("source")
        items.append({"title": g("title"), "link": g("link"), "published": g("pubDate"),
                      "summary": g("description"), "source": (src.text or "").strip() if src is not None else ""})
    for it in root.iter("{http://www.w3.org/2005/Atom}entry"):     # Atom
        g = lambda tag: (it.findtext("atom:" + tag, namespaces=ns) or "").strip()
        link = it.find("atom:link", ns)
        items.append({"title": g("title"), "link": link.get("href") if link is not None else "", "published": g("updated") or g("published"),
                      "summary": g("summary") or g("content"), "source": ""})
    return items


def to_date(s):
    """Date de publication en ISO (AAAA-MM-JJ), quel que soit le format du flux."""
    from email.utils import parsedate_to_datetime
    for f in (parsedate_to_datetime, dt.datetime.fromisoformat):
        try:
            return f(s.replace("Z", "+00:00")).date().isoformat()
        except Exception:
            pass
    return None


def strip_html(s):
    return html.unescape(re.sub(r"<[^>]+>", " ", s or "")).strip()


def fetch(url):
    r = requests.get(url, headers=UA, timeout=40)
    r.raise_for_status()
    return r.text


def google_news(query, gl, ceid):
    """Flux RSS de Google News pour une requête, limité aux 7 derniers jours."""
    q = urllib.parse.quote(f"{query} when:7d")
    hl = ceid.split(":")[1]
    return parse_rss(fetch(f"https://news.google.com/rss/search?q={q}&hl={hl}&gl={gl}&ceid={ceid}"))


def load_rules():
    sig = [(r["Signal"], re.compile(r["Pattern"], re.I)) for _, r in pd.read_excel(SIGNALS, keep_default_na=False).iterrows() if r["Signal"] != "coded_postal"]
    typ = [(r["Type"], re.compile(r["Pattern"], re.I)) for _, r in pd.read_excel(TYPES, keep_default_na=False).iterrows()]
    return sig, typ


def classify(a, sig, typ):
    txt = f"{a['title']} {a['summary']}"
    found = sorted({name for name, pat in sig if pat.search(txt)})
    kind = next((t for t, pat in typ if pat.search(txt)), "Trend")
    dom = urllib.parse.urlparse(a["link"]).netloc.lower()
    src_txt = f"{a['source']} {dom}"
    nature = "international" if INTERNATIONAL.search(src_txt) else "official" if OFFICIAL.search(src_txt) else "media"
    return found, kind, nature


def main(out):
    sig, typ = load_rules()
    seen, articles, errors = {}, [], []
    jobs = []
    for _, r in pd.read_excel(QUERIES, keep_default_na=False).iterrows():
        jobs.append(("query", f"{r['Lang']}:{r['Angle']}", lambda r=r: google_news(r["Query"], r["GL"], r["CEID"]), r["Lang"]))
    for f in yaml.safe_load(open(FEEDS))["feeds"]:
        jobs.append(("feed", f["name"], lambda f=f: parse_rss(fetch(f["url"])), f.get("lang", "en")))
    for kind, name, run, lang in jobs:
        try:
            items = run()
        except Exception as e:                                       # un flux en panne n'arrête pas la nuit
            errors.append(f"{name}: {type(e).__name__}")
            continue
        for a in items:
            a["summary"] = strip_html(a["summary"])[:300]
            key = norm(a["title"])
            if not a["title"] or not key:
                continue
            d = to_date(a["published"])
            if key in seen:                                          # même fait repris ailleurs : on compte la reprise
                seen[key]["n"] += 1
                continue
            found, k, nature = classify(a, sig, typ)
            if kind == "feed" and not found:                         # un flux institutionnel parle de tout : on ne garde que l'e-commerce
                continue
            rec = {"d": d, "t": a["title"], "u": a["link"], "s": a["source"] or name, "sm": a["summary"],
                   "k": k, "n": 1, "lang": lang, "nat": nature, "es": min(3, len(found)), "er": found or None, "via": name}
            seen[key] = rec
            articles.append(rec)
    # fenêtre glissante de 30 jours, du plus récent au plus ancien
    cutoff = (dt.date.today() - dt.timedelta(days=WINDOW_DAYS)).isoformat()
    recent = sorted([a for a in articles if a["d"] and a["d"] >= cutoff], key=lambda a: a["d"], reverse=True)
    for a in recent:
        a["er"] = a["er"] or None
    json.dump([{k: v for k, v in a.items() if v not in (None, "")} for a in recent], open(out, "w"), ensure_ascii=False, separators=(",", ":"))
    # archive : ajout des articles jamais vus (clé = URL)
    ARCHIVE.parent.mkdir(parents=True, exist_ok=True)
    known = set()
    if ARCHIVE.exists():
        known = {json.loads(l)["u"] for l in open(ARCHIVE) if l.strip()}
    with open(ARCHIVE, "a") as f:
        for a in recent:
            if a["u"] not in known:
                f.write(json.dumps(a, ensure_ascii=False) + "\n")
    print(f"{len(recent)} articles in the last {WINDOW_DAYS} days -> {out}; {len(errors)} sources failed" + (": " + ", ".join(errors) if errors else ""))


if __name__ == "__main__":
    main(sys.argv[1])
