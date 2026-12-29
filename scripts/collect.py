"""Collecte nocturne des articles de saisie en sources ouvertes.

Trois canaux, tous gratuits et sans clé :
  1. Google News (flux RSS de recherche) : chaque requête de DimSeizureQueries.xlsx est lancée dans
     chaque édition de sa langue (DimGoogleEditions.xlsx). C'est le canal le plus productif.
  2. GDELT (API DOC 2.0) : requêtes du canal "gdelt" de DimSeizureQueries.xlsx, presse mondiale.
  3. Flux RSS / Atom des sources du registre (Source_Registry_v2.xlsx, méthode "rss") et de
     sources/news_feeds.yaml.

Chaque article est archivé une seule fois dans data/raw/articles.jsonl (identifiant = empreinte du
titre normalisé et du domaine). Le script n'interprète rien : l'extraction des cas est faite par
extract_rules.py, ce qui permet de rejouer les règles sur toute l'archive sans recollecter.

Usage :
  python scripts/collect.py                       # 3 derniers jours (nuit ordinaire)
  python scripts/collect.py --days 10             # rattrapage après une panne
  python scripts/collect.py --from 2026-08-01 --to 2026-12-31   # reprise d'historique, par mois
"""
import sys, re, json, html, time, hashlib, pathlib, argparse, datetime as dt, urllib.parse
import xml.etree.ElementTree as ET
import pandas as pd, requests, yaml

ROOT = pathlib.Path(__file__).resolve().parents[1]
SRC = ROOT / "sources"
RAW = ROOT / "data" / "raw" / "articles.jsonl"
UA = {"User-Agent": "Mozilla/5.0 (compatible; SeizureWatch/1.0; +https://cenwco.github.io/wco-seizure-watch/)"}
DELAY = 1.0                       # pause entre deux requêtes Google News (politesse, évite le code 429)


def norm_title(t):
    """Titre réduit à ses mots (minuscules, sans ponctuation) pour reconnaître les doublons."""
    t = html.unescape(t or "").lower()
    t = re.sub(r"\s+-\s+[^-]{2,40}$", "", t)          # suffixe " - Nom du média" ajouté par Google News
    return " ".join(re.findall(r"\w+", t))[:200]


def art_id(title, link):
    dom = urllib.parse.urlparse(link or "").netloc.lower().replace("www.", "")
    return hashlib.sha1((norm_title(title) + "|" + dom).encode()).hexdigest()[:16]


def to_date(s):
    from email.utils import parsedate_to_datetime
    for f in (parsedate_to_datetime, dt.datetime.fromisoformat):
        try:
            return f(str(s).replace("Z", "+00:00")).date().isoformat()
        except Exception:
            pass
    m = re.match(r"(\d{4})(\d{2})(\d{2})", str(s or ""))          # format GDELT 20261228T041500Z
    return f"{m[1]}-{m[2]}-{m[3]}" if m else None


def fetch(url, tries=3):
    for i in range(tries):
        try:
            r = requests.get(url, headers=UA, timeout=40)
            if r.status_code == 429:                       # trop de requêtes : on attend et on réessaie
                time.sleep(20 * (i + 1)); continue
            r.raise_for_status()
            return r.text
        except requests.RequestException:
            if i == tries - 1: raise
            time.sleep(3)


def parse_rss(xml_text):
    """Flux RSS 2.0 ou Atom -> liste de dicts (title, link, published, summary, source)."""
    items = []
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return items
    ns = {"atom": "http://www.w3.org/2005/Atom"}
    for it in root.iter("item"):
        g = lambda tag: (it.findtext(tag) or "").strip()
        src = it.find("source")
        items.append({"title": g("title"), "link": g("link"), "published": g("pubDate"),
                      "summary": g("description"), "source": (src.text or "").strip() if src is not None else "",
                      "source_url": src.get("url", "") if src is not None else ""})   # Google News : adresse du média
    for it in root.iter("{http://www.w3.org/2005/Atom}entry"):
        g = lambda tag: (it.findtext("atom:" + tag, namespaces=ns) or "").strip()
        link = it.find("atom:link", ns)
        items.append({"title": g("title"), "link": link.get("href") if link is not None else "", "published": g("updated") or g("published"),
                      "summary": g("summary") or g("content"), "source": ""})
    return items


def strip_html(s):
    return html.unescape(re.sub(r"<[^>]+>", " ", s or "")).strip()


# ---------------------------------------------------------------- canaux
def google_news(query, hl, gl, ceid, window):
    """window : "when:3d" (nuit ordinaire) ou "after:2026-08-01 before:2026-09-01" (historique)."""
    q = urllib.parse.quote(f"{query} {window}")
    return parse_rss(fetch(f"https://news.google.com/rss/search?q={q}&hl={hl}&gl={gl}&ceid={ceid}"))


def gdelt(query, lang, start=None, end=None, days=3):
    """API DOC 2.0 de GDELT : 250 articles au plus par requête, filtrés sur la langue de la requête."""
    langs = {"en": "english", "fr": "french", "es": "spanish", "pt": "portuguese", "de": "german", "ar": "arabic",
             "tr": "turkish", "ru": "russian", "zh": "chinese", "nl": "dutch", "it": "italian", "hi": "hindi"}
    q = f"{query} sourcelang:{langs.get(lang, 'english')}"
    p = {"query": q, "mode": "artlist", "format": "json", "maxrecords": 250, "sort": "datedesc"}
    if start and end:
        p["startdatetime"] = start.replace("-", "") + "000000"; p["enddatetime"] = end.replace("-", "") + "235959"
    else:
        p["timespan"] = f"{days}d"
    r = requests.get("https://api.gdeltproject.org/api/v2/doc/doc", params=p, headers=UA, timeout=60)
    r.raise_for_status()
    try:
        arts = r.json().get("articles", [])
    except ValueError:                                   # GDELT renvoie parfois du texte (quota, syntaxe)
        return []
    return [{"title": a.get("title", ""), "link": a.get("url", ""), "published": a.get("seendate", ""),
             "summary": "", "source": a.get("domain", ""), "lang": lang, "src_country": a.get("sourcecountry", "")} for a in arts]


# ---------------------------------------------------------------- programme de collecte
def load_jobs(window_gn, gd_range, days):
    """Liste de (canal, nom, fonction, langue)."""
    jobs = []
    Q = pd.read_excel(SRC / "DimSeizureQueries.xlsx", keep_default_na=False)
    E = pd.read_excel(SRC / "DimGoogleEditions.xlsx", keep_default_na=False)
    Q = Q[Q.get("Status", "active").astype(str).str.lower() != "inactive"] if "Status" in Q else Q
    gn = Q[Q["Channel"].str.startswith("google_news") | (Q["Channel"] == "topic_search")]
    for _, e in E.iterrows():
        for _, q in gn[gn["Lang"] == e["Lang"]].iterrows():
            jobs.append(("google_news", f"{e['Ceid']} | {q['Query']}",
                         lambda q=q, e=e: google_news(q["Query"], e["Hl"], e["Gl"], e["Ceid"], window_gn), e["Lang"]))
    for _, q in Q[Q["Channel"] == "gdelt"].iterrows():
        jobs.append(("gdelt", f"{q['Lang']} | {q['Query'][:60]}",
                     lambda q=q: gdelt(q["Query"], q["Lang"], *gd_range, days=days), q["Lang"]))
    R = pd.read_excel(SRC / "Source_Registry_v2.xlsx", keep_default_na=False)
    for _, r in R[(R["Collection method"].str.lower() == "rss") & (R["Status"].str.lower() != "inactive")].iterrows():
        jobs.append(("rss", r["Organization"] or r["Domain"], lambda r=r: parse_rss(fetch(r["Press url"])), r["Language"] or "en"))
    feeds = SRC / "news_feeds.yaml"
    if feeds.exists():
        for f in yaml.safe_load(open(feeds)).get("feeds", []):
            jobs.append(("rss", f["name"], lambda f=f: parse_rss(fetch(f["url"])), f.get("lang", "en")))
    return jobs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--days", type=int, default=3, help="profondeur en jours (nuit ordinaire)")
    ap.add_argument("--from", dest="start", help="début d'une reprise d'historique (AAAA-MM-JJ)")
    ap.add_argument("--to", dest="end", help="fin d'une reprise d'historique (AAAA-MM-JJ)")
    ap.add_argument("--max-requests", type=int, default=4000)
    ap.add_argument("--out", default=str(RAW))
    a = ap.parse_args()
    out = pathlib.Path(a.out); out.parent.mkdir(parents=True, exist_ok=True)

    # Archive existante : on ne réécrit jamais un article déjà vu
    seen = set()
    if out.exists():
        for line in open(out, encoding="utf-8"):
            try: seen.add(json.loads(line)["id"])
            except Exception: pass

    # Fenêtres : une seule (nuit ordinaire) ou une par mois (historique)
    if a.start and a.end:
        windows, d0, dend = [], dt.date.fromisoformat(a.start), dt.date.fromisoformat(a.end)
        while d0 <= dend:
            d1 = min(dend, (d0.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1))
            windows.append((f"after:{d0.isoformat()} before:{(d1 + dt.timedelta(days=1)).isoformat()}", (d0.isoformat(), d1.isoformat())))
            d0 = d1 + dt.timedelta(days=1)
    else:
        windows = [(f"when:{a.days}d", (None, None))]

    new, n_req, errors, per_channel = [], 0, [], {}
    for win_gn, gd_range in windows:
        for channel, name, run, lang in load_jobs(win_gn, gd_range, a.days):
            if n_req >= a.max_requests:
                break
            n_req += 1
            try:
                items = run()
            except Exception as e:
                errors.append(f"{channel}:{name}: {type(e).__name__}"); items = []
            if channel == "google_news":
                time.sleep(DELAY)
            for it in items:
                if not it.get("title") or not it.get("link"): continue
                i = art_id(it["title"], it["link"])
                if i in seen: continue
                seen.add(i)
                dom = urllib.parse.urlparse(it["link"]).netloc.lower().replace("www.", "")
                rec = {"id": i, "date": to_date(it.get("published")), "title": strip_html(it["title"])[:300],
                       "summary": strip_html(it.get("summary", ""))[:600], "link": it["link"], "domain": dom,
                       "source": it.get("source") or dom, "lang": it.get("lang") or lang, "channel": channel,
                       "source_domain": urllib.parse.urlparse(it.get("source_url", "")).netloc.lower().replace("www.", ""),
                       "query": name, "collected": dt.date.today().isoformat()}
                new.append(rec); per_channel[channel] = per_channel.get(channel, 0) + 1
    with open(out, "a", encoding="utf-8") as f:
        for rec in new:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    print(f"{len(new)} new articles archived ({per_channel}) after {n_req} requests; archive now {len(seen)} articles; "
          f"{len(errors)} sources failed" + (": " + "; ".join(errors[:15]) if errors else ""))


if __name__ == "__main__":
    main()
