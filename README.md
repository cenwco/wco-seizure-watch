# WCO Seizure Watch

Site public de veille des saisies en sources ouvertes, lié depuis la plateforme Enforcement e-CENcomm.
Mis à jour chaque jour par une action GitHub, sans intervention humaine et sans API payante.

## Arborescence

| Dossier | Contenu |
|---|---|
| `site/` | Le site publié (GitHub Pages). `index.html` est généré par `scripts/build_site.py` ; ne pas l'éditer à la main. |
| `site/data/` | Fichiers de données servis au navigateur (un fichier par trimestre quand l'historique sera chargé). |
| `sources/` | Registre des sources : `sources.yaml` (lu par le collecteur), `sources.csv` (relecture Excel), fichiers bruts d'origine. |
| `scripts/` | Chaîne quotidienne : collecte, extraction par règles, construction du site. |
| `data/raw/` | Articles collectés (non versionnés, voir `.gitignore`). |
| `data/processed/` | Événements extraits, un fichier daté par passage. |
| `docs/` | Documents de projet (proposition pilote, notes de méthode). |
| `.github/workflows/` | `daily.yml` : exécution quotidienne de la chaîne et publication. |

## Chaîne quotidienne

0. `scripts/collect_news.py` lit `sources/DimNewsQueries.xlsx` (requêtes Google News) et `sources/news_feeds.yaml` (flux institutionnels), classe chaque article (type, nature de la source, score e-commerce) et écrit `data/processed/news_latest.json` (30 jours) et `news_archive.jsonl` (historique). `sources/curated.yaml` porte les éléments "À la une" choisis à la main.
1. `scripts/collect.py` lit `sources/sources.yaml`, télécharge les pages presse et flux, écrit les articles nouveaux dans `data/raw/`.
2. `scripts/extract_rules.py` applique les lexiques (Seizure Watch) à chaque article et écrit `data/processed/events_<date>.json`.
3. `scripts/build_site.py <events.json> site/index.html` reconstruit la page.
4. GitHub Pages publie le contenu de `site/`.

## Règles

- Les données sont des articles de presse et communiqués publics : bandeau « not official WCO data » obligatoire.
- Aucune donnée CEN n'entre dans ce dépôt.
- Citer les cas comme « open-source news article ».
- Adapté de l'outil Seizure Watch de G. Retief (github.com/glretief-ux/Seizure-watch-), avec son accord.

## Lancer en local

```bash
python3 scripts/build_site.py data/processed/events_seizure_watch_2026-11-25.json site/index.html
open site/index.html
```
