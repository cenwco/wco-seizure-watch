# Seizure Watch

Veille publique des saisies et de l'actualité de la lutte contre la fraude e-commerce, construite
uniquement à partir de sources ouvertes (salles de presse officielles, organisations internationales,
médias). Site : https://cenwco.github.io/wco-seizure-watch/

## Chaîne de traitement (chaque nuit, GitHub Actions)

1. `scripts/collect.py` : collecte des articles. Trois canaux gratuits et sans clé : Google News
   (requêtes de `sources/DimSeizureQueries.xlsx` dans chaque édition de `sources/DimGoogleEditions.xlsx`),
   GDELT, flux RSS des sources du registre `sources/Source_Registry_v2.xlsx`. Archive : `data/raw/articles.jsonl`.
2. `scripts/extract_rules.py` : extraction par règles (filtre « saisie », marchandise CEN via
   `sources/DimCommodityKeywords.xlsx`, pays, transport, quantité, score e-commerce via
   `sources/DimEcommerceSignals.xlsx`, regroupement des doublons). Résultat : `data/processed/events_latest.json`.
3. `scripts/collect_news.py` : actualités e-commerce (`sources/DimNewsQueries.xlsx`, `sources/news_feeds.yaml`).
4. `scripts/build_site.py` : site statique trilingue (`site/index.html`), traductions `site/data/translations.json`
   produites par `scripts/make_translations.py` à partir de `sources/WCO_Dashboard_Translations_Template.xlsx`.
5. GitHub Pages publie le contenu de `site/`.

Reprise d'historique : onglet Actions, « Run workflow », champs from / to (fenêtres mensuelles).

## Règles

- Les données sont des articles de presse et communiqués publics : bandeau « not official statistics » obligatoire.
- Aucune donnée CEN n'entre dans ce dépôt.
- Citer les cas comme « open source news article ».
- Toute règle d'extraction est lisible dans un fichier Excel du dossier `sources/` (colonne Status).

## Lancer en local

```bash
python3 scripts/collect.py --days 3
python3 scripts/extract_rules.py data/raw/articles.jsonl data/processed/events_latest.json
python3 scripts/build_site.py data/processed/events_latest.json site/index.html data/processed/news_latest.json sources/curated.yaml
open site/index.html
```
