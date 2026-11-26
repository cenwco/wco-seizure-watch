"""Collecte quotidienne des sources du registre (à écrire).
Reprend la logique de 02b_collect_web.py de veille-saisies : pour chaque source de sources.yaml,
détection d'un flux RSS, sinon lecture de la page presse ; un article = un fichier JSON dans data/raw,
identifié par l'empreinte de son URL pour ne jamais le relire."""
