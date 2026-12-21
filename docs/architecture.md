# Architecture

## Flux de données

```
planning_livraisons.xlsx (saisi par l'exploitant)
        │  pandas (lecture)
        ▼
   src/main.py ──► regles_metier.py   détection H-2 / RETARD / LITIGE + KPI
        │
        ├──► notifications.py        bureau (plyer) + mobile (ntfy.sh)
        │
        └──► excel_io.py (openpyxl)  Historique_Logs + statuts + Dashboard
        ▲
   Planificateur Windows / cron — relance toutes les 15 min
```

## Anti-spam (idempotence)

Chaque alerte envoyée est journalisée dans `Historique_Logs` avec une clé
`ID_Expédition|TYPE|AAAA-MM-JJ`. Avant d'envoyer, `main.py` vérifie que la
clé n'existe pas déjà avec `Statut_Envoi = OK` : une alerte part au maximum
une fois par jour, par livraison et par type. En cas d'échec réseau, la clé
n'est pas marquée OK et l'alerte retentera au scan suivant.

## Séparation des responsabilités

| Fichier | Rôle | Touche au métier transport ? |
|---|---|---|
| `regles_metier.py` | H-2, retard, litige, OTD | oui — c'est le seul |
| `excel_io.py` | lecture/écriture du classeur | non |
| `notifications.py` | canaux d'envoi | non |
| `main.py` | orchestration | non |
| `generer_modele.py` | création du classeur démo | données fictives |

## Sécurité

- Aucun identifiant dans le code : `NTFY_TOPIC` vit dans `.env` (ignoré par Git).
- `.env.example` documente les variables sans contenir de vraie valeur.
- Le classeur Excel n'est pas versionné (données, pas code).
