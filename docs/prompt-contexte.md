# Contexte complet du projet — Assistant Planning de livraisons

> Document à copier-coller dans une IA pour lui donner une vue globale.
> Mis à jour le 22/12/2026.

## 1. Qui et pourquoi

Projet de portfolio de **Melvin**, élève en Bac Pro OTM (Organisation de
Transport de Marchandises), débutant en code, visant un BTS SIO SLAM ou GTLA.
But : montrer aux recruteurs un vrai outil métier, pas un exercice.

Le métier : un exploitant transport suit un planning de livraisons dans Excel.
Il doit repérer les retards, les litiges, prévenir les clients. Le projet
automatise tout ça.

Dépôt : https://github.com/S100-welm/delivery-planning-alerts
Démo en ligne : https://s100-welm.github.io/delivery-planning-alerts/addin/taskpane.html

## 2. Les deux moitiés du projet

### A. Le robot Python (`src/`)

Script qui tourne en local et surveille un fichier Excel de planning :

- `regles_metier.py` — règles métier : alerte préventive H-2 (livraison dans
  moins de 2 h), alerte RETARD (heure prévue dépassée, statut non livré),
  litige, KPI de ponctualité OTD (On-Time Delivery).
- `main.py` — orchestrateur du scan, écrit `Historique_Logs`, anti-spam
  persisté dans `logs/{fichier}_alertes_envoyees.txt`.
- `verifier_excel.py` — nettoie un classeur réel : corrige les fautes de saisie
  (espaces, « livre » → « Livré », dates tapées en texte), marque en rouge +
  commentaire ce qui demande un humain (ID en double, champ vide, email faux),
  sauvegarde avant d'écrire, enlève les marques obsolètes au passage suivant.
- `notifications.py` — alertes bureau (plyer) + mobile (ntfy.sh, publish JSON
  pour supporter les accents).
- `generer_modele.py` — génère le classeur de démo : 15 livraisons fictives,
  4 onglets, listes déroulantes, formatage conditionnel.
- `interface.py` — fenêtre Tkinter (KPI, tableau coloré, graphiques, boutons).
- `Lancer_Planning.bat` — lance la fenêtre sans terminal.

Structure du classeur attendu : feuille `Planning_Livraisons` avec colonnes
`ID_Expédition, Client, Transporteur, Adresse_Livraison, Date_Heure_Prévue,
Statut, Priorité, Email_Contact, Notes`. Statuts : Planifié, En cours, Retard,
Livré, Litige. Priorités : Normale, Haute, Critique.

### B. L'assistant dans Excel en ligne (`docs/addin/`)

Complément Office (task pane) chargé via `manifest.xml`, hébergé sur GitHub
Pages. Design sombre inspiré de l'interface de Devin :

- `regles.js` — port JS des règles métier (même logique que Python).
- `classeur-excel.js` — accès au vrai classeur via Office.js.
- `classeur-demo.js` — faux classeur pour le mode démo navigateur (un recruteur
  clique sur le lien et voit tout fonctionner sans compte Microsoft).
- `app.js` — analyse en direct (corrections visibles cellule par cellule),
  cartes de décision, cartes de confirmation, file d'attente des questions,
  menu « + » et commandes `/`, sélection jointe à l'IA, clic droit
  « Envoyer à l'assistant », écriture avec retour en arrière.
- `ia.js` — questions libres via l'API Gemini (clé de l'utilisateur en
  localStorage, jamais dans le code), retry sur 503, modèle de secours.

## 3. Principes de conception (à respecter dans toute évolution)

- **Non intrusif** : l'assistant corrige seul uniquement les fautes sûres ;
  tout le reste passe par une carte de confirmation (Appliquer / Refuser).
- **Traçable** : chaque écriture est annulable (on stocke l'ancienne valeur).
- **Devin-like** : blocs « A travaillé X s » repliables, étapes en direct,
  cartes de décision, file d'attente, menus + et /, étiquette de contexte.
- **Français simple** : pas de jargon, destiné à un exploitant pas à un dev.
- **Gratuit** : GitHub Pages, Gemini clé gratuite, ntfy gratuit.
- **La démo doit marcher sans Excel** (classeur simulé) : c'est la vitrine
  du portfolio.

## 4. État actuel (ce qui existe et marche)

- Analyse en direct : corrections de saisie visibles, cartes Retard/Litige/
  Doublon/H-2 triées par urgence, « Marquer en retard », « Préparer le
  message client » (mailto + copie), renumérotation des doublons.
- Mise en forme : formatage conditionnel des statuts + « Critique » en gras
  rouge + ajustement des colonnes, proposé en carte.
- IA : file d'attente séquentielle, `thinkingLevel: LOW` pour la vitesse,
  modèle `gemini-3.8-flash` + secours `gemini-3.5-flash-lite`.
- IA agentique v1 : elle peut proposer `<<<ACTIONS>>> [{"type":"ecrire",…}]`
  → carte de confirmation → écriture → Annuler restaure.
- Sélection : étiquette `F2:F16 · 15 cellules` dans le composer, jointe au
  contexte IA ; clic droit « Envoyer à l'assistant » (ExecuteFunction,
  runtime partagé, localStorage).
- Filet déterministe : demande d'écriture + sélection → carte « Écrire dans
  X » pré-remplie, marche même sans clé IA.
- Thème clair/sombre (suit l'OS, persiste en localStorage).
- Tests : `tests/regles.test.mjs` (8) + `tests/ia.test.mjs` (6) + tests Python
  — `node --test tests/*.test.mjs` et `pytest tests/`.

## 5. Le chantier : assistant autonome (plan détaillé dans
`docs/superpowers/plans/2026-12-22-assistant-autonome.md`)

Passer de « répond + propose » à « observe → planifie → agit → vérifie →
recommence » :

- **Phase 1 — fiabilité + outils de base** : sortie JSON garantie par
  `responseSchema` ({reponse, actions[]}) ; actions `formule` et `couleur` ;
  relecture de vérification après chaque écriture.
- **Phase 2 — boucle agent** : demandes d'action → carte de plan groupée
  (1 confirmation par vague) → exécution en étapes visibles → vérification →
  itérer (max 5) → « Tout annuler ».
- **Phase 3 — actions étendues** : `tri`, `tableau` (vrai tableau Excel),
  `validation` (listes déroulantes), `commentaire`, `graphique`, `figer` ;
  mémoire des derniers échanges.
- **Phase 4 — réactivité** : `worksheet.onChanged` → puce « le planning a
  changé » ; envoyer les formules dans le contexte.

Actions **jamais** autorisées : supprimer des lignes/feuilles/données.
Écraser une formule existante exige une confirmation explicite.

## 6. Contraintes techniques à connaître

- Excel en ligne avec compte Microsoft **personnel** (sideload du manifeste).
- Le clic droit personnalisé utilise `ContextMenu` + `ExecuteFunction` +
  runtime partagé (`SharedRuntime` 1.1) — manifeste validé par
  `office-addin-manifest`.
- Pas de serveur : tout est statique sur GitHub Pages ; le scan automatique
  et les notifications restent du côté Python.
- L'API IA est appelée en `fetch` direct (pas de SDK), clé dans
  `localStorage["assistant.cle"]`.
- `.env` (topic ntfy) est local, gitignoré ; les `.xlsx` de `data/` sont
  gitignorés sauf le classeur de démo versionné.
