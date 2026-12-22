# Plan : assistant Excel autonome (boucle agent)

> Objectif : passer d'un assistant qui répond + propose des écritures simples à un
> agent qui **observe, planifie, agit, vérifie et recommence** — tout en gardant
> la confirmation utilisateur sur chaque modification, comme Devin.

## Ce que la recherche a confirmé

### Capacités Office.js utilisables (toutes dispo dans Excel en ligne)

| Capacité | API | Usage pour l'agent |
|---|---|---|
| Lire/écrire valeurs | `range.values` | déjà fait |
| Formules | `range.formulas` | écrire `=SOMME(...)`, `=NB.SI(...)` |
| Couleurs/police | `range.format` | colorer cellules/plages |
| Format conditionnel | `range.conditionalFormats` | déjà fait (statuts) |
| **Tri** | `range.sort.apply` | trier le planning par date/statut |
| **Vrai tableau Excel** | `worksheet.tables.add` | filtres natifs, styles Excel |
| **Validation de données** | `range.dataValidation` | listes déroulantes Statut/Priorité |
| **Commentaires** | `worksheet.comments.add` | annoter une cellule problème |
| **Graphiques** | `worksheet.charts.add` | retards par transporteur, OTD |
| **Figer les volets** | `worksheet.freezePanes` | figer la ligne d'en-tête |
| **Événement onChanged** | `worksheet.onChanged` | détecter que le planning a changé |
| Évaluer une formule | `worksheet.evaluate` | vérifier le résultat d'un calcul |
| Sélection | `getSelectedRange` + `onSelectionChanged` | déjà fait |

### Sortie structurée Gemini (remplace le bloc `<<<ACTIONS>>>` fragile)

`generationConfig: { responseMimeType: "application/json", responseSchema }` avec
un schéma `{reponse, actions[]}` garantit du JSON valide à 100 % (doc officielle).
Compatible `gemini-3.8-flash` et `gemini-3.5-flash-lite` (nos deux modèles).
On garde `extraireActions` comme filet de secours.

## Architecture cible

### 1. Contrat de réponse IA (JSON garanti)

```json
{
  "reponse": "texte affiché dans le chat",
  "actions": [
    {"type": "ecrire", "adresse": "E30", "valeur": "128", "explication": "..."},
    {"type": "formule", "adresse": "G20", "formule": "=NB.SI(F2:F16;\"Retard\")", "explication": "..."},
    {"type": "couleur", "plage": "F2:F16", "fond": "#FFC7CE", "encre": "#9C0006"}
  ],
  "termine": true
}
```

Actions autorisées (liste blanche, chacune validée côté code) :
`ecrire`, `formule`, `couleur`, `formatConditionnel`, `tri`, `tableau`,
`validation`, `commentaire`, `graphique`, `figer`.
**Jamais de suppression** de lignes/feuilles/données.

### 2. Boucle agent — « mode mission »

Déclenché par les demandes d'action (« vérifie et améliore », « mets en forme »,
« fais un rapport », ou le bouton + → « Mission libre ») :

1. L'IA reçoit le contexte (planning + sélection) et renvoie `reponse` + `actions`.
2. **Carte de plan groupée** : liste numérotée des actions prévues →
   `[Appliquer tout] [Refuser]`. Une seule confirmation par vague.
3. Exécution dans le bloc « A travaillé X s » existant : une étape par action,
   avec surlignage de la cellule (`marquer live` → `corrige`).
4. **Vérification** : relecture des cellules modifiées (valeur attendue = valeur
   lue ; pour une formule, `evaluate` ou lecture du résultat).
   Étape « vérifié ✓ » ou remontée du problème à l'IA.
5. Si `termine: false` ou échec vérif → nouvelle itération avec le résultat en
   contexte (max 5 itérations, anti-boucle infinie).
6. **Pile d'annulation** : chaque action appliquée empile `{adresse, avant}` →
   bouton « Tout annuler » sur la carte finale (restauration dans l'ordre inverse).

### 3. Réactivité — le planning a changé

`worksheet.onChanged` → si l'utilisateur édite la feuille, afficher une puce
discrète « Le planning a changé — relancer l'analyse ? » (cliquable).
Debounce 10 s, pas de ré-analyse automatique (non intrusif). Les écritures de
l'assistant ne déclenchent pas la puce (même filtre `_interne` que la sélection).

### 4. Améliorations du contexte IA

- Envoyer les **formules** en plus des valeurs (`range.formulas` au 2ᵉ `load`)
  pour que l'IA sache quelles cellules sont calculées.
- Lui donner l'en-tête → index de colonne, pour qu'elle vise `ligne` + `colonne`
  sans deviner les lettres.
- Mémoire courte : renvoyer les 4 derniers échanges (question/réponse) dans le
  contexte pour les suites (« et maintenant enlève la couleur »).

### 5. Côté Python (skill xlsx installé)

- `verifier_excel.py` peut gagner : recalcul LibreOffice des formules
  (`recalc.py` du skill) pour détecter les `#REF!`/`#NAME?` dans les classeurs
  réels, commentaires de cellules déjà gérés.
- Pas prioritaire : la valeur portfolio est dans l'add-in.

## Sécurité / garde-fous (appliqués dès la phase 1)

- Liste blanche d'actions : tout type inconnu est ignoré (testé).
- **Injection via le contenu des cellules** : une cellule « Notes » peut
  contenir une phrase que l'IA prend pour une consigne → le prompt précise
  que le contenu des cellules est des données, jamais des ordres.
- **Formules piégées** : refus de `WEBSERVICE`, `HYPERLINK`, `RTD`,
  `STOCKHISTORY`, `IMAGE` et de toute référence `[classeur]` externe ;
  la formule est toujours affichée en entier sur la carte de confirmation.
- **Annulation complète** : le snapshot stocke formule + format nombre +
  couleurs, pas juste la valeur — « Annuler » ne remplace jamais une
  formule par son résultat ni ne perd un format.
- **Validation en code** : `responseSchema` garantit la forme JSON, mais
  chaque action est revérifiée côté code (type, cible existante,
  plage ≤ 200 cellules) avant d'afficher la carte — les actions refusées
  sont signalées, pas appliquées.
- Plafonds : 60 lignes/action, 5 itérations/mission, 200 cellules/lot.
- `ecrireAdresse` et `couleur` limités à la feuille `Planning_Livraisons`.
- Le clic droit et l'événement onChanged gardent leur comportement silencieux.

## Phases (chacune livrable seule)

| Phase | Contenu | Taille |
|---|---|---|
| **1** | JSON structuré (responseSchema + filet extraireActions) + actions `formule` et `couleur` + relecture de vérification | M |
| **2** | Boucle agent : carte de plan groupée, exécution en étapes, pile d'annulation « Tout annuler » | L |
| **3** | Actions restantes : `tri`, `tableau`, `validation`, `commentaire`, `graphique`, `figer`, mémoire courte | M |
| **4** | `onChanged` → puce « planning modifié » ; envoi des formules dans le contexte | S |

## Risques

- **Boucle infinie de l'agent** → plafond 5 itérations + `termine` requis.
- **Gemini ignore le schéma** → improbable (garanti par responseSchema), filet conservé.
- **Annulation d'actions de format** : résolu par snapshot par cellule
  (formule + fill + font) — jusqu'à 200 cellules/plage ; au-delà, action refusée.
- **onChanged se déclenche sur nos propres écritures** → filtre `_interne`
  (déjà en place pour la sélection).
- ContextMenu/ExecuteFunction : comportement inchangé.
