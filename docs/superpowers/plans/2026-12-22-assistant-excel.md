# Assistant Planning (complément Excel) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: superpowers:executing-plans (native — subagents not allowed in this session). Steps use `- [ ]`.

**Goal:** Volet « Assistant Planning » dans Excel en ligne qui analyse `Planning_Livraisons`, corrige les fautes sûres en direct et propose le reste en cartes ; mode démo hors d'Excel.

**Architecture:** Fichiers statiques dans `docs/addin/` servis par GitHub Pages. `regles.js` (pur, testé avec node) ; deux adaptateurs de classeur avec la même interface (Office.js / démo) ; `app.js` pilote l'UI ; `ia.js` optionnel (Gemini).

**Tech Stack:** HTML/CSS/JS modules ES sans build, Office.js CDN `https://appsforoffice.microsoft.com/lib/1/hosted/office.js`, `node --test`, Playwright MCP.

**Spec:** `docs/superpowers/specs/2026-12-22-assistant-excel-design.md`

## Global Constraints
- Aucune dépendance npm ; aucun secret dans le code (clé Gemini saisie par l'utilisateur, `localStorage`).
- Textes du volet en français simple, sans jargon ; visuel = `docs/maquettes/assistant-excel.png`.
- Statuts : `Planifié, En cours, Retard, Livré, Litige` ; priorités : `Normale, Haute, Critique` ; colonnes obligatoires : `ID_Expédition, Client, Transporteur, Date_Heure_Prévue, Statut, Priorité`.
- Rien d'important modifié sans clic : auto seulement casse/espaces/statut-priorité normalisés/date texte → date.

## Review Focus
- Feuille `Planning_Livraisons` absente ou colonnes manquantes → message clair dans le volet, aucune écriture (test Task 1 `analyser` + Task 3 démo).
- Dates Excel = nombres série (ex. 46013.5) → doivent être lues comme dates, pas signalées « illisibles » (test Task 1).
- Lignes vides au milieu / en fin de plage → ignorées (test Task 1).
- Clé IA absente ou invalide / réseau coupé → réponse guidée + message « IA indisponible », jamais de plantage (Task 4).
- Double-clic rapide sur un bouton de carte → action exécutée une fois (carte désactivée au premier clic, Task 3).

---

### Task 1: Règles métier JS

**Files:** Create `docs/addin/regles.js`, `tests/regles.test.mjs`

**Interfaces — Produces (exports):**
- `excelVersDate(n: number) -> Date` / `dateVersExcel(d: Date) -> number` (série Excel, heure locale)
- `normaliserChoix(v, choix: string[]) -> string|null`
- `parserDate(v) -> Date|null` (formats `JJ/MM/AAAA HH:MM`, `JJ/MM/AAAA HHhMM`, `JJ/MM/AAAA`, nombre série)
- `analyser(entetes: string[], lignes: any[][], maintenant: Date, horizonH = 2) -> { erreur?: string, corrections: Correction[], problemes: Probleme[], kpi }`
  - `Correction = {ligne, col, avant, apres, raison}` (ligne = n° de ligne Excel, 1re donnée = 2 ; col = nom de colonne ; date → `apres` en série Excel)
  - `Probleme = {type: 'RETARD'|'H2'|'LITIGE'|'DOUBLON'|'VIDE'|'EMAIL'|'VALEUR'|'DATE', ligne, col, id, info}` ; triés RETARD, LITIGE, H2 puis saisie
  - `kpi = {total, livrees, retards, litiges, otd (null si 0 échue), parTransporteur: {nom: n}}` — même définition que `regles_metier.calculer_kpi`
- `prochainId(ids: string[]) -> string` (EXP-2026-015 max → EXP-2026-016)
- `messageClient(liv: object) -> string` (mail d'excuse prêt à copier : client, ID, transporteur, heure prévue)

- [ ] Tests (`node --test tests/`) : `normaliserChoix('livre')==='Livré'` ; `parserDate('22/12/2026 14h30')` = 22/12 14:30 ; `parserDate(46013.5)` non null ; `analyser` sur 5 lignes (ligne vide, ` Auchan `, `en cours` → corrections ; doublon ; email faux ; retard ; H2 à +1h) ; en-têtes sans `Statut` → `erreur` non vide et 0 correction ; `prochainId` ; `kpi.otd` = 50 pour 1 livrée + 1 retard.
- [ ] Vérifier FAIL, implémenter, vérifier PASS, commit.

### Task 2: Adaptateurs de classeur

**Files:** Create `docs/addin/classeur-excel.js`, `docs/addin/classeur-demo.js`

**Interface commune (classe) :**
- `async lire() -> {entetes: string[], lignes: any[][]} | null` (null si feuille absente)
- `async ecrire(ligne, col, valeur, formatDate=false)`
- `async marquer(ligne, col, etat: 'live'|'erreur'|'corrige'|null)` (violet `#7B3FC4` / rouge `#FF9999` / bordure verte `#107C41` / effacer)
- `async selectionner(ligne, col)`
- Excel : `Excel.run`, feuille `Planning_Livraisons`, `getUsedRange().load('values')`, `format.fill.color`, `numberFormat [['dd/mm/yyyy hh:mm']]`, `range.select()`.
- Démo : données = 16 lignes de la maquette (dont doublon EXP-2026-002 l.11/14, `en cours` l.11) avec heures relatives à maintenant ; rend une grille HTML `#feuille` (en-têtes navy, couleurs de statut de la maquette) et la met à jour.

- [ ] Vérifié via Task 3 (Playwright) ; commit.

### Task 3: Volet (UI + déroulé guidé)

**Files:** Create `docs/addin/taskpane.html`, `docs/addin/style.css`, `docs/addin/app.js`

- `Office.onReady(info)` : `info.host === Office.HostType.Excel` → `ClasseurExcel`, sinon `ClasseurDemo` + `body.demo` (grille à gauche, volet 384 px à droite).
- Déroulé « Analyser » (au chargement + bouton ↻) : lire → `analyser` → message résumé (« J'ai lu N livraisons. K points attendent ta décision. ») → pour chaque correction : `marquer live` 400 ms, `ecrire`, `marquer corrige`, étape cochée avec lien cellule (clic = `selectionner`) → cartes problèmes.
- Cartes : RETARD/LITIGE (rouge) boutons `Préparer le message` (affiche `messageClient` + bouton Copier), `Voir la ligne`, `Plus tard` ; DOUBLON (violet) choix radio `Renuméroter la ligne N` (conseillé, `prochainId`), `Laisser et marquer à vérifier`, `Autre chose…` (focus composer) + `Valider` ; VIDE/EMAIL/VALEUR/DATE : `marquer erreur` + `Voir la ligne`. H2 : carte info. Bouton cliqué → carte désactivée.
- Composer + puces `Transporteur le moins ponctuel ?`, `Résumé du jour` : réponses guidées depuis `kpi` ; sinon question libre → Task 4 ou « Active l'IA dans les réglages (⚙) ».
- Erreur `analyser` / feuille absente : message clair, aucune écriture.

- [ ] Playwright sur `http://127.0.0.1:8765/addin/taskpane.html` (mode démo) : capture ; vérifier 2 corrections live, cartes, clic `Renuméroter` → ligne 14 = EXP-2026-017… (prochainId), clic double → une seule action. Commit.

### Task 4: IA optionnelle (Gemini)

**Files:** Create `docs/addin/ia.js` ; Modify `app.js` (réglages ⚙ : clé, modèle défaut `gemini-flash-latest`, avertissement données envoyées à Google)

- `async demander(question, contexte, cle, modele) -> string` : POST `https://generativelanguage.googleapis.com/v1beta/models/{modele}:generateContent`, en-tête `x-goog-api-key`, `systemInstruction` = rôle assistant d'exploitation transport, réponses courtes en français ; contexte = kpi + problèmes + lignes en CSV (≤ 200 lignes).
- Erreur HTTP/réseau → throw `Error` lisible ; `app.js` affiche « IA indisponible : … » + réponse guidée.
- [ ] Test manuel démo sans clé (message d'activation) et clé fausse (message d'erreur). Commit.

### Task 5: Manifeste, icônes, publication, doc

**Files:** Create `docs/addin/manifest.xml`, `docs/addin/icones/icone-{16,32,64,80}.png` (Pillow, camion blanc sur navy), `docs/.nojekyll` ; Modify `README.md`

- Manifeste « add-in only » XML : `Hosts Workbook`, `SourceLocation https://s100-welm.github.io/delivery-planning-alerts/addin/taskpane.html`, `ReadWriteDocument`, bouton ruban Accueil « Assistant Planning » (ShowTaskpane).
- Push + activer Pages (`gh api -X POST repos/S100-welm/delivery-planning-alerts/pages -f source[branch]=main -f source[path]=/docs`) ; vérifier `curl -I` 200 sur taskpane.html et icônes.
- README : section « Assistant dans Excel en ligne » (installer le manifeste, lien démo) + capture démo.
- [ ] Melvin : Upload My Add-in → `docs/addin/manifest.xml` → capture.
