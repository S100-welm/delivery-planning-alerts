# Planning de livraisons — alertes intelligentes & notifications multi-plateformes

Système automatisé de surveillance d'un planning d'exploitation transport :
détection des retards (préventive H-2 et curative), suivi des litiges, calcul
des KPI (OTD), et notifications instantanées sur bureau et mobile — le tout
piloté par un simple fichier Excel.

> Projet portfolio réalisé dans le cadre du **Bac Pro OTM** (Organisation de
> Transport de Marchandises), en visant une poursuite en **BTS SIO SLAM** ou
> **BTS GTLA** : il relie le métier de l'exploitation transport au développement
> d'outils numériques.

![Assistant Planning dans Excel : corrections en direct et cartes de décision](docs/captures/assistant-demo.png)

## Assistant dans Excel en ligne

Un volet **Assistant Planning** s'ouvre dans Excel (en ligne ou installé). Il lit
la feuille `Planning_Livraisons`, corrige en direct les fautes de saisie sans
risque (casse, espaces, dates tapées en texte) en montrant chaque cellule
modifiée, puis propose le reste sous forme de cartes : préparer le message au
client, passer une livraison en retard, renuméroter un doublon… Rien
d'important n'est modifié sans un clic.

- **Essayer sans Excel (mode démo)** : https://s100-welm.github.io/delivery-planning-alerts/addin/taskpane.html
- **Installer dans Excel en ligne** : télécharger [`docs/addin/manifest.xml`](docs/addin/manifest.xml),
  puis dans Excel : *Accueil > Compléments > Plus de paramètres > Charger mon complément*.
- **IA facultative** : avec une clé Gemini gratuite (réglages ⚙), l'assistant répond
  aussi aux questions libres. La clé reste dans le navigateur.

Code : HTML/CSS/JavaScript sans framework (`docs/addin/`), Office.js, règles métier
testées avec `node --test tests/regles.test.mjs tests/ia.test.mjs`.

![Fenêtre d'exploitation : KPI, planning coloré, retards par transporteur](docs/captures/interface.png)

## Le problème métier

En exploitation transport, un retard détecté trop tard coûte cher : pénalités
contractuelles, client non prévenu, rupture de chaîne du froid. Le réflexe
classique est de "surveiller le planning à l'œil". Ce projet automatise cette
surveillance :

- **Alerte préventive (H-2)** : 2 h avant l'heure prévue, si la livraison n'est
  pas encore terminée → vérifier le chargement avant qu'il ne soit trop tard.
- **Alerte curative (RETARD)** : l'heure prévue est dépassée et le statut n'est
  pas `Livré` → contacter le transporteur, prévenir le client, recalculer l'ETA.
- **Alerte litige** : un statut `Litige` → ouvrir le dossier (photos, BL, réserves).
- **KPI automatiques** : taux de ponctualité (OTD), retards par transporteur —
  les indicateurs qu'un exploitant présente en réunion d'exploitation.

## Fonctionnalités

- **Fenêtre d'exploitation** (`interface.py`, Tkinter) : cartes KPI (OTD en
  vert/rouge selon l'objectif), planning coloré par statut réel, graphiques des
  retards par transporteur et des statuts, boutons Scanner / Vérifier / Ouvrir
  dans Excel. Lancement par double-clic sur `Lancer_Planning.bat`.
- Lecture du planning Excel (`pandas`), écriture chirurgicale (`openpyxl`)
  qui préserve listes déroulantes et mises en forme conditionnelles.
- Détection automatique H-2 / RETARD / LITIGE (paramétrable dans Excel).
- Bascule automatique du statut en `Retard`.
- Notifications **bureau** Windows/macOS (`plyer`) et **mobile** via
  l'API REST `ntfy.sh` (priorités et tags selon la gravité).
- **Anti-spam / idempotence** : chaque alerte est journalisée dans
  `Historique_Logs` (et dans un fichier de secours si Excel est ouvert) ;
  une même alerte ne repart jamais deux fois le même jour.
- **Vérificateur de planning** (`verifier_excel.py`) : corrige seul les erreurs
  de saisie sûres (espaces, `livre` → `Livré`, dates tapées en texte), surligne
  en rouge avec commentaire celles qui demandent une décision (ID en double,
  champ vide, email invalide), ajoute les onglets et listes déroulantes manquants.
- Journalisation `logging` (console + `logs/app.log`), gestion des erreurs :
  fichier Excel ouvert, cellules vides, coupure réseau.
- Secrets dans `.env`, jamais dans le code.

## Architecture

```
interface.py (fenêtre) ─┬─► verifier_excel.py (contrôle qualité du fichier)
                        └─► main.py (scan)
planning_livraisons.xlsx ──► main.py ──► regles_metier.py (H-2/RETARD/LITIGE, KPI)
                                 ├──► notifications.py (bureau + ntfy.sh)
                                 └──► excel_io.py (Historique_Logs, statuts, Dashboard)
```

Détails : [docs/architecture.md](docs/architecture.md)

## Installation

```bash
git clone https://github.com/S100-welm/delivery-planning-alerts.git
cd delivery-planning-alerts
pip install -r requirements.txt
```

## Utilisation

**Le plus simple : double-cliquer sur `Lancer_Planning.bat`.** La fenêtre
s'ouvre sur le classeur de démo ; tout se fait ensuite avec les boutons.

En ligne de commande :

```bash
# 1. Générer le classeur de démo (15 livraisons fictives : retards + litige inclus)
python src/generer_modele.py

# 2. (Optionnel) activer les notifications mobile
cp .env.example .env   # puis renseigner NTFY_TOPIC
#    et s'abonner au même topic dans l'app ntfy (iOS/Android)

# 3. Lancer un scan
python src/main.py

# 4. Automatiser (Windows) : un scan toutes les 15 min
schtasks /Create /TN "PlanningLivraisons" /TR "python C:\chemin\vers\src\main.py" /SC MINUTE /MO 15
#    (macOS/Linux : cron ou launchd)
```

### Utiliser son propre planning

```bash
# Copier son fichier dans data/ (jamais versionné : données réelles), puis :
python src/verifier_excel.py data/mon_planning.xlsx
```

Le vérificateur affiche un rapport (« corrigé automatiquement » / « à vérifier
par toi »), surligne les cellules à reprendre et crée une sauvegarde
`*_avant_verif.xlsx`. Indiquer ensuite le fichier dans `.env` :
`EXCEL_PATH=data/mon_planning.xlsx`.

Le premier scan déclenche immédiatement 8 alertes (3× H-2, 4× RETARD, 1× LITIGE)
et remplit le Dashboard : total, livrées, retards, litiges, OTD, retards par
transporteur.

## Structure

| Onglet Excel | Rôle |
|---|---|
| `Planning_Livraisons` | source de données (15 colonnes métier, statuts en liste) |
| `Parametres_Alertes` | horizon H-2, fréquence, objectif OTD |
| `Historique_Logs` | journal des alertes (clé unique → anti-spam) |
| `Dashboard` | KPI calculés à chaque scan |

## Compétences mobilisées

**Métier (transport / supply chain)** : gestion de planning d'exploitation,
statuts de livraison, alertes préventives et curatives, KPI OTD, analyse des
retards par transporteur, gestion des litiges.

**Data / bureautique** : Excel multi-onglets structuré, validation de données,
mise en forme conditionnelle, lecture/écriture automatisée (`pandas`/`openpyxl`),
nettoyage et contrôle qualité des données saisies (dates texte, doublons,
valeurs hors liste).

**Développement** : Python modulaire (7 modules à responsabilité unique),
interface graphique (Tkinter : tableau, graphiques dessinés, thread pour ne
pas figer la fenêtre), gestion d'erreurs, `logging`, tests unitaires exécutables sans pytest,
appel d'API REST (`requests`), notifications multi-OS, automatisation par
planificateur de tâches.

**Git & sécurité** : arborescence propre, `.gitignore`, secrets dans `.env`
avec `.env.example`, commits clairs, documentation Markdown.

**Soft skills** : traduction d'un besoin métier en spécification technique,
rigueur (idempotence, cas limites), pédagogie dans la documentation.

## Comment j'ai utilisé l'IA comme copilote

J'ai travaillé avec un agent IA (Devin) en mode binôme : j'ai apporté le besoin
métier transport (quels statuts, quelles alertes, quels KPI), l'IA a proposé
l'architecture et généré le code. Mon rôle a été de **piloter et vérifier** :

- J'ai découpé le besoin en spécifications (colonnage Excel, règle H-2,
  anti-spam) plutôt que de demander "fais-moi un planning".
- J'ai validé l'architecture avant le code, puis relu chaque module.
- J'ai exécuté les tests et le premier scan réel pour vérifier que la logique
  métier générée était correcte (8 alertes attendues → 8 alertes envoyées).
- J'ai corrigé les règles métier quand le résultat ne correspondait pas à la
  réalité d'un planning d'exploitation.
- Les tests ont révélé de vrais bugs, corrigés ensuite : alertes répétées
  toutes les 15 min quand Excel restait ouvert, et notifications mobile qui
  plantaient à cause d'un caractère spécial (« — ») dans le titre.

Compétence clé démontrée : savoir **traduire un besoin opérationnel en
spécification**, et **tester/corriger** ce que l'IA produit — exactement ce
qu'attend un exploitant transport qui se digitalise.

## Limites connues & évolutions possibles

- Le classeur sert de base de données : s'il est ouvert pendant un scan, les
  alertes partent (sans doublon) mais `Historique_Logs` et le Dashboard ne sont
  mis à jour qu'au scan suivant, Excel fermé.
- `openpyxl` ne conserve pas graphiques et images : le vérificateur fait une
  sauvegarde avant d'enregistrer.
- Déduplication à la journée : un retard non résolu ré-alerte le lendemain.
- Évolutions : variante Google Sheets + GitHub Actions (100 % cloud),
  ajout Telegram/Discord (un `POST` de plus dans `notifications.py`),
  export PDF du dashboard, estimation d'ETA par distance.
