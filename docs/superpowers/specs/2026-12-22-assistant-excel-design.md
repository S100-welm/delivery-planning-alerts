# Assistant Planning — complément Excel en ligne

## Intention
Melvin (Bac Pro OTM) veut une vraie appli, belle et compréhensible, pour son
portfolio. L'assistant vit **dans Excel en ligne** (volet latéral), guide comme
un copilote, montre en direct ce qu'il fait et propose des choix en boutons.
Référence visuelle validée : `docs/maquettes/assistant-excel.png`.

## Objectifs
- Volet « Assistant Planning » ouvert depuis le ruban d'Excel en ligne (compte perso, testé : « Upload My Add-in » disponible).
- Analyse de la feuille `Planning_Livraisons` : retards, H-2, litiges, erreurs de saisie (mêmes règles que `regles_metier.py` et `verifier_excel.py`).
- **Non intrusif :** corrige seul les fautes sûres (casse, espaces, dates texte), les affiche dans « Ce que je fais » ; tout le reste = carte de proposition.
- Actions des cartes : Préparer le message (texte prêt à copier / mailto), Voir la ligne (sélectionne la cellule), Plus tard, Renuméroter un doublon.
- **En direct :** chaque action sélectionne la cellule concernée et la surligne brièvement en violet.
- Mode guidé sans clé (pour tout le monde) + **IA optionnelle** : questions libres si l'utilisateur colle sa clé Gemini (gratuite) dans les réglages.
- **Mode démo** : ouvert hors d'Excel (lien GitHub Pages), le volet tourne sur un faux classeur — un recruteur voit l'assistant sans compte Office.

## Non-objectifs
- Notifications téléphone et scan toutes les 15 min : restent au script Python (ntfy.sh bloque les envois depuis une page web).
- Mapping de colonnes personnalisées (le fichier doit avoir les en-têtes du modèle).
- Publication sur le Store Microsoft.

## Anti-objectifs (échec même si ça marche)
- Un volet qui modifie des données importantes sans demander.
- Du jargon technique dans le volet.

## Contraintes
- Office Add-in obligatoirement servi en **HTTPS** → GitHub Pages (gratuit).
- Aucun secret dans le code : la clé IA est saisie par l'utilisateur, stockée dans son navigateur uniquement.
- Les données envoyées à l'IA partent chez Google : avertissement affiché avant activation.

## Approches considérées
| | Choix |
|---|---|
| Complément dans Excel en ligne | **retenu** par Melvin |
| Appli web qui imite Excel | écarté (moins « vrai ») |
| Fenêtre Tkinter actuelle | conservée, mais dépassée |

## Choix techniques (décidés par l'agent, à corriger si besoin)
- HTML/CSS/JS **sans framework ni build** : `docs/addin/` (taskpane.html, app.js, regles.js, style.css) + `manifest.xml`. Servi par GitHub Pages depuis `/docs`.
- Office.js (CDN Microsoft) : lecture de la plage utilisée, écriture de valeurs, couleurs, commentaires, sélection.
- `regles.js` = fonctions pures (port JS des règles Python), testées avec `node --test` (aucune dépendance).
- Adaptateur « classeur » : vrai Excel via Office.js, ou faux classeur en mode démo → la même UI, testable avec Playwright.
- IA : API Gemini appelée depuis le volet, avec un résumé du planning comme contexte.

## Limite connue
- Le drapeau violet « Assistant vérifie… » de la maquette n'existe pas dans l'API Excel : remplacé par sélection + surlignage temporaire de la cellule.

## Vérification
- `node --test` sur les règles ; Playwright sur le mode démo (captures).
- Melvin charge `manifest.xml` dans Excel en ligne et envoie une capture (seule étape que l'agent ne peut pas faire).
