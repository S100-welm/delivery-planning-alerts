// Test de la reprise sur surcharge Gemini (fetch simulé) : node --test tests/
import test from "node:test";
import assert from "node:assert/strict";
import { demander, demanderEnFile, extraireActions, actionValide, validerActions, taillePlage, raisonsRefus } from "../docs/addin/ia.js";

const reponse = (status, texte) => ({
  status, ok: status === 200,
  json: async () => (texte ? { candidates: [{ content: { parts: [{ text: texte }] } }] } : { error: { message: "high demand" } }),
});

test("serveur saturé : réessaie puis passe au modèle de secours", async () => {
  const appels = [];
  globalThis.fetch = async (url) => {
    appels.push(url.match(/models\/(.*):/)[1]);
    return url.includes("3.5-flash-lite") ? reponse(200, "OK secours") : reponse(503);
  };
  assert.equal((await demander("q", "ctx", "cle", "gemini-3.8-flash")).reponse, "OK secours");
  assert.deepEqual(appels, ["gemini-3.8-flash", "gemini-3.8-flash", "gemini-3.5-flash-lite"]);
});

test("modèle introuvable : passe directement au secours", async () => {
  const appels = [];
  globalThis.fetch = async (url) => {
    appels.push(url.match(/models\/(.*):/)[1]);
    return url.includes("3.5-flash-lite") ? reponse(200, "OK") : reponse(404);
  };
  assert.equal((await demander("q", "ctx", "cle", "gemini-3.8-flash")).reponse, "OK");
  assert.deepEqual(appels, ["gemini-3.8-flash", "gemini-3.5-flash-lite"]);
});

test("clé refusée : pas de nouvelle tentative", async () => {
  let n = 0;
  globalThis.fetch = async () => (n++, reponse(400));
  await assert.rejects(demander("q", "ctx", "cle", "gemini-3.8-flash"), /refusée par Google/);
  assert.equal(n, 1);
});

test("gemini-3 : réflexion MEDIUM + sortie JSON garantie envoyées à l'API", async () => {
  let corps;
  globalThis.fetch = async (url, opts) => { corps = JSON.parse(opts.body); return reponse(200, "OK"); };
  await demander("q", "ctx", "cle", "gemini-3.8-flash");
  assert.equal(corps.generationConfig.thinkingConfig.thinkingLevel, "MEDIUM");
  assert.equal(corps.generationConfig.responseMimeType, "application/json");
  assert.ok(corps.generationConfig.responseSchema);
});

test("file : une requête à la fois, une erreur ne bloque pas la suivante", async () => {
  let enVol = 0, maxEnVol = 0, n = 0;
  globalThis.fetch = async () => {
    enVol++; maxEnVol = Math.max(maxEnVol, enVol); n++;
    await new Promise((r) => setTimeout(r, 10));
    enVol--;
    return n === 1 ? reponse(400) : reponse(200, "OK");
  };
  await assert.rejects(demanderEnFile(() => demander("1", "c", "k", "gemini-3.8-flash")), /refusée par Google/);
  assert.equal((await demanderEnFile(() => demander("2", "c", "k", "gemini-3.8-flash"))).reponse, "OK");
  assert.equal(maxEnVol, 1);
});

test("extraireActions : bloc valide, invalide ou absent", () => {
  const ok = extraireActions('Voici. <<<ACTIONS\n[{"type":"ecrire","adresse":"E30","valeur":"fait","explication":"x"}]\n>>>');
  assert.equal(ok.texte, "Voici.");
  assert.equal(ok.actions.length, 1);
  assert.equal(ok.actions[0].adresse, "E30");
  assert.equal(extraireActions("juste du texte").actions.length, 0);
  assert.equal(extraireActions("<<<ACTIONS\npas du json\n>>>").actions.length, 0);
  const horsSujet = extraireActions('<<<ACTIONS\n[{"type":"supprimer","adresse":"A1"}]\n>>>');
  assert.equal(horsSujet.actions.length, 1); // extraire = structure seule ; actionValide refusera « supprimer »
  assert.equal(validerActions(horsSujet.actions).valides.length, 0);
});

test("demander : réponse JSON du schéma décodée, texte libre en secours", async () => {
  globalThis.fetch = async () => reponse(200, JSON.stringify({
    reponse: "Je colorie le statut.", termine: true,
    actions: [{ type: "couleur", plage: "F2:F16", fond: "#FFC7CE" }],
  }));
  const r = await demander("q", "c", "k", "gemini-3.8-flash");
  assert.equal(r.reponse, "Je colorie le statut.");
  assert.equal(r.actions[0].type, "couleur");
  assert.equal(r.termine, true);
  globalThis.fetch = async () => reponse(200, "juste du texte");
  assert.deepEqual((await demander("q", "c", "k", "gemini-3.8-flash")).actions, []);
});

test("actionValide : autorise ecrire/formule/couleur, refuse le reste", () => {
  assert.ok(actionValide({ type: "ecrire", adresse: "E30", valeur: "ok" }));
  assert.ok(!actionValide({ type: "ecrire", ligne: 12, colonne: "Statut", valeur: "ok" })); // ligne+colonne supprimé : adresse « E30 » seulement
  assert.ok(actionValide({ type: "ecrire", plage: "F31:I38", valeur: "168" })); // remplir toute une plage
  assert.ok(!actionValide({ type: "ecrire", plage: "A1:Z400", valeur: "x" }));  // plage trop grande pour écrire
  assert.ok(actionValide({ type: "formule", adresse: "G20", formule: "=NB.SI(F2:F16;\"Retard\")" }));
  assert.ok(actionValide({ type: "couleur", plage: "F2:F16", fond: "#FFC7CE" }));
  assert.ok(!actionValide({ type: "supprimer", adresse: "A1" }));
  assert.ok(!actionValide({ type: "ecrire", valeur: "sans cible" }));
  assert.ok(!actionValide({ type: "formule", adresse: "A1", formule: "=WEBSERVICE(\"http://x\")" }));
  assert.ok(!actionValide({ type: "formule", adresse: "A1", formule: "=HYPERLINK(\"http://x\")" }));
  assert.ok(!actionValide({ type: "formule", adresse: "A1", formule: "=[Classeur2.xlsx]Feuil1!A1" }));
  assert.ok(actionValide({ type: "formule", adresse: "A1", formule: "=SUM(Tableau1[Montant])" })); // réf. structurée autorisée
  assert.ok(!actionValide({ type: "couleur", plage: "A1:Z400" })); // > 200 cellules
  assert.ok(!actionValide({ type: "couleur", plage: "F2:F16", fond: "rouge" })); // couleur non-hexa
});

test("taillePlage : compte les cellules d'une plage", () => {
  assert.equal(taillePlage("A1"), 1);
  assert.equal(taillePlage("F2:F16"), 15);
  assert.equal(taillePlage("A1:Z400"), 10400);
  assert.equal(taillePlage("n'importe quoi"), 0);
});

test("contournements des garde-fous : tous refusés", () => {
  // formule cachée dans ecrire : « = » est refusé (il faut passer par « formule »)
  assert.ok(!actionValide({ type: "ecrire", adresse: "A2", valeur: "=WEBSERVICE(\"http://x\")" }));
  assert.ok(!actionValide({ type: "ecrire", adresse: "A2", valeur: "=A1+1" }));
  // …mais le texte qui commence par +, - ou @ reste du texte (écrit via .values, jamais .formulas)
  assert.ok(actionValide({ type: "ecrire", adresse: "A2", valeur: "+33 6 12 34 56 78" }));
  assert.ok(actionValide({ type: "ecrire", adresse: "A2", valeur: "- à rappeler" }));
  assert.ok(actionValide({ type: "ecrire", adresse: "A2", valeur: "-168" }));
  assert.ok(actionValide({ type: "ecrire", adresse: "A2", valeur: "3,5" }));
  // adresse + plage : deux cibles = refus
  assert.ok(!actionValide({ type: "ecrire", adresse: "A2", plage: "A1:Z5000", valeur: "x" }));
  // plage illisible (taillePlage = 0)
  assert.ok(!actionValide({ type: "couleur", plage: "n'importe quoi", fond: "#FFC7CE" }));
  assert.ok(!actionValide({ type: "ecrire", plage: "99999ZZ", valeur: "x" }));
  assert.ok(!actionValide({ type: "ecrire", plage: "F-31", valeur: "x" }));
  // plage dans « adresse » : passe par « plage », pas par ecrireAdresse
  assert.ok(!actionValide({ type: "ecrire", adresse: "F31:I38", valeur: "168" }));
  assert.ok(!actionValide({ type: "formule", adresse: "F31:I38", formule: "=SOMME(A1:A2)" }));
  // formule ne cible jamais une plage
  assert.ok(!actionValide({ type: "formule", plage: "A1:A5", formule: "=1" }));
});

test("actionValide : nouveaux types (tri, tableau, validation, commentaire, graphique, filtre, figer)", () => {
  assert.ok(actionValide({ type: "tri", plage: "A2:I16", colonne: "Statut", sens: "décroissant" }));
  assert.ok(actionValide({ type: "tableau", plage: "A1:I16", nom: "Planning" }));
  assert.ok(actionValide({ type: "validation", plage: "F2:F16", choix: "Planifié;En cours;Retard;Livré;Litige" }));
  assert.ok(actionValide({ type: "commentaire", adresse: "F3", texte: "À vérifier" }));
  assert.ok(actionValide({ type: "graphique", plage: "A1:B10", variante: "colonnes", titre: "Retards" }));
  assert.ok(actionValide({ type: "filtre", plage: "A1:I16", colonne: "Statut", choix: "Retard;Litige" }));
  assert.ok(actionValide({ type: "figer", lignes: 1, colonnes: 0 }));
  // limites
  assert.ok(!actionValide({ type: "graphique", plage: "A1:B10", variante: "radar" }));
  assert.ok(!actionValide({ type: "figer", lignes: 99, colonnes: 0 }));
  assert.ok(!actionValide({ type: "validation", plage: "F2:F16", choix: "" }));
  assert.ok(!actionValide({ type: "tri", plage: "A2:I16" }));          // colonne obligatoire
  assert.ok(!actionValide({ type: "commentaire", adresse: "F3" }));   // texte obligatoire
  assert.ok(actionValide({ type: "feuille", nom: "Stats", contenu: "Transporteur;Retards\nGEODIS;3" }));
  assert.ok(actionValide({ type: "feuille", nom: "Stats" }));                     // contenu optionnel → feuille vide
  assert.ok(!actionValide({ type: "feuille", nom: "A".repeat(31), contenu: "x" })); // nom trop long
  // contenu en tableau de lignes : normalisé en chaîne « ; » + « \n »
  const t = { type: "feuille", nom: "Stats", contenu: [["Transporteur", "Retards"], ["GEODIS", 3]] };
  assert.ok(actionValide(t));
  assert.strictEqual(t.contenu, "Transporteur;Retards\nGEODIS;3");
  // la raison du refus est enregistrée pour l'utilisateur
  const mauvais = { type: "feuille", nom: "Stats", plage: "A1:B2" };
  actionValide(mauvais);
  assert.ok(raisonsRefus.get(mauvais)?.includes("pas de cible"));
  // le contenu de « feuille » subit le même filtre que les formules
  const piege = { type: "feuille", nom: "Stats", contenu: "=WEBSERVICE(http://x);ok" };
  assert.ok(!actionValide(piege));
  // tri sur une grosse plage : la limite de 200 cellules ne s'applique pas aux structures
  assert.ok(actionValide({ type: "tri", plage: "A1:Z5000", colonne: "Statut" }));
});
