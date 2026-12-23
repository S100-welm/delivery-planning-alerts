// Test de la reprise sur surcharge Gemini (fetch simulé) : node --test tests/
import test from "node:test";
import assert from "node:assert/strict";
import { demander, demanderEnFile, extraireActions, actionValide, validerActions, taillePlage } from "../docs/addin/ia.js";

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
  await assert.rejects(demander("q", "ctx", "cle", "gemini-3.8-flash"), /clé refusée/);
  assert.equal(n, 1);
});

test("gemini-3 : réflexion limitée (LOW) + sortie JSON garantie envoyées à l'API", async () => {
  let corps;
  globalThis.fetch = async (url, opts) => { corps = JSON.parse(opts.body); return reponse(200, "OK"); };
  await demander("q", "ctx", "cle", "gemini-3.8-flash");
  assert.equal(corps.generationConfig.thinkingConfig.thinkingLevel, "LOW");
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
  await assert.rejects(demanderEnFile(() => demander("1", "c", "k", "gemini-3.8-flash")), /clé refusée/);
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
  assert.ok(actionValide({ type: "ecrire", ligne: 12, colonne: "Statut", valeur: "ok" }));
  assert.ok(actionValide({ type: "ecrire", plage: "F31:I38", valeur: "168" })); // remplir toute une plage
  assert.ok(!actionValide({ type: "ecrire", plage: "A1:Z400", valeur: "x" }));  // plage trop grande
  assert.ok(actionValide({ type: "formule", adresse: "G20", formule: "=NB.SI(F2:F16;\"Retard\")" }));
  assert.ok(actionValide({ type: "couleur", plage: "F2:F16", fond: "#FFC7CE" }));
  assert.ok(!actionValide({ type: "supprimer", adresse: "A1" }));
  assert.ok(!actionValide({ type: "ecrire", valeur: "sans cible" }));
  assert.ok(!actionValide({ type: "formule", adresse: "A1", formule: "=WEBSERVICE(\"http://x\")" }));
  assert.ok(!actionValide({ type: "formule", adresse: "A1", formule: "=HYPERLINK(\"http://x\")" }));
  assert.ok(!actionValide({ type: "formule", adresse: "A1", formule: "=[Classeur2.xlsx]Feuil1!A1" }));
  assert.ok(!actionValide({ type: "couleur", plage: "A1:Z400" })); // > 200 cellules
  assert.ok(!actionValide({ type: "couleur", plage: "F2:F16", fond: "rouge" })); // couleur non-hexa
});

test("taillePlage : compte les cellules d'une plage", () => {
  assert.equal(taillePlage("A1"), 1);
  assert.equal(taillePlage("F2:F16"), 15);
  assert.equal(taillePlage("A1:Z400"), 10400);
  assert.equal(taillePlage("n'importe quoi"), 0);
});
