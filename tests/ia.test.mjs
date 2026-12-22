// Test de la reprise sur surcharge Gemini (fetch simulé) : node --test tests/
import test from "node:test";
import assert from "node:assert/strict";
import { demander } from "../docs/addin/ia.js";

const reponse = (status, texte) => ({
  status, ok: status === 200,
  json: async () => (texte ? { candidates: [{ content: { parts: [{ text: texte }] } }] } : { error: { message: "high demand" } }),
});

test("serveur saturé : réessaie puis passe au modèle de secours", async () => {
  const appels = [];
  globalThis.fetch = async (url) => {
    appels.push(url.match(/models\/(.*):/)[1]);
    return url.includes("flash-lite") ? reponse(200, "OK secours") : reponse(503);
  };
  assert.equal(await demander("q", "ctx", "cle", "gemini-flash-latest"), "OK secours");
  assert.deepEqual(appels, ["gemini-flash-latest", "gemini-flash-latest", "gemini-flash-lite-latest"]);
});

test("clé refusée : pas de nouvelle tentative", async () => {
  let n = 0;
  globalThis.fetch = async () => (n++, reponse(400));
  await assert.rejects(demander("q", "ctx", "cle", "gemini-flash-latest"), /clé refusée/);
  assert.equal(n, 1);
});
