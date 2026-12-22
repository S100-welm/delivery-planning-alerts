// IA optionnelle : questions libres via l'API Gemini, avec la clé de l'utilisateur.
// La clé reste dans son navigateur (localStorage) et n'est jamais dans le code.
import { formatDate } from "./regles.js";

const SYSTEME = "Tu es l'assistant d'un exploitant transport (planning de livraisons Excel). " +
  "Réponds en français simple et court, sans jargon, à la question posée : ne récite pas les chiffres du planning sauf si on te les demande. " +
  "Quand l'utilisateur parle de « la case », « cette cellule », « la case sélectionnée » ou d'un numéro de cellule, il désigne la sélection jointe quand elle existe. " +
  "Si l'utilisateur te demande de modifier le classeur, propose l'action au lieu de dire que tu ne peux pas : termine ta réponse par un bloc\n" +
  "<<<ACTIONS\n" +
  '[{"type":"ecrire","adresse":"E30","valeur":"...","explication":"phrase simple"}]\n' +
  ">>>\n" +
  "Action possible : ecrire (mettre une valeur dans une cellule). " +
  "Tu peux cibler soit \"adresse\" (lettre+numéro, ex. E30), soit \"ligne\" (numéro Excel) + \"colonne\" (nom de la colonne). " +
  "N'invente jamais de cellule : utilise la sélection jointe ou une ligne présente dans les données. Si la demande est ambiguë, pose une question au lieu de proposer.";
const MAX_LIGNES = 200;
// Modèles stables précis (pas l'alias « latest », qui suit la version la plus récente et la plus demandée).
// shortcut: noms valables en décembre 2026, à mettre à jour selon ai.google.dev/gemini-api/docs/deprecations
const MODELE_DEFAUT = "gemini-3.8-flash";
const SECOURS = "gemini-3.5-flash-lite"; // plus léger, souvent libre quand le principal sature

export const reglages = {
  get cle() { return localStorage.getItem("assistant.cle") ?? ""; },
  get modele() { return localStorage.getItem("assistant.modele") || MODELE_DEFAUT; },
  enregistrer(cle, modele) {
    if (cle) localStorage.setItem("assistant.cle", cle.trim()); else localStorage.removeItem("assistant.cle");
    if (modele) localStorage.setItem("assistant.modele", modele.trim()); else localStorage.removeItem("assistant.modele");
  },
};

export function contexte(resultat) {
  const k = resultat.kpi;
  const lignes = resultat.livraisons.slice(0, MAX_LIGNES).map((l) =>
    [l.ligne, l["ID_Expédition"], l.Client, l.Transporteur, l._date ? formatDate(l._date) : "?", l.Statut, l["Priorité"], l.Notes ?? ""].join(" ; "));
  return [
    `Maintenant : ${formatDate(new Date())}.`,
    `KPI : ${k.total} livraisons, ${k.livrees} livrées, ${k.retards} en retard, ${k.litiges} litiges, ponctualité ${k.otd ?? "n/a"} %.`,
    `Points détectés : ${resultat.problemes.map((p) => `${p.type} ligne ${p.ligne} (${p.id ?? "?"})`).join(", ") || "aucun"}.`,
    "Livraisons (ligne ; ID ; client ; transporteur ; prévue ; statut ; priorité ; notes) :",
    ...lignes,
  ].join("\n");
}

// Sépare le texte de la réponse du bloc d'actions proposées par l'IA.
export function extraireActions(texte) {
  const propre = texte.replace(/<<<ACTIONS[\s\S]*?>>>/g, "").trim();
  const m = texte.match(/<<<ACTIONS\s*([\s\S]*?)>>>/);
  if (!m) return { texte: propre, actions: [] };
  try {
    const actions = JSON.parse(m[1]).filter((a) =>
      a?.type === "ecrire" && a.valeur !== undefined && (a.adresse || (a.ligne && a.colonne)));
    return { texte: propre, actions };
  } catch {
    return { texte: propre, actions: [] };
  }
}

const SURCHARGE = new Set([429, 500, 503]);
const pause = (ms) => new Promise((r) => setTimeout(r, ms));

// File d'attente : une seule requête à la fois, dans l'ordre d'envoi (comme Devin).
let file = Promise.resolve();
export function demanderEnFile(tache) {
  const r = file.then(tache);
  file = r.catch(() => {});
  return r;
}

// Serveurs Google saturés : on réessaie une fois, puis on passe au modèle de secours.
export async function demander(question, ctx, cle, modele) {
  const modeles = modele === SECOURS ? [modele] : [modele, SECOURS];
  let erreur;
  for (const m of modeles) {
    for (let essai = 0; essai < 2; essai++) {
      try {
        return await appeler(m, question, ctx, cle);
      } catch (e) {
        erreur = e;
        if (e.introuvable) break; // modèle absent pour cette clé : on passe directement au secours
        if (!e.surcharge) throw e;
        await pause(1500);
      }
    }
  }
  throw erreur;
}

async function appeler(modele, question, ctx, cle) {
  let rep;
  try {
    rep = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modele)}:generateContent`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "x-goog-api-key": cle },
      body: JSON.stringify({
        systemInstruction: { parts: [{ text: SYSTEME }] },
        contents: [{ role: "user", parts: [{ text: `${ctx}\n\nQuestion : ${question}` }] }],
        // Gemini 3 « réfléchit » par défaut, ce qui ralentit chaque réponse ; LOW suffit pour ces questions.
        ...(modele.startsWith("gemini-3") ? { generationConfig: { thinkingConfig: { thinkingLevel: "LOW" } } } : {}),
      }),
    });
  } catch {
    throw new Error("connexion impossible, vérifie internet");
  }
  const data = await rep.json().catch(() => null);
  if (SURCHARGE.has(rep.status)) {
    throw Object.assign(new Error("les serveurs de Google sont saturés, réessaie dans une minute"), { surcharge: true });
  }
  if (rep.status === 404) throw Object.assign(new Error(`modèle « ${modele} » introuvable, change-le dans les réglages`), { introuvable: true });
  if (!rep.ok) throw new Error(rep.status === 400 || rep.status === 403 ? "clé refusée par Google" : data?.error?.message ?? `erreur ${rep.status}`);
  const texte = data?.candidates?.[0]?.content?.parts?.map((p) => p.text ?? "").join("").trim();
  if (!texte) throw new Error("réponse vide");
  return texte;
}
