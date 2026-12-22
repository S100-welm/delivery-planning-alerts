// IA optionnelle : questions libres via l'API Gemini, avec la clé de l'utilisateur.
// La clé reste dans son navigateur (localStorage) et n'est jamais dans le code.
import { formatDate } from "./regles.js";

const SYSTEME = "Tu es l'assistant d'un exploitant transport (planning de livraisons). " +
  "Réponds en français simple, en 4 phrases maximum, sans jargon. " +
  "Appuie-toi uniquement sur les données fournies ; si l'information manque, dis-le.";
const MAX_LIGNES = 200;

export const reglages = {
  get cle() { return localStorage.getItem("assistant.cle") ?? ""; },
  get modele() { return localStorage.getItem("assistant.modele") || "gemini-flash-latest"; },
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

export async function demander(question, ctx, cle, modele) {
  let rep;
  try {
    rep = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modele)}:generateContent`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "x-goog-api-key": cle },
      body: JSON.stringify({
        systemInstruction: { parts: [{ text: SYSTEME }] },
        contents: [{ role: "user", parts: [{ text: `${ctx}\n\nQuestion : ${question}` }] }],
      }),
    });
  } catch {
    throw new Error("connexion impossible, vérifie internet");
  }
  const data = await rep.json().catch(() => null);
  if (!rep.ok) throw new Error(rep.status === 400 || rep.status === 403 ? "clé refusée par Google" : data?.error?.message ?? `erreur ${rep.status}`);
  const texte = data?.candidates?.[0]?.content?.parts?.map((p) => p.text ?? "").join("").trim();
  if (!texte) throw new Error("réponse vide");
  return texte;
}
