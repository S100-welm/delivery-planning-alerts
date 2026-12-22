// Règles métier de l'assistant : mêmes définitions que src/regles_metier.py et
// src/verifier_excel.py. Fonctions pures, sans Excel ni réseau (testées avec node).

export const STATUTS = ["Planifié", "En cours", "Retard", "Livré", "Litige"];
export const PRIORITES = ["Normale", "Haute", "Critique"];
export const OBLIGATOIRES = ["ID_Expédition", "Client", "Transporteur", "Date_Heure_Prévue",
                             "Statut", "Priorité"];
const ACTIFS = new Set(["Planifié", "En cours"]);
const ORDRE = ["RETARD", "LITIGE", "H2", "DOUBLON", "VALEUR", "DATE", "VIDE", "EMAIL"];
const EMAIL = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
const JOUR_MS = 86400000;
const EPOQUE_EXCEL = 25569; // 01/01/1970 en numéro de série Excel

// Excel stocke les dates en nombre de jours, sans fuseau : on les lit en heure locale.
export function excelVersDate(n) {
  const u = new Date(Math.round((n - EPOQUE_EXCEL) * JOUR_MS));
  return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes());
}

export const dateVersExcel = (d) =>
  Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()) / JOUR_MS + EPOQUE_EXCEL;

const simplifier = (v) => String(v).trim().normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();

export const normaliserChoix = (v, choix) => choix.find((c) => simplifier(c) === simplifier(v)) ?? null;

export function parserDate(v) {
  if (v instanceof Date) return v;
  if (typeof v === "number" && v > 0) return excelVersDate(v);
  const m = String(v ?? "").trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2})\s*[h:]\s*(\d{2})?)?$/i);
  if (!m) return null;
  const [, j, mo, a, h = 0, mi = 0] = m;
  const d = new Date(+a, +mo - 1, +j, +h, +mi);
  return d.getDate() === +j && d.getMonth() === +mo - 1 ? d : null; // refuse le 31/02
}

export const formatDate = (d) =>
  `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")} à ` +
  `${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;

const estVide = (v) => v === null || v === undefined || String(v).trim() === "";

export function analyser(entetes, lignes, maintenant, horizonH = 2) {
  const noms = entetes.map((e) => String(e ?? "").trim());
  const manquantes = OBLIGATOIRES.filter((c) => !noms.includes(c));
  if (manquantes.length) {
    return { erreur: `Colonnes introuvables : ${manquantes.join(", ")}. Renomme les en-têtes comme dans le modèle.`,
             corrections: [], problemes: [], kpi: null };
  }
  const idx = Object.fromEntries(noms.map((n, i) => [n, i]).filter(([n]) => n));
  const corrections = [], problemes = [], livs = [];

  lignes.forEach((brut, i) => {
    if (brut.every(estVide)) return;
    const ligne = i + 2; // ligne 1 = en-têtes
    const liv = { ligne };
    const corriger = (col, apres, raison) => {
      const deja = corrections.find((c) => c.ligne === ligne && c.col === col);
      if (deja) Object.assign(deja, { apres, raison });
      else corrections.push({ ligne, col, avant: brut[idx[col]], apres, raison });
      liv[col] = apres;
    };
    const signaler = (type, col, info = {}) => problemes.push({ type, ligne, col, id: liv["ID_Expédition"], info, liv });

    for (const [col, j] of Object.entries(idx)) {
      const v = brut[j];
      liv[col] = estVide(v) ? null : v;
      if (typeof v === "string" && v !== v.trim()) corriger(col, v.trim(), "espaces en trop");
      if (liv[col] === "") liv[col] = null;
    }
    for (const [col, choix] of [["Statut", STATUTS], ["Priorité", PRIORITES]]) {
      const v = liv[col];
      if (v === null || choix.includes(v)) continue;
      const bon = normaliserChoix(v, choix);
      if (bon) corriger(col, bon, "orthographe");
      else signaler("VALEUR", col, { choix });
    }
    const brute = liv["Date_Heure_Prévue"];
    if (brute !== null) {
      liv._date = parserDate(brute);
      if (!liv._date) signaler("DATE", "Date_Heure_Prévue");
      else if (typeof brute === "string") corriger("Date_Heure_Prévue", dateVersExcel(liv._date), "date tapée en texte");
    }
    for (const col of OBLIGATOIRES) if (liv[col] === null) signaler("VIDE", col);
    if (liv.Email_Contact && !EMAIL.test(String(liv.Email_Contact))) signaler("EMAIL", "Email_Contact");

    const s = liv.Statut, d = liv._date;
    if (s === "Litige") signaler("LITIGE", "Statut");
    if (s === "Retard" || (ACTIFS.has(s) && d && d <= maintenant)) {
      liv._enRetard = true;
      signaler("RETARD", "Statut", { minutes: d ? Math.round((maintenant - d) / 60000) : null });
    } else if (ACTIFS.has(s) && d && d - maintenant <= horizonH * 3600000) {
      signaler("H2", "Date_Heure_Prévue", { minutes: Math.round((d - maintenant) / 60000) });
    }
    livs.push(liv);
  });

  const parId = {};
  for (const l of livs) if (l["ID_Expédition"] !== null) (parId[l["ID_Expédition"]] ??= []).push(l);
  for (const [id, groupe] of Object.entries(parId)) {
    if (groupe.length < 2) continue;
    const dernier = groupe.at(-1);
    problemes.push({ type: "DOUBLON", ligne: dernier.ligne, col: "ID_Expédition", id, liv: dernier,
                     info: { lignes: groupe.map((l) => l.ligne) } });
  }
  const urgence = (p) => PRIORITES.length - PRIORITES.indexOf(p.liv["Priorité"]); // Critique d'abord
  problemes.sort((a, b) => ORDRE.indexOf(a.type) - ORDRE.indexOf(b.type) || urgence(a) - urgence(b) || a.ligne - b.ligne);
  return { corrections, problemes, kpi: calculerKpi(livs), livraisons: livs };
}

function calculerKpi(livs) {
  const livrees = livs.filter((l) => l.Statut === "Livré").length;
  const enRetard = livs.filter((l) => l._enRetard);
  const echues = livrees + enRetard.length;
  const parTransporteur = {};
  for (const l of enRetard) {
    const t = String(l.Transporteur ?? "Inconnu");
    parTransporteur[t] = (parTransporteur[t] ?? 0) + 1;
  }
  return {
    total: livs.length, livrees, retards: enRetard.length,
    litiges: livs.filter((l) => l.Statut === "Litige").length,
    otd: echues ? Math.round((1000 * livrees) / echues) / 10 : null,
    parTransporteur: Object.fromEntries(Object.entries(parTransporteur).sort((a, b) => b[1] - a[1])),
  };
}

export function prochainId(ids) {
  let max = null;
  for (const id of ids) {
    const m = String(id ?? "").match(/^(.*?)(\d+)$/);
    if (m && (!max || +m[2] > +max[2])) max = m;
  }
  if (!max) return `EXP-${String(ids.length + 1).padStart(3, "0")}`;
  return max[1] + String(+max[2] + 1).padStart(max[2].length, "0");
}

export function messageClient(liv) {
  const id = liv["ID_Expédition"] ?? "?";
  const quand = liv._date ? `prévue le ${formatDate(liv._date)}` : "prévue aujourd'hui";
  const corps = liv.Statut === "Litige"
    ? `Un incident a été constaté sur votre livraison ${id} (${quand}, transporteur ${liv.Transporteur ?? "?"}). ` +
      "Des réserves ont été émises et nous ouvrons un dossier avec le transporteur. Nous revenons vers vous rapidement avec une solution."
    : `Votre livraison ${id}, ${quand} avec ${liv.Transporteur ?? "notre transporteur"}, a du retard. ` +
      "Nous suivons la situation avec le transporteur et revenons vers vous dès que nous avons une nouvelle heure d'arrivée.";
  return `Objet : livraison ${id}\n\nBonjour,\n\n${corps}\n\nToutes nos excuses pour la gêne occasionnée.\n\nCordialement,\nService exploitation`;
}
