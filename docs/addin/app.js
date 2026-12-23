// Volet « Assistant Planning » : analyse en direct, cartes de décision, questions.
/* global Office, Excel */
import { analyser, excelVersDate, formatDate, messageClient, prochainId } from "./regles.js";
import { ClasseurDemo } from "./classeur-demo.js";
import { ClasseurExcel } from "./classeur-excel.js";
import { contexte, demander, demanderEnFile, validerActions, raisonsRefus, reglages } from "./ia.js";

const PAUSE_MS = 450;          // laisse le temps de voir la cellule changer
const CARTES_VISIBLES = 3;     // les autres points restent repliés (non intrusif)
const LIBELLES = { "ID_Expédition": "numéro d'expédition", "Date_Heure_Prévue": "date prévue",
                   Email_Contact: "email", "Priorité": "priorité", Statut: "statut",
                   Client: "client", Transporteur: "transporteur" };
const ICONES = {
  ok: '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8.5l3.2 3.2L13 5"/></svg>',
  attente: '<svg width="12" height="12" viewBox="0 0 16 16"><circle cx="8" cy="8" r="6" fill="none" stroke="currentColor" stroke-width="2" stroke-dasharray="26 12"/></svg>',
  chevron: '<svg width="10" height="10" viewBox="0 0 10 10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M3.5 2l3 3-3 3"/></svg>',
};

const $ = (s) => document.querySelector(s);
const fil = $("#fil");
const pause = (ms) => new Promise((r) => setTimeout(r, ms));
let classeur, resultat = null, enCours = false, selectionLibre = null;

// Crée un élément ; les textes passent par textContent (jamais d'HTML venant du classeur).
function el(tag, props = {}, ...enfants) {
  const e = Object.assign(document.createElement(tag), props);
  e.append(...enfants.filter((x) => x !== null && x !== undefined && x !== false));
  return e;
}
const ajouter = (e) => { fil.append(e); e.scrollIntoView({ block: "nearest", behavior: "smooth" }); return e; };
const dire = (texte, classe = "") => ajouter(el("p", { className: `msg ${classe}`, textContent: texte }));
const duree = (min) => (min >= 60 ? `${Math.floor(min / 60)} h${min % 60 ? ` ${String(min % 60).padStart(2, "0")}` : ""}` : `${min} min`);

function lienCellule(ligne, col) {
  return el("button", { type: "button", className: "lien", textContent: classeur.adresse(ligne, col),
                        onclick: () => classeur.selectionner(ligne, col) });
}

// ---------- Analyse en direct ----------
async function lancerAnalyse() {
  if (enCours) return;
  enCours = true;
  $("#btn-analyser").disabled = true;
  $("#bilan").hidden = true;
  fil.replaceChildren(el("p", { className: "reflexion", textContent: "Lecture du planning…" }));
  try {
    const donnees = await classeur.lire();
    fil.replaceChildren();
    if (!donnees) {
      dire("La feuille active est vide — ouvre ton planning (ou n'importe quel tableau), puis relance l'analyse.", "erreur");
      return;
    }
    resultat = analyser(donnees.entetes, donnees.lignes, new Date());
    if (resultat.erreur) return void dire(
      `J'ai lu le tableau (${donnees.lignes.length} ligne(s)) — ce n'est pas un planning de livraisons, mais tu peux me poser des questions ou me demander d'écrire dedans.`);

    const cartes = resultat.problemes.filter((p) => p.type !== "H2");
    const resume = el("p", { className: "msg" }, "J'ai lu ", el("strong", { textContent: `${resultat.kpi.total} livraisons` }), ". ",
      cartes.length ? el("strong", { textContent: `${cartes.length} point${cartes.length > 1 ? "s" : ""}` }) : "Rien d'urgent",
      cartes.length ? (cartes.length > 1 ? " attendent ta décision." : " attend ta décision.") : " à signaler.");
    ajouter(resume);
    // Les cartes d'alerte d'abord : une carte de correction en attente ne doit pas les masquer.
    if (resultat.problemes.length) dire("Voici ce qui demande ton attention, du plus urgent au moins urgent :");
    afficherCartes(resultat.problemes);
    // Les corrections ne partent plus toutes seules : carte de confirmation d'abord,
    // puis « Annuler » possible (snapshots par cellule), comme toute autre modification.
    if (resultat.corrections.length) {
      if (await confirmerCorrections(resultat.corrections)) await corrigerEnDirect(resultat.corrections);
    } else {
      await corrigerEnDirect([]);
    }
  } catch (e) {
    fil.replaceChildren();
    dire(`Excel n'a pas répondu (${e.message}). Relance l'analyse avec le bouton en haut.`, "erreur");
  } finally {
    enCours = false;
    $("#btn-analyser").disabled = false;
  }
}

// Vrai n° de ligne Excel pour les cartes : les livraisons numérotent en
// « ligne de tableau » (en-tête = 1), pas en ligne Excel (titre éventuel + en-tête).
const numLigne = (l) => (classeur?.origine?.ligne ?? 0) + l;

// Un sériel Excel (46379.8125) affiché tel quel dans une carte serait incompréhensible.
const afficherValeur = (v) =>
  typeof v === "number" && v > 30000 && v < 80000 ? formatDate(excelVersDate(v)) : v;

// Carte de confirmation des corrections auto : liste réelle cellule par cellule.
function confirmerCorrections(corrections) {
  const lignes = corrections.slice(0, 8).map((c) =>
    `${classeur.adresse(c.ligne, c.col) ?? `ligne ${numLigne(c.ligne)}`} : « ${afficherValeur(c.avant)} » → « ${afficherValeur(c.apres)} »`);
  const c = carte({ ton: "question", titre: `${corrections.length} correction${corrections.length > 1 ? "s" : ""} proposée${corrections.length > 1 ? "s" : ""}` },
    ...lignes.map((d) => el("p", { className: "dim", textContent: `• ${d}` })),
    corrections.length > 8 ? el("p", { className: "dim", textContent: `… et ${corrections.length - 8} autres` }) : null);
  ajouter(c);
  const feuille = classeur.cible; // la proposition vise cette feuille, pas celle affichée plus tard
  return new Promise((res) => {
    const fermer = (ok, msg) => { terminer(c, msg); res(ok); };
    c.append(el("div", { className: "actions" },
      btn("Appliquer", () => {
        if (classeur.cible !== feuille) { dire(`Tu as changé de feuille — cette proposition visait « ${feuille} ».`, "erreur"); return fermer(false); }
        c.querySelectorAll("button, input").forEach((b) => (b.disabled = true));
        res(true);
      }, "pri"),
      btn("Ignorer", () => fermer(false, "D'accord, je ne corrige rien."), "discret")));
  });
}

// Bloc repliable « Travaille depuis X s » puis « A travaillé X s +N », comme dans Devin.
async function corrigerEnDirect(corrections) {
  const debut = Date.now();
  const titre = el("span", { textContent: "Travaille depuis 0 s" });
  const ajouts = el("span", { className: "ajouts" });
  const bloc = el("div", { className: "etapes" });
  const details = ajouter(el("details", { className: "travail", open: true },
    el("summary", {}, el("span", { innerHTML: ICONES.chevron }), titre, ajouts), bloc));
  const reflexion = ajouter(el("p", { className: "reflexion", textContent: "Réflexion…" }));
  const chrono = setInterval(() => (titre.textContent = `Travaille depuis ${Math.round((Date.now() - debut) / 1000)} s`), 1000);
  const etape = (texte, ...apres) => {
    const e = el("div", { className: "etape en-cours" }, el("span", { innerHTML: ICONES.attente }), el("span", {}, texte, ...apres));
    bloc.append(e);
    return { fini: () => { e.className = "etape"; e.firstChild.innerHTML = ICONES.ok; } };
  };
  const faits = [];
  try {
    await travailler(corrections, etape, faits);
  } finally {
    clearInterval(chrono);
    reflexion.remove();
    titre.textContent = `A travaillé ${Math.max(1, Math.round((Date.now() - debut) / 1000))} s`;
    if (corrections.length) ajouts.textContent = `+${corrections.length}`;
    details.open = false;
  }
  if (corrections.length) {
    $("#bilan-texte").replaceChildren(`${corrections.length} cellule${corrections.length > 1 ? "s" : ""} corrigée${corrections.length > 1 ? "s" : ""} `,
                                      el("b", { textContent: `+${corrections.length}` }));
    $("#btn-revoir").onclick = () => { details.open = true; details.scrollIntoView({ block: "start", behavior: "smooth" }); };
    $("#bilan").hidden = false;
  }
  // « Annuler » sur les corrections, comme sur toute modification de l'assistant.
  if (faits.length) {
    const c = carte({ ton: "info", compacte: true, titre: `${faits.length} correction${faits.length > 1 ? "s" : ""} appliquée${faits.length > 1 ? "s" : ""}` });
    ajouter(c);
    avecAnnulation(c, faits);
  }
}

async function travailler(corrections, etape, faits = []) {
  if (!corrections.length) etape("Aucune faute de saisie à corriger").fini();
  for (const c of corrections) {
    const texte = { "espaces en trop": "Espaces en trop supprimés",
                    "date tapée en texte": `Date « ${c.avant} » convertie en vraie date` }[c.raison]
                  ?? `« ${String(c.avant).trim()} » corrigé en « ${c.apres} »`;
    const e = etape(`${texte} : `, lienCellule(c.ligne, c.col));
    await classeur.selectionner(c.ligne, c.col);
    await classeur.marquer(c.ligne, c.col, "live");
    await pause(PAUSE_MS);
    const fait = await classeur.ecrire(c.ligne, c.col, c.apres, c.col === "Date_Heure_Prévue");
    if (fait) faits.push(fait);
    await classeur.marquer(c.ligne, c.col, "corrige");
    e.fini();
    setTimeout(() => classeur.marquer(c.ligne, c.col, null).catch(() => {}), 1500);
  }
  etape("Contrôle des retards, litiges et doublons").fini();
}

// ---------- Cartes de décision ----------
function carte({ ton, titre, texte, compacte = false }, ...contenu) {
  return el("article", { className: `carte ${ton}${compacte ? " compacte" : ""}` },
    el("h3", { textContent: titre }), texte ? el("p", { textContent: texte }) : null, ...contenu);
}

// Action à usage unique : désactive la carte au premier clic (évite les doubles écritures).
function terminer(c, message) {
  c.querySelectorAll("button:not(.lien), input").forEach((b) => (b.disabled = true));
  c.classList.add("faite");
  c.append(el("p", { className: "resultat", textContent: message }));
}

const btn = (texte, onclick, classe = "") => el("button", { type: "button", className: `btn ${classe}`, textContent: texte, onclick });
const voir = (p) => btn("Voir la ligne", () => classeur.selectionner(p.ligne, p.col));

function carteProbleme(p) {
  const l = p.liv;
  const quand = l._date ? formatDate(l._date) : "?";
  switch (p.type) {
    case "RETARD": {
      const c = carte({ ton: "alerte",
        titre: p.info.minutes > 0 ? `${p.id} a ${duree(p.info.minutes)} de retard` : `${p.id} est en retard`,
        texte: `${l.Client ?? "Le client"} attend sa livraison ${l.Transporteur ?? ""} prévue le ${quand}. Priorité ${String(l["Priorité"] ?? "?").toLowerCase()}.${l.Notes ? ` Note : « ${l.Notes} ».` : ""}` });
      const actions = el("div", { className: "actions" }, btn("Préparer le message", () => preparerMessage(c, l), "pri"));
      if (l.Statut !== "Retard") {
        actions.append(btn("Marquer en retard", async () => {
          terminer(c, `Statut de la ligne ${numLigne(p.ligne)} passé en « Retard ».`);
          const fait = await ecrireEnDirect(p.ligne, "Statut", "Retard");
          if (fait) avecAnnulation(c, [fait]);
        }));
      }
      actions.append(voir(p), btn("Plus tard", () => c.remove(), "discret"));
      c.append(actions);
      return c;
    }
    case "LITIGE": {
      const c = carte({ ton: "alerte", titre: `${p.id} : litige en cours`,
        texte: `${l.Client ?? "?"}, transporteur ${l.Transporteur ?? "?"}.${l.Notes ? ` Note : « ${l.Notes} ».` : ""} Pense aux photos, au BL et aux réserves.` });
      c.append(el("div", { className: "actions" }, btn("Préparer le message", () => preparerMessage(c, l), "pri"), voir(p),
                  btn("Plus tard", () => c.remove(), "discret")));
      return c;
    }
    case "H2":
      return carte({ ton: "info", compacte: true, titre: `${p.id} arrive dans ${duree(p.info.minutes)}`,
        texte: `${l.Client ?? "?"} avec ${l.Transporteur ?? "?"}. Vérifie que le chauffeur est en route.` },
        el("div", { className: "actions" }, voir(p)));
    case "DOUBLON":
      return carteDoublon(p);
    default: {
      const textes = {
        VIDE: [`Ligne ${numLigne(p.ligne)} : ${LIBELLES[p.col] ?? p.col} manquant`, "Sans cette information, je ne peux pas suivre la livraison."],
        EMAIL: [`Ligne ${numLigne(p.ligne)} : email incorrect`, `« ${l.Email_Contact} » n'est pas une adresse valide.`],
        VALEUR: [`Ligne ${numLigne(p.ligne)} : ${LIBELLES[p.col] ?? p.col} inconnu`, `« ${l[p.col]} » ne fait pas partie des choix : ${p.info.choix?.join(", ")}.`],
        DATE: [`Ligne ${numLigne(p.ligne)} : date illisible`, `« ${l["Date_Heure_Prévue"]} » : écris-la sous la forme 22/12/2026 14:30.`],
      };
      const [titre, texte] = textes[p.type];
      return carte({ ton: "info", compacte: true, titre, texte }, el("div", { className: "actions" }, voir(p)));
    }
  }
}

function carteDoublon(p) {
  const tous = resultat.livraisons.map((l) => l["ID_Expédition"]);
  const nouveau = prochainId(tous);
  const nom = `doublon-${p.ligne}`;
  const choix = (valeur, texte, conseil, coche = false) => el("label", { className: "choix" },
    el("input", { type: "radio", name: nom, value: valeur, checked: coche }), el("span", { textContent: texte }),
    conseil ? el("small", { textContent: conseil }) : null);
  const c = carte({ ton: "question", titre: "Deux livraisons ont le même numéro",
    texte: `Les lignes ${p.info.lignes.join(" et ")} portent toutes ${p.info.lignes.length > 2 ? "" : "les deux "}${p.id}. Que veux-tu faire ?` },
    choix("renumeroter", `Renuméroter la ligne ${numLigne(p.ligne)} en ${nouveau}`, "conseillé", true),
    choix("laisser", "Laisser tel quel"),
    choix("autre", "Autre chose…"));
  c.append(el("div", { className: "actions" }, btn("Valider", async () => {
    const v = c.querySelector(`input[name="${nom}"]:checked`)?.value;
    if (v === "autre") return void $("#question").focus();
    if (v === "laisser") return terminer(c, "D'accord, je n'y touche pas.");
    terminer(c, `Ligne ${numLigne(p.ligne)} renumérotée en ${nouveau}.`);
    resultat.livraisons.push({ "ID_Expédition": nouveau }); // pour que le prochain doublon prenne le numéro suivant
    const fait = await ecrireEnDirect(p.ligne, "ID_Expédition", nouveau);
    if (fait) avecAnnulation(c, [fait]);
  }, "pri"), voir(p)));
  return c;
}

async function ecrireEnDirect(ligne, col, valeur) {
  try {
    await classeur.selectionner(ligne, col);
    await classeur.marquer(ligne, col, "live");
    await pause(PAUSE_MS);
    const fait = await classeur.ecrire(ligne, col, valeur);
    await classeur.marquer(ligne, col, "corrige");
    setTimeout(() => classeur.marquer(ligne, col, null).catch(() => {}), 1500);
    return fait; // { adresse, snap } → le bouton « Annuler » de la carte
  } catch (e) {
    dire(`Je n'ai pas pu modifier ${classeur.adresse(ligne, col)} (${e.message}).`, "erreur");
    return null;
  }
}

function preparerMessage(c, liv) {
  if (c.querySelector(".message-client")) return;
  const texte = el("textarea", { className: "message-client", value: messageClient(liv), ariaLabel: "Message au client" });
  const copier = btn("Copier", async () => {
    try { await navigator.clipboard.writeText(texte.value); }
    catch { texte.select(); document.execCommand("copy"); } // presse-papiers bloqué dans certains volets Office
    copier.textContent = "Copié";
  }, "pri");
  const sujet = encodeURIComponent(texte.value.split("\n")[0].replace(/^Objet : /, ""));
  const corps = encodeURIComponent(texte.value.split("\n").slice(2).join("\n"));
  const mail = el("a", { className: "btn", textContent: "Ouvrir ma messagerie", target: "_blank",
                         href: `mailto:${liv.Email_Contact ?? ""}?subject=${sujet}&body=${corps}` });
  c.querySelector(".actions").before(texte, el("div", { className: "actions", style: "margin-bottom:8px" }, copier, mail));
}

function afficherCartes(problemes) {
  const cartes = problemes.map(carteProbleme);
  cartes.slice(0, CARTES_VISIBLES).forEach(ajouter);
  const reste = cartes.slice(CARTES_VISIBLES);
  if (!reste.length) return;
  const plus = ajouter(btn(`Afficher ${reste.length} autre${reste.length > 1 ? "s" : ""} point${reste.length > 1 ? "s" : ""}`, () => {
    plus.replaceWith(...reste);
  }, "plus"));
}

// ---------- Menu + et commandes / ----------
function messageRetard() {
  const p = resultat?.problemes.find((x) => x.type === "RETARD");
  if (!p) return void dire("Aucun retard en cours. Relance l'analyse avec le bouton ↻ pour en être sûr.");
  const c = carte({ ton: "question", titre: `Message pour ${p.liv.Client ?? "le client"} (${p.id})` },
                  el("div", { className: "actions" }));
  ajouter(c);
  preparerMessage(c, p.liv);
}

async function joindreSelection() {
  try {
    const sel = await classeur.lireSelection();
    if (sel) { majJointure(sel); $("#question").focus(); }
    else dire("Sélectionne d'abord des cellules dans le planning, puis réessaie.");
  } catch (e) {
    dire(`Je n'ai pas pu lire la sélection (${e.message}).`, "erreur");
  }
}

const ACTIONS = [
  { label: "Joindre la sélection", desc: "Envoie les cellules choisies à l'IA", run: joindreSelection },
  { label: "Relancer l'analyse", desc: "Relit le planning", run: () => lancerAnalyse() },
  { label: "Améliorer le tableau", desc: "Couleurs des statuts, colonnes ajustées", run: () => repondre("améliore le tableau") },
  { label: "Préparer un message client", desc: "Pour le retard le plus urgent", run: messageRetard },
  { label: "Réglages de l'IA", desc: "Clé Gemini, modèle", run: () => ouvrirReglages() },
  { label: () => (autonome ? "Mode autonome : activé" : "Mode autonome : désactivé"),
    desc: "L'IA enchaîne sans te demander à chaque étape (« Tout annuler » reste dispo)",
    run: () => { autonome = !autonome; dire(autonome ? "Mode autonome activé : je n'afficherai plus de carte de confirmation, juste « Tout annuler » à la fin." : "Mode autonome désactivé : je te demanderai avant chaque modification."); } },
];
const COMMANDES = ["resume", "retards", "transporteur", "style", "analyse"].map((c) => ({
  label: `/${c}`,
  desc: {
    resume: "Résumé du jour", retards: "Liste les retards en cours",
    transporteur: "Le moins ponctuel", style: "Améliorer le tableau", analyse: "Relit le planning",
  }[c],
  run: {
    resume: () => repondre("Résumé du jour"),
    retards: () => repondre("Liste les retards en cours"),
    transporteur: () => repondre("Quel transporteur est le moins ponctuel ?"),
    style: () => repondre("améliore le tableau"),
    analyse: () => lancerAnalyse(),
  }[c],
}));

let fermeMenu = () => {};
function montrerMenu(items) {
  fermeMenu();
  const menu = $("#menu-actions");
  menu.replaceChildren(...items.map((it) => el("button", {
    type: "button", className: "menu-item",
    onclick: () => { fermeMenu(); $("#question").value = ""; it.run(); },
  }, el("span", { textContent: typeof it.label === "function" ? it.label() : it.label }), it.desc ? el("small", { textContent: it.desc }) : null)));
  menu.hidden = false;
  $("#btn-plus").setAttribute("aria-expanded", "true");
  const clic = (e) => {
    if (menu.contains(e.target) || e.target.closest("#btn-plus")) return;
    fermeMenu();
  };
  document.addEventListener("click", clic);
  fermeMenu = () => {
    menu.hidden = true;
    $("#btn-plus").setAttribute("aria-expanded", "false");
    document.removeEventListener("click", clic);
    fermeMenu = () => {};
  };
}

// ---------- Sélection jointe (comme « Add context » de Devin) ----------
function majJointure(sel) {
  selectionLibre = sel;
  const j = $("#jointure");
  if (!sel) { j.hidden = true; return; }
  const n = sel.valeurs.length * (sel.valeurs[0]?.length ?? 0) || 1;
  $("#jointure-txt").textContent = `${sel.adresse} · ${n} cellule${n > 1 ? "s" : ""}`;
  j.hidden = false;
}

// Contexte additionnel pour l'IA : les cellules jointes, plafonné à 60 lignes.
function ctxSelection() {
  if (!selectionLibre) return "";
  const lignes = selectionLibre.valeurs.slice(0, 60).map((r) => r.map((v) => v ?? "").join(" ; ")).join("\n");
  return `\nSélection jointe (${selectionLibre.adresse}) :\n${lignes}`;
}

// ---------- Pièces jointes (images → vision Gemini ; textes → contexte) ----------
const piecesJointes = [];

async function joindreFichier(f) {
  const lire = (as) => new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = rej;
    as === "text" ? r.readAsText(f) : r.readAsDataURL(f);
  });
  if (f.type.startsWith("image/")) {
    if (f.size > 4 * 1024 * 1024) return dire(`« ${f.name} » est trop lourd pour l'IA (max 4 Mo).`);
    const b64 = (await lire("dataURL")).split(",")[1];
    piecesJointes.push({ nom: f.name, mime: f.type, data: b64 });
  } else if (f.type.startsWith("text/") || /\.(csv|md|json|log|txt)$/i.test(f.name)) {
    if (f.size > 100 * 1024) return dire(`« ${f.name} » est trop lourd (max 100 Ko de texte).`);
    piecesJointes.push({ nom: f.name, texte: (await lire("text")).slice(0, 10000) });
  } else {
    return dire(`« ${f.name} » : format non pris en charge — images, .txt, .csv, .md, .json.`);
  }
  rendrePieces();
}

function rendrePieces() {
  const boite = $("#pieces");
  boite.replaceChildren(...piecesJointes.map((p, i) => el("span", { className: "chip" },
    el("span", { textContent: `${p.mime ? "image" : "texte"} · ${p.nom}` }),
    el("button", { type: "button", ariaLabel: `Retirer ${p.nom}`, textContent: "×",
                   onclick: () => { piecesJointes.splice(i, 1); rendrePieces(); } }))));
  boite.hidden = !piecesJointes.length;
}

// Contexte texte des fichiers joints (les images partent en parts séparées).
const ctxPiecesTexte = (liste) =>
  liste.filter((p) => p.texte).map((p) => `\nFichier joint « ${p.nom} » :\n${p.texte}`).join("");

// Clic droit dans Excel → « Envoyer à l'assistant » (ExecuteFunction du manifeste).
// Même runtime partagé que le volet : s'il est ouvert on appelle directement,
// sinon on dépose en localStorage pour le prochain démarrage.
async function envoyerSelection(event) {
  try {
    let envoi = null;
    await Excel.run(async (ctx) => {
      const r = ctx.workbook.getSelectedRange();
      r.load("address,values");
      await ctx.sync();
      envoi = { adresse: r.address.split("!").pop(), valeurs: r.values };
    });
    // D'abord en localStorage : survit si le volet est fermé ou la page en cache.
    if (envoi) localStorage.setItem("assistant.envoi", JSON.stringify(envoi));
    window.recevoirEnvoi?.(envoi);
    await Office.addin.showAsTaskpane();
  } catch { /* le clic droit n'offre pas de retour visuel : échec silencieux */ }
  finally {
    event.completed();
  }
}

// ---------- Actions proposées par l'IA ----------
// Index de colonne relatif à la plage, pour tri/filtre (0 = 1re colonne de la plage).
function cleColonne(plage, colonne) {
  const num = (c) => [...c].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const debut = num(plage.split(":")[0].match(/^[A-Z]+/i)?.[0] ?? "") - 1;
  const abs = (classeur.origine?.col ?? 0) + classeur.entetes.indexOf(colonne);
  const cle = abs - debut;
  if (!Number.isFinite(cle) || cle < 0 || classeur.entetes.indexOf(colonne) < 0) {
    throw new Error(`colonne « ${colonne} » hors de la plage ${plage}`);
  }
  return cle;
}

// Une action couleur/plage renvoie plusieurs snapshots (un par cellule) : on aplatit.
async function appliquerAction(a) {
  switch (a.type) {
    case "couleur": return classeur.colorerPlage(a.plage, a);
    case "ecrire": {
      if (a.plage) return classeur.ecrirePlage(a.plage, a.valeur);
      return { adresse: a.adresse, snap: await classeur.ecrireAdresse(a.adresse, a.valeur) };
    }
    case "formule":
      return { adresse: a.adresse, snap: await classeur.ecrireAdresse(a.adresse, a.formule, true) };
    case "tri": return classeur.trier(a.plage, cleColonne(a.plage, a.colonne), /d/i.test(a.sens ?? ""));
    case "filtre": return classeur.filtrer(a.plage, cleColonne(a.plage, a.colonne), String(a.choix).split(";"));
    case "tableau": return classeur.tableau(a.plage, a.nom);
    case "validation": return classeur.validerListe(a.plage, a.choix);
    case "commentaire": return classeur.commenter(a.adresse, a.texte);
    case "graphique": return classeur.grapher(a.plage, a.variante, a.titre);
    case "figer": return classeur.figer(a.lignes, a.colonnes);
    case "feuille": return classeur.creerFeuille(a.nom, a.contenu);
    default: throw new Error(`action « ${a.type} » inconnue`);
  }
}

// Relit ce qu'on vient d'écrire : écriture enregistrée ≠ écriture vérifiée.
// valueTypes « Error » = formule bien écrite mais affichée #NAME?/#REF!.
// Seules les écritures de cellule sont vérifiables en relecture.
async function verifierAction(a) {
  if (!["ecrire", "formule"].includes(a.type) || a.plage) return true;
  const lu = await classeur.lireAdresse(a.adresse);
  if (lu.erreur) return false;
  const attendu = String(a.type === "formule" ? a.formule : a.valeur);
  // Texte échappé par ' : Excel peut relire « +33 » ou « '+33 » — les deux sont acceptés.
  return [lu.formule, lu.valeur].map(String).some((v) => v === attendu || v === `'${attendu}`);
}

// Tout est annulable désormais : cellules (snapshots) et structures ({ defaire }).
const NON_ANNULABLE = new Set();

// La carte dit toujours la VÉRITÉ (cible : « ancien » → « nouveau ») ;
// l'explication de l'IA est affichée en dessous, jamais à la place.
async function decrire(a) {
  const ou = a.adresse ?? "cellule inconnue";
  let verite;
  switch (a.type) {
    case "couleur":
      verite = `${a.plage} : colorer le fond en ${a.fond ?? "—"}${a.encre ? `, texte ${a.encre}` : ""}${a.gras !== undefined ? `, gras ${a.gras ? "oui" : "non"}` : ""}`;
      break;
    case "tri": verite = `${a.plage} : trier par « ${a.colonne} » (${a.sens ?? "croissant"})`; break;
    case "filtre": verite = `${a.plage} : filtrer « ${a.colonne} » = ${a.choix}`; break;
    case "tableau": verite = `${a.plage} : transformer en tableau Excel${a.nom ? ` nommé « ${a.nom} »` : ""}`; break;
    case "validation": verite = `${a.plage} : liste déroulante [${a.choix}]`; break;
    case "commentaire": verite = `${ou} : commentaire « ${a.texte} »`; break;
    case "graphique": verite = `graphique ${a.variante ?? "colonnes"} sur ${a.plage}${a.titre ? ` (« ${a.titre} »)` : ""}`; break;
    case "figer": verite = `figer ${a.lignes} ligne(s) et ${a.colonnes} colonne(s)`; break;
    case "feuille": verite = a.contenu
      ? `créer la feuille « ${a.nom} » avec un tableau de ${String(a.contenu).split("\n").length} lignes`
      : `créer la feuille vide « ${a.nom} »`; break;
    case "ecrire":
      verite = a.plage ? `${a.plage} : écrire « ${a.valeur} » dans chaque cellule` : await decrireCellule(ou, `« ${a.valeur} »`);
      break;
    case "formule": verite = await decrireCellule(ou, `formule ${a.formule}`); break;
    default: verite = `${ou} : ${a.type}`;
  }
  const suite = `${verite}${NON_ANNULABLE.has(a.type) ? " — non annulable" : ""}`;
  return a.explication ? `${suite} — ${a.explication}` : suite;
}

async function decrireCellule(ou, apres) {
  const lu = await classeur.lireAdresse(ou).catch(() => null);
  const avant = lu && lu.formule !== undefined && lu.formule !== "" ? `« ${lu.formule} »` : "(vide)";
  return `${ou} : ${avant} → ${apres}`;
}

// Carte de confirmation, comme sur Devin : rien n'est écrit sans un clic.
// Renvoie une Promise<bool> : true si l'utilisateur a validé.
async function confirmerActions(actions) {
  const lignes = await Promise.all(actions.map(decrire));
  const c = carte({ ton: "question", titre: `Modification${actions.length > 1 ? "s" : ""} proposée${actions.length > 1 ? "s" : ""}` },
    ...lignes.map((d) => el("p", { className: "dim", textContent: `• ${d}` })));
  ajouter(c);
  const feuille = classeur.cible; // la proposition vise cette feuille, pas celle affichée plus tard
  return new Promise((res) => {
    const fermer = (ok, msg) => { terminer(c, msg); res(ok); };
    c.append(el("div", { className: "actions" },
      btn("Appliquer", () => {
        if (classeur.cible !== feuille) { dire(`Tu as changé de feuille — cette proposition visait « ${feuille} ».`, "erreur"); return fermer(false); }
        c.querySelectorAll("button, input").forEach((b) => (b.disabled = true)); // anti double-clic
        res(true); // la carte reste visible pendant l'exécution, verrouillée
      }, "pri"),
      btn("Refuser", () => fermer(false, "D'accord, rien n'est modifié."), "discret")));
  });
}

// Exécute une vague d'actions avec étapes visibles ; empile les snapshots pour « Tout annuler ».
async function executerEtVerifier(actions, pile) {
  const bloc = ajouter(el("div", { className: "etapes-mini" }));
  const bilan = [];
  for (const a of actions) {
    const desc = await decrire(a);
    const ligne = el("p", { className: "dim", textContent: `→ ${desc}` });
    bloc.append(ligne);
    try {
      pile.push(...[].concat(await appliquerAction(a)));
      const ok = await verifierAction(a);
      ligne.textContent = `${ok ? "✓" : "⚠"} ${desc}${ok ? "" : " — écrit mais non vérifié (formule en erreur ?)"}`;
      bilan.push({ ok, desc });
    } catch (e) {
      ligne.textContent = `✗ ${desc} — ${e.message}`;
      bilan.push({ ok: false, desc: `${desc} (${e.message})` });
    }
  }
  return bilan;
}

// Bouton de retour en arrière : restaure les snapshots dans l'ORDRE INVERSE
// (deux actions sur la même cellule → on retombe sur la vraie valeur d'origine).
function avecAnnulation(c, faits, label = "Annuler") {
  const annuler = btn(label, async () => {
    annuler.disabled = true;
    let echecs = 0;
    for (const f of [...faits].reverse()) {
      try {
        // {defaire} : actions de structure (tri, tableau, feuille…) ; {adresse,snap} : cellules.
        if (f.defaire) await f.defaire();
        else await classeur.restaurerAdresse(f.adresse, f.snap);
      } catch { echecs++; }
    }
    dire(echecs ? `${echecs} restauration(s) ont échoué — vérifie le tableau.`
                : "Retour en arrière : formules, valeurs et couleurs restaurées.");
  }, "discret");
  c.append(annuler);
}

// ---------- Boucle agent ----------
// observe → propose → confirmation → exécute → vérifie → itère (max 5).
const TOURS_MAX = 5;
let autonome = false;                 // désactivé par défaut : rien sans confirmation
let enMission = false;                // un changement d'onglet pendant une mission est ignoré
const historique = [];                // mémoire courte : derniers échanges

// Relit le planning sans rien corriger : l'IA raisonne sur l'état réel, pas sur un souvenir.
// nom = feuille épinglée (pendant une mission) ; sinon la feuille active.
let brut = null; // dernier tableau lu, même si ce n'est pas un planning

async function relirePlanning(nom = null) {
  const d = await classeur.lire(nom).catch(() => null);
  brut = d;
  try { resultat = d ? analyser(d.entetes, d.lignes, new Date()) : null; } catch { resultat = null; }
  return resultat;
}

// Changement de feuille : l'assistant suit — il relit le nouveau tableau et le dit.
async function surNouvelleFeuille() {
  if (enMission) return; // la mission reste épinglée sur sa feuille de départ
  const frais = await relirePlanning();
  const nom = classeur.nomFeuille ?? "cette feuille";
  if (!frais) return void dire(`Feuille « ${nom} » : vide ou illisible — je n'y vois rien à analyser.`);
  if (frais.erreur) return void dire(`Feuille « ${nom} » : tableau de ${brut?.lignes?.length ?? 0} ligne(s) lu — pas un planning de livraisons, mais je peux quand même y répondre et écrire dedans.`);
  dire(`Je suis maintenant sur « ${nom} » : ${frais.kpi.total} ligne(s) lue(s). Pose ta question.`);
}

const formaterJournal = (j) => j.length ? "\nJournal de la mission :\n" + j.map((e) =>
  `Étape ${e.tour} : ` + (e.bilan.map((b) => `${b.ok ? "ok" : "ÉCHEC"} ${b.desc}`).join(" ; ") || "aucune action") +
  (e.refusees?.length ? ` ; refusées : ${e.refusees.join(", ")}` : "")).join("\n") : "";

const memoire = () => historique.length ? "\nÉchanges récents :\n" +
  historique.slice(-6).map((e) => `« ${e.q} » → ${e.r}`).join("\n") : "";

function finir(reponse, pile, demande) {
  if (reponse) dire(reponse.replace(/\*\*/g, ""));
  if (demande) historique.push({ q: demande, r: (reponse ?? "").slice(0, 150) + (pile.length ? ` (${pile.length} modif. appliquées)` : "") });
  if (!pile.length) return;
  pile.montree = true; // la carte annulation ne doit pas être affichée deux fois (finally de mission)
  const c = carte({ ton: "info", titre: `${pile.length} modification${pile.length > 1 ? "s" : ""} faite${pile.length > 1 ? "s" : ""} pendant cette mission`, compacte: true });
  ajouter(c);
  avecAnnulation(c, pile, "Tout annuler");
}

async function mission(demande) {
  const journal = [], pile = [];
  const attachees = piecesJointes.splice(0); // images : envoyées au premier appel seulement
  const ctxFichiers = ctxPiecesTexte(attachees);
  rendrePieces();
  let attente = ajouter(el("p", { className: "reflexion", textContent: "En attente…" }));
  enMission = true;
  try {
    let feuilleMission = null; // feuille de départ : la mission n'y dévie pas si l'utilisateur change d'onglet
    for (let tour = 1; tour <= TOURS_MAX; tour++) {
      const frais = await relirePlanning(feuilleMission);
      feuilleMission = classeur.cible;
      const ctxBase = classeur.t ? contexte(classeur.t, frais) : null;
      if (!ctxBase) { attente.remove(); return finir("La feuille active est vide — rien à analyser.", pile, demande); }
      let r;
      try {
        r = await demanderEnFile(() => {
          attente.textContent = `Réflexion… (étape ${tour}/${TOURS_MAX})`;
          return demander(demande, ctxBase + ctxSelection() + memoire() + ctxFichiers + formaterJournal(journal),
                          reglages.cle, reglages.modele, tour === 1 ? attachees.filter((p) => p.mime) : [], reglages.vitesse);
        });
      } finally {
        attente.remove(); // sinon « Réflexion… » reste affiché pour toujours en cas d'erreur
      }
      const { valides, refusees } = validerActions(r.actions);
      // Mode autonome : jamais d'écrasement de formule sans confirmation humaine.
      if (autonome) {
        for (let i = valides.length - 1; i >= 0; i--) {
          const a = valides[i];
          if (!["ecrire", "formule"].includes(a.type)) continue;
          const toucheFormule = a.plage
            ? await classeur.plageAFormule(a.plage).catch(() => false)
            : (await classeur.lireAdresse(a.adresse).catch(() => null))?.formule?.startsWith?.("=");
          if (toucheFormule) {
            raisonsRefus.set(a, "la cellule contient une formule — le mode autonome ne l'écrase pas");
            valides.splice(i, 1); refusees.push(a);
          }
        }
      }
      if (refusees.length) refusees.forEach((a) => dire(`Action « ${a?.type ?? "?"} » refusée : ${raisonsRefus.get(a) ?? "invalide"}.`));
      if (!valides.length && !refusees.length) return finir(r.reponse, pile, demande);
      if (valides.length) {
        // Mode autonome : pas de carte de confirmation — tout est exécuté puis affiché avec « Tout annuler ».
        if (!autonome && !(await confirmerActions(valides))) return finir("Mission arrêtée.", pile, demande);
        const bilan = await executerEtVerifier(valides, pile);
        journal.push({ tour, bilan, refusees: refusees.map((a) => `${a?.type} (${raisonsRefus.get(a) ?? "invalide"})`) });
        if (r.termine && !refusees.length && bilan.every((b) => b.ok)) return finir(r.reponse, pile, demande);
      } else {
        journal.push({ tour, bilan: [], refusees: refusees.map((a) => `${a?.type} (${raisonsRefus.get(a) ?? "invalide"})`) });
        // Des refus + « termine » : l'IA déclare fini alors que rien n'est passé — elle revoit son erreur au tour suivant.
        if (r.termine && !refusees.length) return finir(r.reponse, pile, demande);
      }
      // Narration à chaque étape INTERMÉDIAIRE seulement — la dernière passe par finir (sinon doublon).
      if (r.reponse) dire(r.reponse);
      attente = ajouter(el("p", { className: "reflexion", textContent: "Réflexion…" }));
    }
    return finir("J'ai fait 5 étapes sans tout terminer — vérifie le résultat.", pile, demande);
  } finally {
    enMission = false;
    // Plantage en cours de mission (Google coupé, erreur Excel…) : ce qui est déjà
    // appliqué doit pouvoir s'annuler — la carte « Tout annuler » apparaît quand même.
    if (pile.length && !pile.montree) {
      const c = carte({ ton: "info", titre: `${pile.length} modification(s) faite(s) avant l'erreur`, compacte: true });
      ajouter(c);
      avecAnnulation(c, pile, "Tout annuler");
    }
  }
}

// ---------- Carte « colorer la sélection » ----------
// « mets la cellule en bleu » avec une plage jointe → colorer toute la plage.
const COULEURS = { bleu: "#BDD7EE", rouge: "#FFC7CE", vert: "#C6EFCE", jaune: "#FFEB9C",
                   orange: "#F8CBAD", violet: "#D8B5F0", rose: "#FFC7E1", gris: "#D9D9D9",
                   turquoise: "#BDEBE7", marron: "#C5A687", blanc: "#FFFFFF", noir: "#262626" };
const VERBE_COLORER = /colorie|colorer|colore|couleur/i;

function carteCouleurSiBesoin(q) {
  if (!selectionLibre) return false;
  const s = q.toLowerCase();
  const nom = Object.keys(COULEURS).find((c) => new RegExp(`\\b${c}`).test(s));
  // « mets en bleu » : verbe d'écriture + couleur ; « colorie la case » : verbe couleur seul.
  if (!(nom && INTENT_ECRIRE.test(s)) && !VERBE_COLORER.test(s)) return false;
  const plage = selectionLibre.adresse;
  const champ = el("input", { type: "text", className: "champ", value: nom ? COULEURS[nom] : "",
                              placeholder: "bleu, #BDD7EE…", ariaLabel: "Couleur à appliquer" });
  const c = carte({ ton: "question", titre: `Colorer ${plage}`,
    texte: `Toute la sélection (${plage}) sera colorée.` }, champ);
  c.append(el("div", { className: "actions" },
    btn("Colorer", async () => {
      const fond = COULEURS[champ.value.trim().toLowerCase()] ?? champ.value.trim();
      if (!/^#[0-9A-Fa-f]{6}$/.test(fond)) { champ.focus(); return dire(`« ${champ.value} » n'est pas une couleur reconnue — essaie un nom (bleu, rouge…) ou un code #AABBCC.`); }
      try {
        const faits = await classeur.colorerPlage(plage, { fond, encre: fond === "#262626" ? "#FFFFFF" : undefined });
        terminer(c, `${plage} coloré en ${fond}.`);
        avecAnnulation(c, faits);
      } catch (e) {
        dire(`Je n'ai pas pu colorer ${plage} (${e.message}).`, "erreur");
      }
    }, "pri"),
    btn("Non merci", () => terminer(c, "D'accord, rien n'est modifié."), "discret")));
  ajouter(c);
  champ.focus();
  return true;
}

// ---------- Filet de sécurité « écrire dans la sélection » ----------
// Si l'utilisateur demande une écriture et qu'une sélection est jointe, on
// affiche la carte d'écriture même sans réponse ACTION de l'IA (ou sans clé).
const INTENT_ECRIRE = /écri|ecri|mettre|mets?\b|modifi|change|note\b|marque|inscri|saisi|rempli/i;

function valeurDemandee(q) {
  const m = q.match(/[«"']([^«»"']+)[»"']/) ?? q.match(/\b(\d+[\d.,/:h-]*)\b/);
  return m?.[1]?.trim() ?? "";
}

function carteEcritureSiBesoin(q) {
  if (!selectionLibre || !INTENT_ECRIRE.test(q)) return false;
  const sel = selectionLibre;
  const premiere = String(sel.adresse).split(":")[0]; // multi-cellules : on n'écrit que la première
  const n = sel.valeurs.length * (sel.valeurs[0]?.length ?? 1);
  const champ = el("input", { type: "text", className: "champ", value: valeurDemandee(q),
                              placeholder: "Valeur à écrire", ariaLabel: `Valeur pour ${premiere}` });
  const c = carte({ ton: "question",
    titre: `Écrire dans ${premiere}`,
    texte: n > 1 ? `Ta sélection fait ${n} cellules.` : null }, champ);
  c.append(el("div", { className: "actions" },
    btn(`Écrire${n > 1 ? ` dans ${premiere}` : ""}`, async () => {
      if (!champ.value) return void champ.focus();
      try {
        const avant = await classeur.ecrireAdresse(premiere, champ.value);
        terminer(c, `« ${champ.value} » écrit en ${premiere}.`);
        avecAnnulation(c, [{ adresse: premiere, snap: avant }]);
      } catch (e) {
        dire(`Je n'ai pas pu écrire en ${premiere} (${e.message}).`, "erreur");
      }
    }, "pri"),
    ...(n > 1 ? [btn(`Écrire partout (${n} cellules)`, async () => {
      if (!champ.value) return void champ.focus();
      try {
        const faits = await classeur.ecrirePlage(sel.adresse, champ.value);
        terminer(c, `« ${champ.value} » écrit dans ${n} cellules (${sel.adresse}).`);
        avecAnnulation(c, faits);
      } catch (e) {
        dire(`Je n'ai pas pu écrire dans ${sel.adresse} (${e.message}).`, "erreur");
      }
    }, "discret")] : []),
    btn("Non merci", () => terminer(c, "D'accord, rien n'est modifié."), "discret")));
  ajouter(c);
  champ.focus();
  return true;
}

// ---------- Questions ----------
function reponseGuidee(q) {
  const k = resultat?.kpi;
  if (!k) return classeur?.t?.lettres?.length
    ? "J'ai lu le tableau de cette feuille — ce n'est pas un planning, mais pose-moi une question dessus (stats, tri, couleurs…)."
    : "Lance d'abord l'analyse avec le bouton en haut.";
  const s = q.toLowerCase();
  if (s.includes("transporteur") || s.includes("ponctuel")) {
    const liste = Object.entries(k.parTransporteur);
    if (!liste.length) return "Aucun transporteur n'a de retard en ce moment.";
    const max = liste[0][1], pires = liste.filter(([, n]) => n === max).map(([nom]) => nom);
    const r = `retard${max > 1 ? "s" : ""}`;
    return pires.length === 1 ? `${pires[0]} a le plus de retards en ce moment (${max}).`
      : `${pires.slice(0, -1).join(", ")} et ${pires.at(-1)} ont chacun ${max} ${r} en ce moment.`;
  }
  if (s.includes("retard")) {
    const rs = resultat.problemes.filter((p) => p.type === "RETARD");
    if (!rs.length) return "Aucun retard en ce moment.";
    return rs.map((p) => `${p.id} : ${duree(p.info.minutes)} de retard (${p.liv.Client ?? "?"})`).join(" · ");
  }
  if (s.includes("résumé") || s.includes("resume") || s.includes("bilan")) {
    return `${k.total} livraisons : ${k.livrees} livrées, ${k.retards} en retard, ${k.litiges} litige${k.litiges > 1 ? "s" : ""}. ` +
           `Ponctualité : ${k.otd ?? "pas encore calculable"}${k.otd !== null ? " %" : ""}.`;
  }
  return null;
}

// Question sur le style du tableau : on propose une vraie action au lieu d'un texte.
function repondreStyle(s) {
  if (!/(style|tableau|couleur|colorer|embelli|mise en forme|lisibil)/.test(s)) return false;
  const c = carte({ ton: "question", titre: "Améliorer le tableau",
    texte: "Je peux colorer la colonne Statut (retards en rouge, litiges en orange, livrés en vert), mettre « Critique » en gras rouge et ajuster la largeur des colonnes. Ça te va ?" });
  c.append(el("div", { className: "actions" },
    btn("Appliquer", async () => {
      terminer(c, "Mise en forme appliquée : couleurs des statuts, « Critique » en gras rouge, colonnes ajustées.");
      try {
        const fait = await classeur.mettreEnForme(resultat.livraisons.length);
        if (fait) avecAnnulation(c, [fait]);
      } catch (e) { dire(`Excel n'a pas pu appliquer la mise en forme (${e.message}).`, "erreur"); }
    }, "pri"),
    btn("Non merci", () => terminer(c, "D'accord, je ne touche à rien."), "discret")));
  ajouter(c);
  return true;
}

async function repondre(question) {
  dire(question, "moi");
  if (selectionLibre) dire(`↳ avec la sélection ${selectionLibre.adresse}`, "dim");
  const guidee = reponseGuidee(question);
  if (!reglages.cle) {
    // Sans IA : filet déterministe uniquement (cartes prêtes + réponses guidées).
    if (carteCouleurSiBesoin(question) || carteEcritureSiBesoin(question)) return;
    if (resultat?.kpi && repondreStyle(question.toLowerCase())) return;
    if (guidee) return void dire(guidee);
    const p = dire("Pour répondre aux questions libres, active l'IA dans les réglages. Sans IA, essaie les suggestions ci-dessous.");
    return void p.append(" ", el("button", { type: "button", className: "lien", textContent: "Ouvrir les réglages", onclick: ouvrirReglages }));
  }
  try {
    await mission(question); // l'IA voit la demande en premier : pas d'interception par mots-clés
  } catch (e) {
    dire(`IA indisponible : ${e.message}.${guidee ? ` ${guidee}` : ""}`, guidee ? "" : "erreur");
  }
}

// ---------- Réglages ----------
function majEtatIA() {
  const on = Boolean(reglages.cle);
  $("#etat-ia").classList.toggle("ia-on", on);
  $("#etat-ia span:last-child").textContent = on ? "IA connectée" : "Mode guidé";
}
function ouvrirReglages() {
  const f = $("#reglages");
  f.hidden = !f.hidden;
  $("#btn-reglages").setAttribute("aria-expanded", String(!f.hidden));
  if (!f.hidden) { $("#cle").value = reglages.cle; $("#modele").value = localStorage.getItem("assistant.modele") ?? ""; $("#vitesse").value = reglages.vitesse; $("#cle").focus(); }
}

function demarrer(dansExcel) {
  document.body.classList.toggle("demo", !dansExcel);
  classeur = dansExcel ? new ClasseurExcel() : new ClasseurDemo($("#feuille"));
  $("#jointure-x").onclick = () => majJointure(null);
  window.recevoirEnvoi = (envoi) => {
    localStorage.removeItem("assistant.envoi"); // consommé : ne pas le rejouer au prochain démarrage
    majJointure(envoi);
    dire(`Sélection ${envoi.adresse} reçue — que veux-tu que j'en fasse ?`);
    $("#question").focus();
  };
  if (dansExcel) {
    classeur.suivreSelection(majJointure);
    classeur.suivreFeuille?.(surNouvelleFeuille); // changement de feuille → relecture du nouveau tableau
    const enAttente = localStorage.getItem("assistant.envoi"); // clic droit pendant que le volet était fermé
    if (enAttente) { localStorage.removeItem("assistant.envoi"); window.recevoirEnvoi(JSON.parse(enAttente)); }
  } else {
    classeur.onSelection = majJointure;
  }
  $("#btn-analyser").onclick = lancerAnalyse;
  $("#btn-reglages").onclick = ouvrirReglages;
  $("#etat-ia").onclick = ouvrirReglages;
  const majBoutonTheme = () => ($("#btn-theme").ariaLabel = document.body.dataset.theme === "clair" ? "Passer en mode sombre" : "Passer en mode clair");
  $("#btn-theme").onclick = () => {
    document.body.dataset.theme = document.body.dataset.theme === "clair" ? "sombre" : "clair";
    localStorage.setItem("assistant.theme", document.body.dataset.theme);
    majBoutonTheme();
  };
  majBoutonTheme();
  $("#reglages").onsubmit = (e) => { e.preventDefault(); reglages.enregistrer($("#cle").value, $("#modele").value, $("#vitesse").value); majEtatIA(); ouvrirReglages(); };
  $("#btn-oublier").onclick = () => { reglages.enregistrer("", "", ""); majEtatIA(); ouvrirReglages(); };
  $("#btn-plus").onclick = () => ($("#menu-actions").hidden ? montrerMenu(ACTIONS) : fermeMenu());
  $("#btn-pj").onclick = () => $("#pj").click();
  $("#pj").onchange = async (e) => { for (const f of e.target.files) await joindreFichier(f); e.target.value = ""; };
  $("#question").addEventListener("input", () => {
    const v = $("#question").value;
    if (!v.startsWith("/")) return void fermeMenu();
    const liste = COMMANDES.filter((c) => c.label.startsWith(v.toLowerCase()));
    liste.length ? montrerMenu(liste) : fermeMenu();
  });
  $("#question").addEventListener("keydown", (e) => {
    if (e.key === "Escape") return void fermeMenu();
    if (e.key === "Enter" && !$("#menu-actions").hidden) {
      e.preventDefault();
      $("#menu-actions").querySelector("button")?.click();
    }
  });
  $("#composer").onsubmit = (e) => {
    e.preventDefault();
    const q = $("#question").value.trim();
    if (!q) return;
    if (q.startsWith("/")) { const b = $("#menu-actions").querySelector("button"); if (b) return void b.click(); }
    $("#question").value = "";
    repondre(q);
  };
  document.querySelectorAll(".puce").forEach((p) => (p.onclick = () => repondre(p.dataset.question)));
  majEtatIA();
  lancerAnalyse();
}

// Hors d'Excel (ou si office.js n'a pas pu se charger) : mode démo.
if (typeof Office === "undefined") demarrer(false);
else Office.onReady((info) => {
  // Enregistre la fonction appelée par le clic droit (runtime partagé).
  Office.actions?.associate?.("envoyerSelection", envoyerSelection);
  demarrer(info.host === Office.HostType.Excel);
});
