// Faux classeur pour le mode démo (page ouverte hors d'Excel). Même interface
// que ClasseurExcel ; dessine une grille façon Excel dans #feuille.
import { dateVersExcel, excelVersDate } from "./regles.js";

const ENTETES = ["ID_Expédition", "Client", "Transporteur", "Adresse_Livraison", "Date_Heure_Prévue",
                 "Statut", "Priorité", "Email_Contact", "Notes"];
const LARGEURS = [112, 124, 112, 176, 124, 84, 76, 190, 230];
const lettre = (i) => String.fromCharCode(65 + i);

function donnees(maintenant) {
  const base = new Date(maintenant);
  base.setMinutes(Math.floor(base.getMinutes() / 10) * 10, 0, 0);
  const a = (h) => dateVersExcel(new Date(base.getTime() + h * 3600000));
  const texte = (h) => {
    const d = new Date(base.getTime() + h * 3600000);
    const p = (n) => String(n).padStart(2, "0");
    return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}h${p(d.getMinutes())}`;
  };
  return [
    ["EXP-2026-014", "Auchan Retail", "Dachser", "Auchan Valenciennes (59)", a(-72), "Livré", "Normale", "dispatch@dachser.example", ""],
    ["EXP-2026-008", "Castorama", "XPO Logistics", "Castorama Douai (59)", a(-48), "Livré", "Normale", "tournee@xpo.example", ""],
    ["EXP-2026-004", "Amazon", "Chronopost", "Amazon Vélizy (78)", a(-26), "Livré", "Normale", "ops@chronopost.example", ""],
    ["EXP-2026-006", "Leroy Merlin", "Kuehne+Nagel", "Leroy Merlin Arras (62)", a(-8), "Litige", "Haute", "claims@kuehne-nagel.example", "Avarie constatée, réserves sur le BL"],
    ["EXP-2026-010", "Carrefour Market", "Heppner", "Carrefour Blois (41)", a(-5), "Retard", "Normale", "", ""],
    ["EXP-2026-003", "E.Leclerc", "Dachser", "Leclerc Melun (77)", a(-2), "En cours", "Haute", "dispatch@dachser.example", "Chauffeur injoignable depuis 10h"],
    ["EXP-2026-005", "Auchan Retail", "DB Schenker", "Auchan Calais (62)", a(-1), "Retard", "Critique", "planning@schenker.example", "Surgelés, chaîne du froid"],
    ["EXP-2026-007", "Decathlon", "GEODIS", "Decathlon Évry (91)", a(0.5), "En cours", "Critique", "exploitation@geodis.example", ""],
    ["EXP-2026-002", "Intermarché", "XPO Logistics", "Intermarché Lens (62)", a(1.5), "en cours", "Haute", "tournee@xpo.example", ""],
    ["EXP-2026-009", "Metro", "Dachser", "Metro Nanterre (92)", a(4), "Planifié", "Normale", "dispatch@dachser", ""],
    ["EXP-2026-013", "Amazon", "Chronopost", "Amazon Saran (45)", texte(5), "En cours", "Haute", "ops@chronopost.example", ""],
    ["EXP-2026-002", "Lidl", "XPO Logistics", "Lidl Arras (62)", a(6), "Planifié", " Normale", "tournee@xpo.example", "Saisi par l'équipe de nuit"],
    ["EXP-2026-001", "Carrefour Market", "GEODIS", "Carrefour Orléans (45)", a(8), "Planifié", "Normale", "exploitation@geodis.example", "Palettes frais"],
    ["EXP-2026-011", "Intermarché", "GEODIS", "Intermarché Béthune (62)", a(10), "Planifié", "Normale", "exploitation@geodis.example", ""],
    ["EXP-2026-015", "Decathlon", "DB Schenker", "Decathlon Créteil (94)", a(20), "Planifié", "Normale", "planning@schenker.example", "Livraison avant 10h"],
  ];
}

function afficher(v, col) {
  if (col === "Date_Heure_Prévue" && typeof v === "number") {
    const d = excelVersDate(v), p = (n) => String(n).padStart(2, "0");
    return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }
  return v ?? "";
}

export class ClasseurDemo {
  constructor(conteneur, maintenant = new Date()) {
    this.el = conteneur;
    this.entetes = ENTETES;
    this.lignes = donnees(maintenant);
    this.marques = new Map();
    this.extras = new Map(); // cellules écrites en dessous du tableau
    this.styles = new Map(); // couleurs posées par l'assistant : cle → {fond, encre, gras}
    this.selection = null;
    this.nomFeuille = "Planning (démo)";
    this.cible = this.nomFeuille;
    this.rendre();
  }

  async lire() {
    // Même forme que ClasseurExcel : textes affichés + vrais n° de lignes (en-têtes = ligne 1).
    this.t = {
      feuille: this.nomFeuille, autres: [],
      lettres: ENTETES.map((_, i) => lettre(i)),
      textes: [ENTETES, ...this.lignes.map((r) => r.map((v, j) => String(afficher(v, ENTETES[j]))))],
      ligneTitres: 1,
    };
    return { entetes: [...ENTETES], lignes: this.lignes.map((l) => [...l]) };
  }

  lettreCol(i) { return lettre(i); }

  formulesActives() {
    const dans = [];
    this.lignes.forEach((r, i) => r.forEach((v, j) => {
      if (typeof v === "string" && v.startsWith("=")) dans.push(`${lettre(j)}${i + 2} → ${v}`);
    }));
    return dans;
  }

  // null si la colonne est inconnue : sinon indexOf(-1) viserait la colonne « @ ».
  adresse(ligne, col) {
    const i = ENTETES.indexOf(col);
    return i < 0 ? null : lettre(i) + ligne;
  }

  // Même contrat que ClasseurExcel.plageAFormule : le mode autonome refuse d'écraser une formule.
  async plageAFormule(plage) {
    const [a, b] = plage.split(":");
    const de = (a) => ({ c: a.charCodeAt(0) - 65, l: parseInt(a.slice(1), 10) });
    const p = de(a), q = de(b ?? a);
    for (let l = Math.min(p.l, q.l); l <= Math.max(p.l, q.l); l++)
      for (let c = Math.min(p.c, q.c); c <= Math.max(p.c, q.c); c++) {
        const i = l - 2;
        const v = i >= 0 && i < this.lignes.length ? this.lignes[i][c] : this.extras.get(lettre(c) + l);
        if (typeof v === "string" && v.startsWith("=")) return true;
      }
    return false;
  }

  // Renvoie {adresse, snap} comme ClasseurExcel : corrections annulables aussi en démo.
  async ecrire(ligne, col, valeur) {
    const adresse = this.adresse(ligne, col);
    const avant = await this.lireAdresse(adresse);
    this._ecrireCellule(adresse, valeur);
    this.rendre();
    return { adresse, snap: avant };
  }

  async marquer(ligne, col, etat) {
    const cle = this.adresse(ligne, col);
    if (etat) this.marques.set(cle, etat);
    else this.marques.delete(cle);
    this.rendre();
  }

  async selectionner(ligne, col) {
    this.selection = this.adresse(ligne, col);
    this.rendre();
    this.el.querySelector(`[data-cellule="${this.selection}"]`)?.scrollIntoView({ block: "nearest", inline: "nearest", behavior: "smooth" });
  }

  // ligne -1 = en-têtes, ligne >= length = en dessous du tableau → extras dans les deux cas.
  _index(adresse) {
    const j = adresse.charCodeAt(0) - 65;
    const i = parseInt(adresse.slice(1), 10) - 2;
    return { j, dans: i >= 0 && i < this.lignes.length ? i : -1 };
  }

  async lireAdresse(adresse) {
    const { j, dans } = this._index(adresse);
    const s = this.styles.get(adresse) ?? {};
    const v = dans >= 0 ? this.lignes[dans][j] : (dans === -1 && parseInt(adresse.slice(1), 10) === 1 ? ENTETES[j] : this.extras.get(adresse));
    return { adresse, formule: v, valeur: v, erreur: false, fond: s.fond, encre: s.encre, gras: s.gras };
  }

  async ecrireAdresse(adresse, valeur) {
    const avant = await this.lireAdresse(adresse);
    this._ecrireCellule(adresse, valeur);
    this.selection = adresse;
    this.rendre();
    return avant;
  }

  async restaurerAdresse(adresse, snap) {
    const { j, dans } = this._index(adresse);
    if ("formule" in snap && dans >= 0) this.lignes[dans][j] = snap.formule ?? "";
    else if ("formule" in snap) this.extras.set(adresse, snap.formule ?? "");
    this.styles.set(adresse, { fond: snap.fond, encre: snap.encre, gras: snap.gras });
    this.rendre();
  }

  // Adresses d'une plage « F34:H38 » (colonnes à une lettre en démo).
  _plageAdresses(plage) {
    const cell = (s) => ({ c: s.charCodeAt(0) - 65, l: parseInt(s.slice(1), 10) });
    const [a, b = a] = plage.split(":");
    const p = cell(a), q = cell(b);
    const out = [];
    for (let l = p.l; l <= q.l; l++) for (let c = p.c; c <= q.c; c++) out.push(String.fromCharCode(65 + c) + l);
    return out;
  }

  _ecrireCellule(adresse, valeur) {
    const { j, dans } = this._index(adresse);
    if (dans >= 0) this.lignes[dans][j] = valeur;
    else this.extras.set(adresse, valeur); // ligne 1 (en-têtes) et hors tableau compris
  }

  // Colore une plage (« F2:F16 ») ; renvoie un snapshot par cellule pour « Tout annuler ».
  async colorerPlage(plage, { fond, encre, gras }) {
    const adresses = this._plageAdresses(plage);
    const faits = [];
    for (const adresse of adresses) faits.push({ adresse, snap: await this.lireAdresse(adresse) });
    for (const { adresse } of faits) this.styles.set(adresse, { fond, encre, gras });
    this.rendre();
    return faits;
  }

  // Écrit la même valeur dans toute la plage ; snapshot par cellule pour « Tout annuler ».
  async ecrirePlage(plage, valeur) {
    const adresses = this._plageAdresses(plage);
    const faits = [];
    for (const adresse of adresses) faits.push({ adresse, snap: await this.lireAdresse(adresse) });
    for (const { adresse } of faits) this._ecrireCellule(adresse, valeur);
    this.selection = adresses[0];
    this.rendre();
    return faits;
  }

  // ----- Actions : en démo, tri/filtre/commentaire/feuille ont un vrai effet annulable -----
  async trier(plage, cleColonne, decroissant) {
    const avant = this.lignes.map((r) => [...r]); // annulable : restauration de l'ordre
    const col = this._plageAdresses(plage)[0].charCodeAt(0) - 65 + cleColonne;
    const sens = decroissant ? -1 : 1;
    this.lignes.sort((a, b) => (typeof a[col] === "number" && typeof b[col] === "number"
      ? (a[col] - b[col]) * sens : String(a[col]).localeCompare(String(b[col]), "fr") * sens));
    this.rendre();
    return { defaire: async () => { this.lignes = avant; this.rendre(); } };
  }

  async filtrer(plage, cleColonne, valeurs) {
    const avant = this.filtre;
    const col = this._plageAdresses(plage)[0].charCodeAt(0) - 65 + cleColonne;
    this.filtre = { col, garder: new Set(valeurs.map((v) => String(v).trim())) };
    this.rendre();
    return { defaire: async () => { this.filtre = avant; this.rendre(); } };
  }

  async commenter(adresse, texte) {
    this.marques.set(adresse, "commentaire");
    this.commentaires = this.commentaires ?? new Map();
    this.commentaires.set(adresse, texte);
    this.rendre();
    return { defaire: async () => { this.marques.delete(adresse); this.commentaires.delete(adresse); this.rendre(); } };
  }

  async tableau() { throw new Error("les vrais tableaux Excel ne sont pas simulables en démo"); }
  async validerListe() { throw new Error("les listes déroulantes ne sont pas simulables en démo"); }
  async figer() { throw new Error("figer les volets n'est pas simulable en démo"); }
  async grapher() { throw new Error("les graphiques ne sont pas disponibles dans la démo"); }

  // En démo pas de vraie feuille : le tableau est écrit sous le planning, visible.
  async creerFeuille(nom, contenu = "") {
    const lignes = String(contenu).split("\n").filter((l) => l.length).map((l) => l.split(";"));
    if (!lignes.length) { this.extras.set("A" + (this.lignes.length + 3), `« ${nom} » (feuille vide créée)`); this.rendre(); return { defaire: async () => { this.extras.delete("A" + (this.lignes.length + 3)); this.rendre(); } }; }
    const base = this.lignes.length + 3;
    const ecrites = [];
    lignes.forEach((r, i) => r.forEach((v, j) => {
      const cle = lettre(j) + (base + i);
      this.extras.set(cle, v);
      if (i === 0) this.styles.set(cle, { gras: true });
      ecrites.push(cle);
    }));
    this.rendre();
    return { defaire: async () => { ecrites.forEach((k) => { this.extras.delete(k); this.styles.delete(k); }); this.rendre(); } };
  }

  async lireSelection() {
    if (!this.selection) return null;
    const j = this.selection.charCodeAt(0) - 65;
    const ligne = parseInt(this.selection.slice(1), 10) - 2;
    return { adresse: this.selection, valeurs: [[this.lignes[ligne]?.[j] ?? ""]] };
  }

  // Les lignes sont déjà colorées par statut ; la mise en forme ajoute
  // le « Critique » en gras rouge, comme dans le vrai Excel.
  async mettreEnForme() {
    this.miseEnForme = true;
    this.rendre();
  }

  rendre() {
    const table = document.createElement("table");
    const cols = document.createElement("colgroup");
    for (const w of [40, ...LARGEURS]) cols.append(Object.assign(document.createElement("col"), { style: `width:${w}px` }));
    table.append(cols);

    const thead = table.createTHead().insertRow();
    thead.append(document.createElement("th"));
    ENTETES.forEach((_, i) => thead.append(Object.assign(document.createElement("th"), { textContent: lettre(i) })));

    const corps = table.createTBody();
    const titres = corps.insertRow();
    titres.className = "entetes";
    titres.append(Object.assign(document.createElement("th"), { textContent: "1" }));
    ENTETES.forEach((e, j) => {
      const td = titres.insertCell();
      td.textContent = e;
      const cle = lettre(j) + "1";
      td.dataset.cellule = cle;
      const st = this.styles.get(cle);
      if (st?.fond) td.style.background = st.fond;
      if (st?.encre) td.style.color = st.encre;
      if (st?.gras) td.style.fontWeight = "700";
    });

    const extraMax = Math.max(0, ...[...this.extras.keys()].map((k) => parseInt(k.slice(1), 10) - 2));
    const total = Math.max(this.lignes.length + 6, 22, this.lignes.length + extraMax + 4);
    for (let i = 0; i < total - 1; i++) {
      const ligne = i + 2, valeurs = this.lignes[i] ?? [];
      if (this.filtre && i < this.lignes.length && !this.filtre.garder.has(String(valeurs[this.filtre.col]).trim())) continue;
      const tr = corps.insertRow();
      const statut = String(valeurs[5] ?? "").trim();
      if (statut) tr.dataset.statut = statut;
      tr.append(Object.assign(document.createElement("th"), { textContent: ligne }));
      ENTETES.forEach((col, j) => {
        const td = tr.insertCell();
        const cle = lettre(j) + ligne;
        td.textContent = i < this.lignes.length ? afficher(valeurs[j], col) : (this.extras.get(cle) ?? "");
        td.dataset.cellule = cle;
        const st = this.styles.get(cle);
        if (st?.fond) td.style.background = st.fond;
        if (st?.encre) td.style.color = st.encre;
        if (st?.gras) td.style.fontWeight = "700";
        if (this.marques.has(cle)) td.dataset.marque = this.marques.get(cle);
        if (this.miseEnForme && col === "Priorité" && String(valeurs[j]).trim() === "Critique") td.classList.add("critique");
        if (this.selection === cle) td.classList.add("selection");
        td.onclick = () => {
          this.selection = cle;
          this.rendre();
          this.onSelection?.({ adresse: cle, valeurs: [[valeurs[j] ?? ""]] });
        };
      });
    }
    this.el.replaceChildren(table);
  }
}
