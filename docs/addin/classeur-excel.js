// Accès au vrai classeur via Office.js. Même interface que ClasseurDemo.
/* global Excel */

const FEUILLE = "Planning_Livraisons";
const COULEURS = { live: "#E3D5F5", corrige: "#C6EFCE", erreur: "#FFC7CE" };
const lettre = (n) => (n < 26 ? "" : lettre(Math.floor(n / 26) - 1)) + String.fromCharCode(65 + (n % 26));

export class ClasseurExcel {
  constructor() {
    this.entetes = [];
    this.origine = { ligne: 0, col: 0 };
    this.couleursAvant = new Map(); // pour rendre la couleur d'origine après un surlignage
  }

  async lire() {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject(FEUILLE);
      await ctx.sync();
      if (ws.isNullObject) return null;
      const plage = ws.getUsedRange();
      plage.load("values,rowIndex,columnIndex");
      await ctx.sync();
      this.origine = { ligne: plage.rowIndex, col: plage.columnIndex };
      const [entetes = [], ...lignes] = plage.values;
      this.entetes = entetes.map((e) => String(e).trim());
      return { entetes, lignes };
    });
  }

  adresse(ligne, col) {
    return lettre(this.origine.col + this.entetes.indexOf(col)) + (this.origine.ligne + ligne);
  }

  async _cellule(ligne, col, action) {
    return Excel.run(async (ctx) => {
      const c = ctx.workbook.worksheets.getItem(FEUILLE).getRange(this.adresse(ligne, col));
      await action(c, ctx);
      await ctx.sync();
    });
  }

  async ecrire(ligne, col, valeur, formatDate = false) {
    await this._cellule(ligne, col, (c) => {
      c.values = [[valeur]];
      if (formatDate) c.numberFormat = [["dd/mm/yyyy hh:mm"]];
    });
  }

  async marquer(ligne, col, etat) {
    const cle = this.adresse(ligne, col);
    await this._cellule(ligne, col, async (c, ctx) => {
      if (!this.couleursAvant.has(cle)) {
        c.format.fill.load("color");
        await ctx.sync();
        this.couleursAvant.set(cle, c.format.fill.color);
      }
      if (etat) return void (c.format.fill.color = COULEURS[etat]);
      const avant = this.couleursAvant.get(cle);
      this.couleursAvant.delete(cle);
      if (!avant || avant === "#FFFFFF") c.format.fill.clear();
      else c.format.fill.color = avant;
    });
  }

  async selectionner(ligne, col) {
    this._interne = Date.now(); // la sélection vient de l'assistant, pas de l'utilisateur
    await this._cellule(ligne, col, (c) => c.select());
  }

  // Écrit dans une cellule par son adresse (« E30 »). Renvoie l'ancienne valeur (pour Annuler).
  async ecrireAdresse(adresse, valeur) {
    return Excel.run(async (ctx) => {
      const c = ctx.workbook.worksheets.getItem(FEUILLE).getRange(adresse);
      c.load("values");
      await ctx.sync();
      const avant = c.values[0]?.[0];
      c.values = [[valeur]];
      c.select();
      await ctx.sync();
      return avant;
    });
  }

  // Lecture ponctuelle de la sélection courante (bouton « Joindre la sélection »).
  async lireSelection() {
    return Excel.run(async (ctx) => {
      const r = ctx.workbook.getSelectedRange();
      r.load("address,values");
      await ctx.sync();
      return { adresse: r.address.split("!").pop(), valeurs: r.values };
    });
  }

  // Appelle `callback({adresse, valeurs})` quand l'utilisateur change de sélection.
  // Les sélections faites par l'assistant lui-même sont ignorées.
  suivreSelection(callback) {
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(FEUILLE).onSelectionChanged.add(async () => {
        if (Date.now() - (this._interne ?? 0) < 1500) return;
        await Excel.run(async (ctx2) => {
          const r = ctx2.workbook.getSelectedRange();
          r.load("address,values");
          await ctx2.sync();
          callback({ adresse: r.address.split("!").pop(), valeurs: r.values });
        });
      });
      await ctx.sync();
    }).catch(() => {});
  }

  // Mise en forme conditionnelle sur Statut + Priorité, comme generer_modele.py,
  // puis ajuste la largeur des colonnes. Relançable : les règles sont remplacées.
  async mettreEnForme(nbLignes) {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(FEUILLE);
      const debut = this.origine.ligne + 1, fin = this.origine.ligne + nbLignes;
      const col = (nom) => { const i = this.entetes.indexOf(nom); return i < 0 ? null : lettre(this.origine.col + i); };
      const regle = (plage, texte, fond, encre, gras = false) => {
        const cf = plage.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
        cf.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: texte };
        if (fond) cf.textComparison.format.fill.color = fond;
        cf.textComparison.format.font.color = encre;
        if (gras) cf.textComparison.format.font.bold = true;
      };
      const s = col("Statut");
      if (s) {
        const plage = ws.getRange(`${s}${debut}:${s}${fin}`);
        plage.conditionalFormats.clearAll();
        regle(plage, "Retard", "#FFC7CE", "#9C0006");
        regle(plage, "Litige", "#FFEB9C", "#9C6500");
        regle(plage, "Livré", "#C6EFCE", "#006100");
      }
      const p = col("Priorité");
      if (p) {
        const plage = ws.getRange(`${p}${debut}:${p}${fin}`);
        plage.conditionalFormats.clearAll();
        regle(plage, "Critique", null, "#FF0000", true);
      }
      ws.getUsedRange().format.autofitColumns();
      await ctx.sync();
    });
  }
}
