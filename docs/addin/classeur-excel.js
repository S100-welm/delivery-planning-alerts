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
    await this._cellule(ligne, col, (c) => c.select());
  }
}
