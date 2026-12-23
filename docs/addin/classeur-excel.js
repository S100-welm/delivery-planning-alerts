// Accès au vrai classeur via Office.js. Même interface que ClasseurDemo.
/* global Excel */

// Tout se fait sur la feuille ACTIVE : l'assistant suit l'utilisateur, pas un nom en dur.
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
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      ws.load("name");
      const plage = ws.getUsedRange();
      plage.load("values,formulas,rowIndex,columnIndex");
      await ctx.sync();
      this.nomFeuille = ws.name;
      if (!plage.values.length || !plage.values[0]?.length) return null;
      this.origine = { ligne: plage.rowIndex, col: plage.columnIndex };
      this.formules = plage.formulas;
      const [entetes = [], ...lignes] = plage.values;
      this.entetes = entetes.map((e) => String(e).trim());
      return { entetes, lignes };
    });
  }

  lettreCol(i) { return lettre(this.origine.col + i); }

  // Cellules contenant une vraie formule : « G20 → =COUNTIF(...) ». Pour le contexte IA.
  formulesActives() {
    return (this.formules ?? []).flatMap((r, i) =>
      r.map((f, j) => (typeof f === "string" && f.startsWith("=") ? `${lettre(this.origine.col + j)}${this.origine.ligne + i + 1} → ${f}` : null))
       .filter(Boolean));
  }

  // null si la colonne est inconnue : sinon indexOf(-1) viserait la colonne « @ ».
  adresse(ligne, col) {
    const i = this.entetes.indexOf(col);
    return i < 0 ? null : lettre(this.origine.col + i) + (this.origine.ligne + ligne);
  }

  async _cellule(ligne, col, action) {
    return Excel.run(async (ctx) => {
      const c = ctx.workbook.worksheets.getActiveWorksheet().getRange(this.adresse(ligne, col));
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

  // Photo complète d'une cellule avant modification : formule ET format,
  // sinon « Annuler » remplacerait une formule par son résultat ou perdrait une couleur.
  async _snapshot(c, ctx) {
    c.load("formulas,numberFormat,address");
    c.format.fill.load("color");
    c.format.font.load("color,bold");
    await ctx.sync();
    return { adresse: c.address.split("!").pop(), formule: c.formulas[0]?.[0],
             nombre: c.numberFormat[0]?.[0], fond: c.format.fill.color,
             encre: c.format.font.color, gras: c.format.font.bold };
  }

  async lireAdresse(adresse) {
    return Excel.run(async (ctx) => {
      const c = ctx.workbook.worksheets.getActiveWorksheet().getRange(adresse);
      const snap = await this._snapshot(c, ctx);
      c.load("values,valueTypes");
      await ctx.sync();
      // #NAME?/#REF! = formule enregistrée mais non calculée → la vérification doit le voir.
      return { ...snap, valeur: c.values[0]?.[0], erreur: String(c.valueTypes[0]?.[0]) === "Error" };
    });
  }

  // Écrit dans une cellule (valeur ou formule « =… »). Renvoie le snapshot d'avant (pour Annuler).
  async ecrireAdresse(adresse, valeur) {
    return Excel.run(async (ctx) => {
      const c = ctx.workbook.worksheets.getActiveWorksheet().getRange(adresse);
      const avant = await this._snapshot(c, ctx);
      c.formulas = [[valeur]];
      c.select();
      await ctx.sync();
      return avant;
    });
  }

  // Restaure exactement ce que _snapshot a capturé.
  async restaurerAdresse(adresse, snap) {
    return Excel.run(async (ctx) => {
      const c = ctx.workbook.worksheets.getActiveWorksheet().getRange(adresse);
      if ("formule" in snap) c.formulas = [[snap.formule ?? ""]];
      if (snap.nombre) c.numberFormat = [[snap.nombre]];
      if ("fond" in snap) {
        if (snap.fond && snap.fond !== "#FFFFFF") c.format.fill.color = snap.fond;
        else c.format.fill.clear();
      }
      if (snap.encre !== undefined) c.format.font.color = snap.encre;
      if (snap.gras !== undefined) c.format.font.bold = snap.gras;
      await ctx.sync();
    });
  }

  // Snapshot de chaque cellule d'une plage, en deux syncs (≤ 200 cellules).
  async _snapshotPlage(ctx, pl) {
    pl.load("rowCount,columnCount");
    await ctx.sync();
    const cellules = [];
    for (let i = 0; i < pl.rowCount; i++) {
      for (let j = 0; j < pl.columnCount; j++) {
        const c = pl.getCell(i, j);
        c.load("formulas,numberFormat,address");
        c.format.fill.load("color");
        c.format.font.load("color,bold");
        cellules.push(c);
      }
    }
    await ctx.sync();
    return cellules.map((c) => ({
      adresse: c.address.split("!").pop(),
      snap: { formule: c.formulas[0]?.[0], nombre: c.numberFormat[0]?.[0],
              fond: c.format.fill.color, encre: c.format.font.color, gras: c.format.font.bold },
    }));
  }

  // Colore une plage ; renvoie un snapshot par cellule pour « Tout annuler ».
  async colorerPlage(plage, { fond, encre, gras }) {
    return Excel.run(async (ctx) => {
      const pl = ctx.workbook.worksheets.getActiveWorksheet().getRange(plage);
      const faits = await this._snapshotPlage(ctx, pl);
      if (fond) pl.format.fill.color = fond;
      if (encre) pl.format.font.color = encre;
      if (gras !== undefined) pl.format.font.bold = gras;
      await ctx.sync();
      return faits;
    });
  }

  // Écrit la même valeur dans toute la plage ; snapshot par cellule pour « Tout annuler ».
  async ecrirePlage(plage, valeur) {
    return Excel.run(async (ctx) => {
      const pl = ctx.workbook.worksheets.getActiveWorksheet().getRange(plage);
      const faits = await this._snapshotPlage(ctx, pl);
      pl.formulas = Array.from({ length: pl.rowCount }, () => Array(pl.columnCount).fill(valeur));
      await ctx.sync();
      return faits;
    });
  }

  // ----- Actions sans retour en arrière (pas de snapshot possible) -----
  async trier(plage, cleColonne, decroissant) {
    return Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getActiveWorksheet().getRange(plage)
         .sort.apply([{ key: cleColonne, ascending: !decroissant }], false);
      await ctx.sync();
      return [];
    });
  }

  async tableau(plage, nom) {
    return Excel.run(async (ctx) => {
      const t = ctx.workbook.worksheets.getActiveWorksheet().tables.add(plage, true);
      if (nom) t.name = String(nom).replace(/\W/g, "_").slice(0, 50);
      await ctx.sync();
      return [];
    });
  }

  async validerListe(plage, choix) {
    return Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getActiveWorksheet().getRange(plage)
         .dataValidation.rule = { list: { inCellDropDown: true, source: choix } };
      await ctx.sync();
      return [];
    });
  }

  async filtrer(plage, cleColonne, valeurs) {
    return Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getActiveWorksheet().getRange(plage).autoFilter
         .apply(ctx.workbook.worksheets.getActiveWorksheet().getRange(plage), cleColonne,
                { filterOn: Excel.FilterOn.values, values: valeurs });
      await ctx.sync();
      return [];
    });
  }

  async commenter(adresse, texte) {
    return Excel.run(async (ctx) => {
      ctx.workbook.comments.add(ctx.workbook.worksheets.getActiveWorksheet().getRange(adresse), texte);
      await ctx.sync();
      return [];
    });
  }

  async grapher(plage, variante, titre) {
    const TYPES = { colonnes: Excel.ChartType.columnClustered, barres: Excel.ChartType.barClustered,
                    lignes: Excel.ChartType.line, secteurs: Excel.ChartType.pie };
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      const g = ws.charts.add(TYPES[variante] ?? Excel.ChartType.columnClustered, ws.getRange(plage), "Auto");
      if (titre) { g.title.text = String(titre); g.title.visible = true; }
      await ctx.sync();
      return [];
    });
  }

  async figer(lignes, colonnes) {
    return Excel.run(async (ctx) => {
      const fp = ctx.workbook.worksheets.getActiveWorksheet().freezePanes;
      if (lignes) fp.freezeRows(lignes);
      if (colonnes) fp.freezeColumns(colonnes);
      await ctx.sync();
      return [];
    });
  }

  // Crée une nouvelle feuille avec un tableau complet (contenu : « titre;titre\nval;val »).
  async creerFeuille(nom, contenu) {
    const lignes = contenu.split("\n").map((l) => l.split(";"));
    const largeur = Math.max(...lignes.map((l) => l.length));
    const valeurs = lignes.map((l) => [...l, ...Array(largeur - l.length).fill("")]);
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.add(String(nom).trim());
      ws.getRangeByIndexes(0, 0, valeurs.length, largeur).values = valeurs;
      ws.getRangeByIndexes(0, 0, 1, largeur).format.font.bold = true;
      await ctx.sync();
      return [];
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
      ctx.workbook.onSelectionChanged.add(async () => {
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

  // Appelle `callback()` quand l'utilisateur change de feuille.
  suivreFeuille(callback) {
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.onActivated.add(async () => callback());
      await ctx.sync();
    }).catch(() => {});
  }

  // Mise en forme conditionnelle sur Statut + Priorité, comme generer_modele.py,
  // puis ajuste la largeur des colonnes. Relançable : les règles sont remplacées.
  async mettreEnForme(nbLignes) {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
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
