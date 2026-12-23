// Accès au vrai classeur via Office.js. Même interface que ClasseurDemo.
/* global Excel */

// Les actions écrivent sur la feuille du tableau lu (épinglée pendant toute une mission),
// jamais sur une feuille sur laquelle l'utilisateur serait passé entre-temps.
const COULEURS = { live: "#E3D5F5", corrige: "#C6EFCE", erreur: "#FFC7CE" };
const lettre = (n) => (n < 26 ? "" : lettre(Math.floor(n / 26) - 1)) + String.fromCharCode(65 + (n % 26));

// .values ET .formulas lisent « +33 », « - rappel », « @x » comme des formules :
// préfixe ' pour garder le texte tel quel (un nombre seul n'est pas concerné).
const texte = (v) => (typeof v === "string" && /^\s*[+\-@]/.test(v) && !/^\s*[+-]?\d+([.,]\d+)?\s*$/.test(v) ? `'${v}` : v);

export class ClasseurExcel {
  constructor() {
    this.entetes = [];
    this.origine = { ligne: 0, col: 0 };
    this.cible = null;            // nom de la feuille lue — épinglée jusqu'à la prochaine lecture
    this.couleursAvant = new Map(); // pour rendre la couleur d'origine après un surlignage
  }

  // La feuille du tableau lu. getItem, pas « active » : sinon « Tout annuler » ou une
  // écriture en retard d'une mission peuvent tomber sur la mauvaise feuille.
  _ws(ctx) {
    return this.cible ? ctx.workbook.worksheets.getItem(this.cible)
                      : ctx.workbook.worksheets.getActiveWorksheet();
  }

  // nom = feuille à relire pendant une mission (épinglée) ; sinon la feuille active.
  async lire(nom = null) {
    return Excel.run(async (ctx) => {
      const ws = nom ? ctx.workbook.worksheets.getItem(nom)
                     : ctx.workbook.worksheets.getActiveWorksheet();
      ws.load("name");
      const plage = ws.getUsedRange();
      // text = ce qu'affiche Excel (dates lisibles, pas 46379.5)
      plage.load("values,formulas,text,rowIndex,columnIndex");
      ctx.workbook.worksheets.load("items/name");
      await ctx.sync();
      this.nomFeuille = ws.name;
      this.autres = ctx.workbook.worksheets.items.map((w) => w.name).filter((n) => n !== ws.name);
      const vide = (r) => !r || r.every((v) => v === "" || v == null);
      if (plage.values.every(vide)) {
        // Feuille vide : vider le contexte — sinon l'IA continuerait à travailler sur le tableau précédent.
        this.cible = ws.name; this.entetes = []; this.origine = { ligne: 0, col: 0 };
        this.t = { feuille: ws.name, autres: this.autres, lettres: [], textes: [[]], ligneTitres: 1 };
        return null;
      }
      // Titre(s) au-dessus du tableau : les vraies en-têtes sont la 1re ligne « pleine »
      // suivie d'une ligne pleine aussi (gère titre seul, 2 colonnes, ligne vide).
      const nonVides = (r) => (r ?? []).filter((v) => v !== "" && v != null).length;
      const i = plage.values.slice(0, 10).findIndex((r, n) =>
        nonVides(r) >= 2 && nonVides(plage.values[n + 1]) >= 2);
      const decal = Math.max(0, i);
      this.origine = { ligne: plage.rowIndex + decal, col: plage.columnIndex };
      this.formules = plage.formulas.slice(decal);
      const lignes = plage.values.slice(decal);
      const [entetes = [], ...donnees] = lignes;
      // Deux colonnes du même nom : suffixe « (2) » pour que la 2e soit adressable (la 1re reste par défaut).
      const vus = new Map();
      this.entetes = entetes.map((e) => {
        const n = String(e).trim(), v = (vus.get(n) ?? 0) + 1;
        vus.set(n, v);
        return v === 1 ? n : `${n} (${v})`;
      });
      // Tableau générique pour le contexte IA : vrais n° de lignes + texte affiché.
      this.t = {
        feuille: ws.name, autres: this.autres,
        lettres: this.entetes.map((_, j) => lettre(plage.columnIndex + j)),
        textes: plage.text.slice(decal),
        ligneTitres: this.origine.ligne + 1, // n° Excel de la ligne d'en-têtes
        formules: this.formulesActives(),
      };
      this.cible = ws.name;
      return { entetes, lignes: donnees };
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
      const c = this._ws(ctx).getRange(this.adresse(ligne, col));
      await action(c, ctx);
      await ctx.sync();
    });
  }

  // Renvoie {adresse, snap} : les corrections automatiques deviennent annulables.
  async ecrire(ligne, col, valeur, formatDate = false) {
    return Excel.run(async (ctx) => {
      const adresse = this.adresse(ligne, col);
      const c = this._ws(ctx).getRange(adresse);
      const avant = await this._snapshot(c, ctx);
      c.values = [[texte(valeur)]];
      if (formatDate) c.numberFormat = [["dd/mm/yyyy hh:mm"]];
      await ctx.sync();
      return { adresse, snap: avant };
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
    return { adresse: c.address.split("!").pop(), feuille: this.cible, formule: c.formulas[0]?.[0],
             nombre: c.numberFormat[0]?.[0], fond: c.format.fill.color,
             encre: c.format.font.color, gras: c.format.font.bold };
  }

  async lireAdresse(adresse) {
    return Excel.run(async (ctx) => {
      const c = this._ws(ctx).getRange(adresse);
      const snap = await this._snapshot(c, ctx);
      c.load("values,valueTypes");
      await ctx.sync();
      // #NAME?/#REF! = formule enregistrée mais non calculée → la vérification doit le voir.
      return { ...snap, valeur: c.values[0]?.[0], erreur: String(c.valueTypes[0]?.[0]) === "Error" };
    });
  }

  // Écrit dans une cellule. « =… » part en formule, le reste en texte brut (values) :
  // « +33 6… » ou « - à rappeler » ne doivent pas devenir des formules cassées.
  // Renvoie le snapshot d'avant (pour Annuler). Pas de select() : ça écraserait la sélection jointe.
  async ecrireAdresse(adresse, valeur, estFormule = false) {
    return Excel.run(async (ctx) => {
      const c = this._ws(ctx).getRange(adresse);
      const avant = await this._snapshot(c, ctx);
      if (estFormule) c.formulas = [[valeur]]; else c.values = [[texte(valeur)]];
      await ctx.sync();
      return avant;
    });
  }

  // Restaure exactement ce que _snapshot a capturé, sur la feuille du snapshot.
  async restaurerAdresse(adresse, snap) {
    return Excel.run(async (ctx) => {
      const ws = snap.feuille ? ctx.workbook.worksheets.getItem(snap.feuille) : this._ws(ctx);
      const c = ws.getRange(adresse);
      if ("formule" in snap) {
        const v = snap.formule ?? "";
        // Restaure le bon type : vraie formule par .formulas, texte par .values (+ échappement ')
        if (String(v).startsWith("=")) c.formulas = [[v]]; else c.values = [[texte(v)]];
      }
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
      snap: { feuille: this.cible, formule: c.formulas[0]?.[0], nombre: c.numberFormat[0]?.[0],
              fond: c.format.fill.color, encre: c.format.font.color, gras: c.format.font.bold },
    }));
  }

  // Colore une plage ; renvoie un snapshot par cellule pour « Tout annuler ».
  async colorerPlage(plage, { fond, encre, gras }) {
    return Excel.run(async (ctx) => {
      const pl = this._ws(ctx).getRange(plage);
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
      const pl = this._ws(ctx).getRange(plage);
      const faits = await this._snapshotPlage(ctx, pl);
      pl.values = Array.from({ length: pl.rowCount }, () => Array(pl.columnCount).fill(texte(valeur)));
      await ctx.sync();
      return faits;
    });
  }

  // ----- Actions autrefois « non annulables » : chacune renvoie { defaire } -----
  // La pile d'annulation accepte soit { adresse, snap }, soit { defaire }.

  // Restaure le contenu entier d'une plage (sert à annuler un tri).
  // feuille = feuille où la plage a été lue : sans ça, annuler après un changement d'onglet écrase la mauvaise feuille.
  async restaurerPlage(plage, formulas, feuille = null) {
    return Excel.run(async (ctx) => {
      const ws = feuille ? ctx.workbook.worksheets.getItem(feuille) : this._ws(ctx);
      ws.getRange(plage).formulas = formulas.map((r) => r.map((v) =>
        typeof v === "string" && !v.startsWith("=") ? texte(v) : v));
      await ctx.sync();
    });
  }

  async trier(plage, cleColonne, decroissant) {
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const pl = this._ws(ctx).getRange(plage);
      pl.load("formulas,values,rowCount,columnCount");
      await ctx.sync();
      const avant = pl.formulas; // état complet → le tri devient annulable
      // Petites plages : on capture aussi les formats cellule par cellule,
      // car le tri déplace les couleurs avec le contenu.
      const faits = pl.rowCount * pl.columnCount <= 200 ? await this._snapshotPlage(ctx, pl) : null;
      // La 1re ligne = les en-têtes ? On trie la sous-plage en dessous, sinon ils partiraient dans les données.
      // getResizedRange prend des ÉCARTS : -1 ligne, 0 colonne.
      const tete = (pl.values[0] ?? []).map((v) => String(v).trim());
      const cible = JSON.stringify(tete) === JSON.stringify(this.entetes)
        ? pl.getOffsetRange(1, 0).getResizedRange(-1, 0)
        : pl;
      cible.sort.apply([{ key: cleColonne, ascending: !decroissant }]);
      await ctx.sync();
      return { defaire: async () => {
        await this.restaurerPlage(plage, avant, feuille);
        for (const f of faits ?? []) await this.restaurerAdresse(f.adresse, f.snap);
      } };
    });
  }

  async tableau(plage, nom) {
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const t = this._ws(ctx).tables.add(plage, true);
      if (nom) t.name = String(nom).replace(/\W/g, "_").slice(0, 50);
      t.load("name");
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        c2.workbook.worksheets.getItem(feuille).tables.getItem(t.name).convertToRange();
        await c2.sync();
      }) };
    });
  }

  async validerListe(plage, choix) {
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const dv = this._ws(ctx).getRange(plage).dataValidation;
      dv.load("rule");
      await ctx.sync();
      // On garde l'éventuelle liste déroulante existante : « Annuler » ne doit pas l'effacer.
      const avant = dv.rule && Object.keys(dv.rule).length ? JSON.parse(JSON.stringify(dv.rule)) : null;
      // L'API veut des virgules dans « source », pas des « ; » du schéma IA.
      dv.rule = { list: { inCellDropDown: true, source: String(choix).split(";").join(",") } };
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        const dv2 = c2.workbook.worksheets.getItem(feuille).getRange(plage).dataValidation;
        if (avant) dv2.rule = avant; else dv2.clear();
        await c2.sync();
      }) };
    });
  }

  async filtrer(plage, cleColonne, valeurs) {
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const ws = this._ws(ctx);
      // autoFilter est sur la feuille, pas sur la plage (une plage n'a pas d'autoFilter).
      ws.autoFilter.apply(ws.getRange(plage), cleColonne, { filterOn: Excel.FilterOn.values, values: valeurs });
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        c2.workbook.worksheets.getItem(feuille).autoFilter.clearCriteria();
        await c2.sync();
      }) };
    });
  }

  async commenter(adresse, texte) {
    return Excel.run(async (ctx) => {
      const cm = ctx.workbook.comments.add(this._ws(ctx).getRange(adresse), texte);
      cm.load("id");
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        c2.workbook.comments.getItem(cm.id).delete();
        await c2.sync();
      }) };
    });
  }

  async grapher(plage, variante, titre) {
    const TYPES = { colonnes: Excel.ChartType.columnClustered, barres: Excel.ChartType.barClustered,
                    lignes: Excel.ChartType.line, secteurs: Excel.ChartType.pie };
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const ws = this._ws(ctx);
      const g = ws.charts.add(TYPES[variante] ?? Excel.ChartType.columnClustered, ws.getRange(plage), "Auto");
      if (titre) { g.title.text = String(titre); g.title.visible = true; }
      g.load("name");
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        c2.workbook.worksheets.getItem(feuille).charts.getItem(g.name).delete();
        await c2.sync();
      }) };
    });
  }

  async figer(lignes, colonnes) {
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const fp = this._ws(ctx).freezePanes;
      if (lignes) fp.freezeRows(lignes);
      if (colonnes) fp.freezeColumns(colonnes);
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        c2.workbook.worksheets.getItem(feuille).freezePanes.unfreeze();
        await c2.sync();
      }) };
    });
  }

  // Crée une nouvelle feuille, optionnellement avec un tableau (contenu : « titre;titre\nval;val »).
  async creerFeuille(nom, contenu = "") {
    const lignes = String(contenu).split("\n").filter((l) => l.length).map((l) => l.split(";"));
    const nomFeuille = String(nom).trim();
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.add(nomFeuille);
      if (lignes.length) {
        const largeur = Math.max(...lignes.map((l) => l.length));
        const valeurs = lignes.map((l) => [...l, ...Array(largeur - l.length).fill("")].map(texte));
        ws.getRangeByIndexes(0, 0, valeurs.length, largeur).values = valeurs;
        ws.getRangeByIndexes(0, 0, 1, largeur).format.font.bold = true;
      }
      await ctx.sync();
      // Annuler = supprimer la feuille que l'assistant vient de créer.
      return { defaire: () => Excel.run(async (c2) => {
        c2.workbook.worksheets.getItem(nomFeuille).delete();
        await c2.sync();
      }) };
    });
  }

  // true si une cellule de la plage contient une formule — le mode autonome refuse de l'écraser.
  async plageAFormule(plage) {
    return Excel.run(async (ctx) => {
      const pl = this._ws(ctx).getRange(plage);
      pl.load("formulas");
      await ctx.sync();
      return pl.formulas.some((r) => r.some((v) => typeof v === "string" && v.startsWith("=")));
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
  // puis ajuste la largeur des colonnes. Renvoie { defaire } : les règles existantes
  // (textComparison) sont capturées avant clearAll et restaurées à l'annulation.
  // shortcut: les autres types de MFC (barres de données, échelles…) ne sont pas restaurés.
  async mettreEnForme(nbLignes) {
    return Excel.run(async (ctx) => {
      const feuille = this.cible;
      const ws = this._ws(ctx);
      // origine.ligne = index 0 de l'en-tête → Excel : en-tête à origine.ligne+1, données ensuite.
      const debut = this.origine.ligne + 2, fin = this.origine.ligne + 1 + nbLignes;
      const col = (nom) => { const i = this.entetes.indexOf(nom); return i < 0 ? null : lettre(this.origine.col + i); };
      const regle = (plage, texte, fond, encre, gras = false) => {
        const cf = plage.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
        cf.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: texte };
        if (fond) cf.textComparison.format.fill.color = fond;
        cf.textComparison.format.font.color = encre;
        if (gras) cf.textComparison.format.font.bold = true;
      };
      // Snapshot des règles « contient du texte » existantes avant clearAll.
      const capture = async (plage) => {
        const cfs = plage.conditionalFormats;
        cfs.load("items/type");
        await ctx.sync();
        const regles = [];
        for (const cf of cfs.items) {
          if (cf.type !== Excel.ConditionalFormatType.containsText) continue;
          cf.textComparison.rule.load("text");
          cf.textComparison.format.fill.load("color");
          cf.textComparison.format.font.load("color,bold");
          regles.push(cf);
        }
        await ctx.sync();
        return regles.map((cf) => ({
          texte: cf.textComparison.rule.text, fond: cf.textComparison.format.fill.color,
          encre: cf.textComparison.format.font.color, gras: cf.textComparison.format.font.bold }));
      };
      const avant = []; // { plage: "A2:A16", regles }
      const s = col("Statut");
      if (s) {
        const plage = ws.getRange(`${s}${debut}:${s}${fin}`);
        avant.push({ plage: `${s}${debut}:${s}${fin}`, regles: await capture(plage) });
        plage.conditionalFormats.clearAll();
        regle(plage, "Retard", "#FFC7CE", "#9C0006");
        regle(plage, "Litige", "#FFEB9C", "#9C6500");
        regle(plage, "Livré", "#C6EFCE", "#006100");
      }
      const p = col("Priorité");
      if (p) {
        const plage = ws.getRange(`${p}${debut}:${p}${fin}`);
        avant.push({ plage: `${p}${debut}:${p}${fin}`, regles: await capture(plage) });
        plage.conditionalFormats.clearAll();
        regle(plage, "Critique", null, "#FF0000", true);
      }
      ws.getUsedRange().format.autofitColumns();
      await ctx.sync();
      return { defaire: () => Excel.run(async (c2) => {
        const ws2 = c2.workbook.worksheets.getItem(feuille);
        for (const { plage, regles } of avant) {
          const pl2 = ws2.getRange(plage);
          pl2.conditionalFormats.clearAll();
          for (const r of regles) {
            const cf = pl2.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
            cf.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: r.texte };
            if (r.fond && r.fond !== "#FFFFFF") cf.textComparison.format.fill.color = r.fond;
            cf.textComparison.format.font.color = r.encre;
            if (r.gras) cf.textComparison.format.font.bold = true;
          }
        }
        await c2.sync();
      }) };
    });
  }
}
