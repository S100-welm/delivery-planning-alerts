// Tests des règles de l'assistant Excel : node --test tests/
import test from "node:test";
import assert from "node:assert/strict";
import { analyser, dateVersExcel, excelVersDate, messageClient, normaliserChoix,
         parserDate, prochainId } from "../docs/addin/regles.js";

const MAINTENANT = new Date(2026, 11, 22, 12, 0);
const ENTETES = ["ID_Expédition", "Client", "Transporteur", "Date_Heure_Prévue",
                 "Statut", "Priorité", "Email_Contact"];
const serie = (h) => dateVersExcel(new Date(2026, 11, 22, 12 + h, 0));

test("normaliserChoix retrouve le bon libellé", () => {
  assert.equal(normaliserChoix("livre", ["Planifié", "Livré"]), "Livré");
  assert.equal(normaliserChoix(" EN COURS ", ["En cours"]), "En cours");
  assert.equal(normaliserChoix("perdu", ["Livré"]), null);
});

test("parserDate lit le texte et les nombres série Excel", () => {
  assert.deepEqual(parserDate("22/12/2026 14h30"), new Date(2026, 11, 22, 14, 30));
  assert.deepEqual(parserDate("22/12/2026 14:30"), new Date(2026, 11, 22, 14, 30));
  assert.deepEqual(parserDate("22/12/2026"), new Date(2026, 11, 22));
  assert.ok(parserDate(46013.5) instanceof Date);
  assert.equal(parserDate("demain matin"), null);
  assert.equal(parserDate("31/02/2026"), null);
});

test("série Excel aller-retour", () => {
  const d = new Date(2026, 11, 22, 8, 10);
  assert.deepEqual(excelVersDate(dateVersExcel(d)), d);
});

test("analyser : corrections sûres, problèmes, lignes vides ignorées", () => {
  const lignes = [
    ["EXP-1", " Auchan ", "GEODIS", serie(-2), "en cours", "Haute", "a@b.fr"],      // 2 : retard + 2 corrections
    ["", "", "", "", "", "", ""],                                                       // 3 : vide
    ["EXP-2", "Lidl", "XPO", "22/12/2026 13h00", "Planifié", "normale", "pas-mail"], // 4 : date texte, H2, email
    ["EXP-2", "Metro", "XPO", serie(5), "Livré", "Normale", ""],                      // 5 : doublon
    ["EXP-3", "Leclerc", "", serie(3), "Litige", "Haute", ""],                        // 6 : litige + transporteur vide
  ];
  const r = analyser(ENTETES, lignes, MAINTENANT);
  assert.equal(r.erreur, undefined);
  const corr = r.corrections.map((c) => `${c.ligne}:${c.col}=${c.apres}`);
  assert.ok(corr.includes("2:Client=Auchan"));
  assert.ok(corr.includes("2:Statut=En cours"));
  assert.ok(corr.includes("4:Priorité=Normale"));
  assert.ok(corr.includes(`4:Date_Heure_Prévue=${dateVersExcel(new Date(2026, 11, 22, 13, 0))}`));
  assert.ok(!r.corrections.some((c) => c.ligne === 3));

  const pb = r.problemes.map((p) => `${p.type}:${p.ligne}`);
  assert.deepEqual(pb.slice(0, 3), ["RETARD:2", "LITIGE:6", "H2:4"]);
  assert.ok(pb.includes("DOUBLON:5"));
  assert.ok(pb.includes("EMAIL:4"));
  assert.ok(pb.includes("VIDE:6"));
  assert.deepEqual(r.problemes.find((p) => p.type === "DOUBLON").info.lignes, [4, 5]);

  assert.equal(r.kpi.total, 4);
  assert.equal(r.kpi.livrees, 1);
  assert.equal(r.kpi.retards, 1);
  assert.equal(r.kpi.otd, 50);
  assert.deepEqual(r.kpi.parTransporteur, { GEODIS: 1 });
});

test("analyser : colonnes manquantes -> erreur et aucune correction", () => {
  const r = analyser(["ID_Expédition", "Client"], [["EXP-1", " x "]], MAINTENANT);
  assert.match(r.erreur, /Statut/);
  assert.equal(r.corrections.length, 0);
});

test("analyser : retard Critique avant retard Normale", () => {
  const r = analyser(ENTETES, [
    ["EXP-1", "A", "T", serie(-3), "En cours", "Normale", ""],
    ["EXP-2", "B", "T", serie(-1), "Retard", "Critique", ""],
  ], MAINTENANT);
  assert.deepEqual(r.problemes.map((p) => p.id), ["EXP-2", "EXP-1"]);
});

test("prochainId continue la numérotation", () => {
  assert.equal(prochainId(["EXP-2026-002", "EXP-2026-015", "EXP-2026-009"]), "EXP-2026-016");
});

test("messageClient contient les informations utiles", () => {
  const m = messageClient({ "ID_Expédition": "EXP-9", Client: "Leclerc", Transporteur: "Dachser",
                            Statut: "Retard", _date: new Date(2026, 11, 22, 8, 10) });
  assert.match(m, /EXP-9/);
  assert.match(m, /Dachser/);
  assert.match(m, /22\/12 à 08:10/);
});
