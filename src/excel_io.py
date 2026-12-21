"""Accès au classeur Excel : pandas pour lire, openpyxl pour écrire.

On lit avec pandas (confort) mais on écrit cellule par cellule avec openpyxl :
réécrire tout le classeur détruirait la mise en forme et les validations.
"""

import logging

import pandas as pd
from openpyxl import load_workbook

ONGLET_PLANNING = "Planning_Livraisons"
ONGLET_PARAM = "Parametres_Alertes"
ONGLET_LOGS = "Historique_Logs"
ONGLET_DASH = "Dashboard"

# Zone fixe du Dashboard remplie par ecrire() (lignes 3 à 7).
LIGNES_KPI = ["total", "livrees", "retards", "litiges", "otd"]
DEBUT_TABLEAU_TRANSPORTEUR = 10  # ligne du 1er transporteur dans le Dashboard


def lire_livraisons(chemin) -> list:
    """Lit l'onglet Planning_Livraisons. Cellules vides -> None, dates -> datetime."""
    df = pd.read_excel(chemin, sheet_name=ONGLET_PLANNING)
    df = df.where(pd.notna(df), None)
    livraisons = df.to_dict("records")
    for l in livraisons:
        v = l.get("Date_Heure_Prévue")
        l["Date_Heure_Prévue"] = v.to_pydatetime() if hasattr(v, "to_pydatetime") else v
    return livraisons


def lire_parametres(chemin) -> dict:
    """Lit l'onglet Parametres_Alertes sous forme {Parametre: Valeur}."""
    df = pd.read_excel(chemin, sheet_name=ONGLET_PARAM)
    return {str(r["Parametre"]): r["Valeur"] for _, r in df.iterrows()}


def clefs_alertes_envoyees(chemin) -> set:
    """Clés des alertes déjà envoyées avec succès (idempotence / anti-spam)."""
    try:
        df = pd.read_excel(chemin, sheet_name=ONGLET_LOGS)
    except (ValueError, KeyError):
        return set()
    ok = df[df["Statut_Envoi"] == "OK"] if "Statut_Envoi" in df else df
    return set(ok["Cle_Alerte"].dropna().astype(str))


def ecrire(chemin, logs=None, statuts=None, kpi=None):
    """Écrit dans le classeur sans toucher à la mise en forme.

    - logs    : lignes à ajouter dans Historique_Logs
    - statuts : {ID_Expédition: nouveau statut} à reporter dans Planning_Livraisons
    - kpi     : résultat de calculer_kpi() à reporter dans Dashboard
    Lève PermissionError si le fichier est ouvert dans Excel.
    """
    wb = load_workbook(chemin)

    if statuts:
        ws = wb[ONGLET_PLANNING]
        colonnes = {c.value: c.column for c in ws[1]}
        for row in range(2, ws.max_row + 1):
            id_exp = ws.cell(row, colonnes["ID_Expédition"]).value
            if id_exp in statuts:
                ws.cell(row, colonnes["Statut"]).value = statuts[id_exp]

    if logs:
        ws = wb[ONGLET_LOGS]
        for ligne in logs:
            ws.append(ligne)

    if kpi:
        ws = wb[ONGLET_DASH]
        for i, cle in enumerate(LIGNES_KPI):
            valeur = kpi[cle]
            if cle == "otd":
                valeur = valeur / 100 if valeur is not None else "n/a"
            ws.cell(3 + i, 2).value = valeur
        # Tableau retards par transporteur : on vide puis on réécrit.
        for row in range(DEBUT_TABLEAU_TRANSPORTEUR, ws.max_row + 1):
            ws.cell(row, 1).value = ws.cell(row, 2).value = None
        for i, (transp, nb) in enumerate(kpi["retards_transporteur"].items()):
            ws.cell(DEBUT_TABLEAU_TRANSPORTEUR + i, 1).value = transp
            ws.cell(DEBUT_TABLEAU_TRANSPORTEUR + i, 2).value = nb

    wb.save(chemin)
    logging.info("Classeur mis à jour : %d log(s), %d statut(s).",
                 len(logs or []), len(statuts or {}))
