"""Génère le classeur Excel modèle : 4 onglets + 15 livraisons fictives.

Les dates sont calculées par rapport à maintenant pour que la première
exécution de main.py déclenche tout de suite des alertes H-2, RETARD et LITIGE.

Usage : python src/generer_modele.py
"""

import sys
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
from excel_io import ONGLET_DASH, ONGLET_LOGS, ONGLET_PARAM, ONGLET_PLANNING, DEBUT_TABLEAU_TRANSPORTEUR

SORTIE = BASE / "data" / "planning_livraisons.xlsx"

ENTETE_FILL = PatternFill("solid", fgColor="1F4E78")
ENTETE_FONT = Font(bold=True, color="FFFFFF")
STATUTS = "Planifié,En cours,Retard,Livré,Litige"
PRIORITES = "Normale,Haute,Critique"

COLONNES = ["ID_Expédition", "Client", "Transporteur", "Adresse_Chargement",
            "Adresse_Livraison", "Date_Heure_Prévue", "Statut", "Priorité",
            "Email_Contact", "Notes"]

COLONNES_LOGS = ["Horodatage", "Cle_Alerte", "ID_Expédition", "Type_Alerte",
                 "Canal", "Message", "Statut_Envoi"]

PARAMETRES = [
    ("HORIZON_ALERTE_H", 2, "Alerte préventive H-X : prévenir X heures avant l'heure prévue"),
    ("FREQUENCE_MIN", 15, "Fréquence conseillée de lancement (Planificateur / cron)"),
    ("OTD_CIBLE", 95, "Objectif de taux de ponctualité (%)"),
]


def livraisons_demo(maintenant: datetime) -> list:
    """15 livraisons réalistes : 3 en fenêtre H-2, 4 en retard, 1 litige."""
    h = timedelta(hours=1)
    lignes = [
        ("EXP-2026-001", "Carrefour Market", "GEODIS", "Plateforme Rungis (94)",
         "Carrefour Orléans Centre (45)", maintenant + 5 * h, "Planifié", "Normale",
         "exploitation@geodis.example", "Palettes frais"),
        ("EXP-2026-002", "Intermarché", "XPO Logistics", "Entrepôt Dourges (62)",
         "Intermarché Lens (62)", maintenant + 1 * h, "En cours", "Haute",
         "tournee@xpo.example", ""),
        ("EXP-2026-003", "E.Leclerc", "Dachser", "Hub Combs-la-Ville (77)",
         "Leclerc Melun (77)", maintenant - 3 * h, "En cours", "Haute",
         "dispatch@dachser.example", "Chauffeur injoignable depuis 10h"),
        ("EXP-2026-004", "Amazon", "Chronopost", "Centre Brie-Comte-Robert (77)",
         "Amazon Vélizy (78)", maintenant - 26 * h, "Livré", "Normale",
         "ops@chronopost.example", ""),
        ("EXP-2026-005", "Auchan Retail", "DB Schenker", "Plateforme Lesquin (59)",
         "Auchan Calais (62)", maintenant - 1 * h, "Planifié", "Critique",
         "planning@schenker.example", "Produits surgelés - rupture chaîne du froid si retard"),
        ("EXP-2026-006", "Leroy Merlin", "Kuehne+Nagel", "Dépôt Marly (59)",
         "Leroy Merlin Arras (62)", maintenant - 8 * h, "Litige", "Haute",
         "claims@kuehne-nagel.example", "Avarie constatée, réserves sur BL"),
        ("EXP-2026-007", "Decathlon", "GEODIS", "Plateforme Rungis (94)",
         "Decathlon Évry (91)", maintenant + timedelta(minutes=30), "En cours", "Critique",
         "exploitation@geodis.example", ""),
        ("EXP-2026-008", "Castorama", "XPO Logistics", "Entrepôt Dourges (62)",
         "Castorama Douai (59)", maintenant - 48 * h, "Livré", "Normale",
         "tournee@xpo.example", ""),
        ("EXP-2026-009", "Metro", "Dachser", "Hub Combs-la-Ville (77)",
         "Metro Nanterre (92)", maintenant + timedelta(hours=1, minutes=30), "Planifié", "Normale",
         "dispatch@dachser.example", ""),
        ("EXP-2026-010", "Carrefour Market", "Heppner", "Plateforme Orléans (45)",
         "Carrefour Blois (41)", maintenant - 5 * h, "En cours", "Normale",
         "", ""),  # Email vide volontairement : teste la robustesse
        ("EXP-2026-011", "Intermarché", "GEODIS", "Entrepôt Dourges (62)",
         "Intermarché Béthune (62)", maintenant + 8 * h, "Planifié", "Normale",
         "exploitation@geodis.example", ""),
        ("EXP-2026-012", "E.Leclerc", "XPO Logistics", "Hub Combs-la-Ville (77)",
         "Leclerc Provins (77)", maintenant - 2 * h, "Planifié", "Haute",
         "tournee@xpo.example", "Quai bloqué, attente quai 12"),
        ("EXP-2026-013", "Amazon", "Chronopost", "Centre Brie-Comte-Robert (77)",
         "Amazon Saran (45)", maintenant + 3 * h, "En cours", "Haute",
         "ops@chronopost.example", ""),
        ("EXP-2026-014", "Auchan Retail", "Dachser", "Plateforme Lesquin (59)",
         "Auchan Valenciennes (59)", maintenant - 72 * h, "Livré", "Normale",
         "dispatch@dachser.example", ""),
        ("EXP-2026-015", "Decathlon", "DB Schenker", "Plateforme Rungis (94)",
         "Decathlon Créteil (94)", maintenant + 20 * h, "Planifié", "Normale",
         "planning@schenker.example", "Livraison matinale avant 10h"),
    ]
    return lignes


def _styliser_entete(ws, nb_colonnes: int):
    for col in range(1, nb_colonnes + 1):
        c = ws.cell(1, col)
        c.fill, c.font = ENTETE_FILL, ENTETE_FONT
        c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"


def _largeurs_auto(ws):
    for col in ws.columns:
        remplies = [len(str(c.value)) for c in col if c.value is not None]
        ws.column_dimensions[get_column_letter(col[0].column)].width = (
            min(max(remplies) + 3, 40) if remplies else 12)


def creer_planning(wb: Workbook, maintenant: datetime):
    ws = wb.active
    ws.title = ONGLET_PLANNING
    ws.append(COLONNES)
    for ligne in livraisons_demo(maintenant):
        ws.append(list(ligne))
    mettre_en_forme_planning(ws)


def mettre_en_forme_planning(ws):
    """En-tête, format date, listes déroulantes et couleurs par statut.

    Les colonnes sont repérées par leur nom : l'ordre peut varier d'un fichier à l'autre.
    """
    col = {c.value: get_column_letter(c.column) for c in ws[1] if c.value}
    s, p = col["Statut"], col["Priorité"]
    fin = max(ws.max_row, 1000)  # couvre aussi les lignes que tu ajouteras ensuite
    for c in ws[col["Date_Heure_Prévue"]][1:]:
        c.number_format = "DD/MM/YYYY HH:MM"
    _styliser_entete(ws, ws.max_column)
    _largeurs_auto(ws)

    # Listes déroulantes (validation de données)
    dv_statut = DataValidation(type="list", formula1=f'"{STATUTS}"', allow_blank=True)
    dv_prio = DataValidation(type="list", formula1=f'"{PRIORITES}"', allow_blank=True)
    ws.add_data_validation(dv_statut)
    ws.add_data_validation(dv_prio)
    dv_statut.add(f"{s}2:{s}{fin}")
    dv_prio.add(f"{p}2:{p}{fin}")

    # Mise en forme conditionnelle sur le statut
    plage = f"{s}2:{s}{fin}"
    ws.conditional_formatting.add(plage, CellIsRule("equal", ['"Retard"'],
        fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(color="9C0006")))
    ws.conditional_formatting.add(plage, CellIsRule("equal", ['"Litige"'],
        fill=PatternFill("solid", fgColor="FFEB9C"), font=Font(color="9C6500")))
    ws.conditional_formatting.add(plage, CellIsRule("equal", ['"Livré"'],
        fill=PatternFill("solid", fgColor="C6EFCE"), font=Font(color="006100")))
    # Priorité Critique en rouge gras
    ws.conditional_formatting.add(f"{p}2:{p}{fin}",
        CellIsRule("equal", ['"Critique"'], font=Font(bold=True, color="FF0000")))
    # Ligne entière grisée si livrée
    ws.conditional_formatting.add(f"A2:{get_column_letter(ws.max_column)}{fin}",
        FormulaRule(formula=[f'${s}2="Livré"'], font=Font(color="808080")))


def creer_parametres(wb: Workbook):
    ws = wb.create_sheet(ONGLET_PARAM)
    ws.append(["Parametre", "Valeur", "Description"])
    for p in PARAMETRES:
        ws.append(list(p))
    _styliser_entete(ws, 3)
    _largeurs_auto(ws)


def creer_logs(wb: Workbook):
    ws = wb.create_sheet(ONGLET_LOGS)
    ws.append(COLONNES_LOGS)
    _styliser_entete(ws, len(COLONNES_LOGS))
    _largeurs_auto(ws)


def creer_dashboard(wb: Workbook):
    ws = wb.create_sheet(ONGLET_DASH)
    ws["A1"] = "Tableau de bord — Planning livraisons"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    libelles = ["Total livraisons", "Livrées", "En retard", "Litiges",
                "Taux de ponctualité (OTD)"]
    for i, lib in enumerate(libelles):
        ws.cell(3 + i, 1).value = lib
        ws.cell(3 + i, 1).font = Font(bold=True)
    ws["B7"].number_format = "0.0%"
    ws[f"A{DEBUT_TABLEAU_TRANSPORTEUR - 1}"] = "Retards par transporteur"
    ws[f"A{DEBUT_TABLEAU_TRANSPORTEUR - 1}"].font = ENTETE_FONT
    ws[f"A{DEBUT_TABLEAU_TRANSPORTEUR - 1}"].fill = ENTETE_FILL
    ws[f"B{DEBUT_TABLEAU_TRANSPORTEUR - 1}"].fill = ENTETE_FILL
    _largeurs_auto(ws)


def main():
    wb = Workbook()
    maintenant = datetime.now().replace(second=0, microsecond=0)
    creer_planning(wb, maintenant)
    creer_parametres(wb)
    creer_logs(wb)
    creer_dashboard(wb)
    SORTIE.parent.mkdir(exist_ok=True)
    wb.save(SORTIE)
    print(f"Classeur créé : {SORTIE}")
    print("Attendu au premier scan : 3 alertes H-2, 4 retards, 1 litige.")


if __name__ == "__main__":
    main()
