"""Vérifie, corrige et améliore un classeur de planning.

- Corrige seul ce qui est sûr : espaces en trop, statut/priorité mal écrits
  (« livre » -> « Livré »), dates saisies en texte -> vraies dates Excel.
- Signale en rouge, avec un commentaire, ce qui demande une décision humaine :
  champ obligatoire vide, ID en double, date illisible, email invalide.
- Ajoute les onglets manquants et, si absentes, listes déroulantes et couleurs.
- Fait une copie de sauvegarde avant d'enregistrer.

Usage : python src/verifier_excel.py [chemin.xlsx]
"""

import re
import shutil
import sys
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent))
from excel_io import ONGLET_DASH, ONGLET_LOGS, ONGLET_PARAM, ONGLET_PLANNING
from generer_modele import (BASE, PRIORITES, STATUTS, creer_dashboard, creer_logs,
                            creer_parametres, mettre_en_forme_planning)

AUTEUR = "Verificateur"  # permet d'effacer nos propres marques au passage suivant
ROUGE = PatternFill("solid", fgColor="FF9999")
OBLIGATOIRES = ["ID_Expédition", "Client", "Transporteur", "Date_Heure_Prévue",
                "Statut", "Priorité"]
FORMATS_DATE = ["%d/%m/%Y %H:%M", "%d/%m/%Y %Hh%M", "%d/%m/%Y %Hh", "%d/%m/%Y",
                "%Y-%m-%d %H:%M", "%Y-%m-%d"]
EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def _simplifier(texte) -> str:
    return unicodedata.normalize("NFKD", str(texte).strip()).encode("ascii", "ignore").decode().lower()


def normaliser_choix(valeur, choix: list):
    """« livre » -> « Livré » si la valeur correspond à un choix autorisé, sinon None."""
    return next((c for c in choix if _simplifier(c) == _simplifier(valeur)), None)


def parser_date(texte):
    for fmt in FORMATS_DATE:
        try:
            return datetime.strptime(str(texte).strip(), fmt)
        except ValueError:
            pass
    return None


def verifier_ligne(ligne: dict) -> tuple:
    """Renvoie (corrections {colonne: nouvelle valeur}, erreurs {colonne: message})."""
    corrections, erreurs, valeurs = {}, {}, {}
    for col, v in ligne.items():
        if isinstance(v, str):
            propre = v.strip() or None
            if propre != v:
                corrections[col] = propre
            v = propre
        valeurs[col] = v

    for col in OBLIGATOIRES:
        if valeurs.get(col) is None:
            erreurs[col] = "Champ obligatoire vide"

    for col, choix in (("Statut", STATUTS.split(",")), ("Priorité", PRIORITES.split(","))):
        v = valeurs.get(col)
        if v is None or v in choix:
            continue
        bon = normaliser_choix(v, choix)
        if bon:
            corrections[col] = bon
        else:
            erreurs[col] = f"Valeur inconnue. Choix possibles : {', '.join(choix)}"

    date = valeurs.get("Date_Heure_Prévue")
    if date is not None and not isinstance(date, datetime):
        d = parser_date(date)
        if d:
            corrections["Date_Heure_Prévue"] = d
        else:
            erreurs["Date_Heure_Prévue"] = "Date illisible. Format attendu : JJ/MM/AAAA HH:MM"

    email = valeurs.get("Email_Contact")
    if email is not None and not EMAIL.match(str(email)):
        erreurs["Email_Contact"] = "Email invalide"

    return corrections, erreurs


def verifier_classeur(chemin: Path) -> int:
    try:
        wb = load_workbook(chemin)
    except FileNotFoundError:
        print(f"Fichier introuvable : {chemin}")
        return 1
    if ONGLET_PLANNING not in wb.sheetnames:
        print(f"Onglet « {ONGLET_PLANNING} » introuvable (onglets : {', '.join(wb.sheetnames)}).")
        return 1
    ws = wb[ONGLET_PLANNING]
    faits, a_verifier = [], []

    for c in ws[1]:
        if isinstance(c.value, str) and c.value != c.value.strip():
            faits.append(f"en-tête {c.column_letter} : {c.value!r} -> {c.value.strip()!r}")
            c.value = c.value.strip()
    colonnes = {c.value: c.column for c in ws[1] if c.value}
    manquantes = [c for c in OBLIGATOIRES if c not in colonnes]
    if manquantes:
        print("Colonnes manquantes :", ", ".join(manquantes))
        print("Renomme tes en-têtes avec ces noms exacts, puis relance.")
        return 1

    # Efface les marques rouges d'un passage précédent (erreurs peut-être corrigées depuis)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.comment and c.comment.author == AUTEUR:
                c.comment, c.fill = None, PatternFill()

    def marquer(cellule, message):
        cellule.fill = ROUGE
        cellule.comment = Comment(message, AUTEUR)
        a_verifier.append(f"{cellule.coordinate} : {message}")

    lignes = []
    for r in range(2, ws.max_row + 1):
        ligne = {nom: ws.cell(r, col).value for nom, col in colonnes.items()}
        if all(v is None or str(v).strip() == "" for v in ligne.values()):
            continue  # ligne vide : ignorée
        lignes.append(r)
        corrections, erreurs = verifier_ligne(ligne)
        for col, v in corrections.items():
            cellule = ws.cell(r, colonnes[col])
            nouveau = v.strftime("%d/%m/%Y %H:%M") if isinstance(v, datetime) else repr(v)
            faits.append(f"{cellule.coordinate} : {cellule.value!r} -> {nouveau}")
            cellule.value = v
            if col == "Date_Heure_Prévue":
                cellule.number_format = "DD/MM/YYYY HH:MM"
        for col, message in erreurs.items():
            marquer(ws.cell(r, colonnes[col]), message)

    ids = Counter(ws.cell(r, colonnes["ID_Expédition"]).value for r in lignes)
    for r in lignes:
        c = ws.cell(r, colonnes["ID_Expédition"])
        if c.value is not None and ids[c.value] > 1:
            marquer(c, "ID en double")

    for nom, creer in ((ONGLET_PARAM, creer_parametres), (ONGLET_LOGS, creer_logs),
                       (ONGLET_DASH, creer_dashboard)):
        if nom not in wb.sheetnames:
            creer(wb)
            faits.append(f"onglet « {nom} » ajouté")
    if not ws.data_validations.dataValidation:
        mettre_en_forme_planning(ws)
        faits.append("listes déroulantes, couleurs par statut et en-tête ajoutés")

    # openpyxl ne conserve pas graphiques ni images : la copie évite toute perte.
    sauvegarde = chemin.with_name(f"{chemin.stem}_avant_verif{chemin.suffix}")
    shutil.copy2(chemin, sauvegarde)
    try:
        wb.save(chemin)
    except PermissionError:
        print("Le classeur est ouvert dans Excel : ferme-le puis relance.")
        return 1

    print(f"\n{len(lignes)} livraison(s) vérifiée(s) — sauvegarde : {sauvegarde.name}")
    print(f"\nCorrigé automatiquement ({len(faits)}) :")
    print("\n".join(f"  ✓ {f}" for f in faits) or "  rien")
    print(f"\nÀ vérifier par toi ({len(a_verifier)}, cellules en rouge) :")
    print("\n".join(f"  ✗ {a}" for a in a_verifier) or "  rien, le planning est propre")
    return 1 if a_verifier else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")  # accents et ✓ lisibles dans la console Windows
    cible = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "data" / "planning_livraisons.xlsx"
    sys.exit(verifier_classeur(cible.resolve()))
