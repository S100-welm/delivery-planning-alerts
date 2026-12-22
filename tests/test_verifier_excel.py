"""Tests du vérificateur — aucun fichier requis.

    python tests/test_verifier_excel.py
"""

import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from verifier_excel import normaliser_choix, parser_date, verifier_ligne

BONNE_LIGNE = {"ID_Expédition": "EXP-1", "Client": "Auchan", "Transporteur": "GEODIS",
               "Date_Heure_Prévue": datetime(2026, 12, 22, 14, 0), "Statut": "Planifié",
               "Priorité": "Normale", "Email_Contact": "a@b.fr"}


def test_normaliser_choix():
    choix = ["Planifié", "En cours", "Livré"]
    assert normaliser_choix("livre", choix) == "Livré"
    assert normaliser_choix(" EN COURS ", choix) == "En cours"
    assert normaliser_choix("perdu", choix) is None


def test_parser_date():
    assert parser_date("22/12/2026 14:30") == datetime(2026, 12, 22, 14, 30)
    assert parser_date("22/12/2026 14h30") == datetime(2026, 12, 22, 14, 30)
    assert parser_date("demain matin") is None


def test_ligne_propre():
    assert verifier_ligne(BONNE_LIGNE) == ({}, {})


def test_corrections_auto():
    ligne = {**BONNE_LIGNE, "Client": " Auchan ", "Statut": "livre",
             "Date_Heure_Prévue": "22/12/2026 14h00"}
    corrections, erreurs = verifier_ligne(ligne)
    assert erreurs == {}
    assert corrections == {"Client": "Auchan", "Statut": "Livré",
                           "Date_Heure_Prévue": datetime(2026, 12, 22, 14, 0)}


def test_erreurs_signalees():
    ligne = {**BONNE_LIGNE, "Transporteur": "   ", "Statut": "perdu",
             "Date_Heure_Prévue": "bientôt", "Email_Contact": "pas-un-email"}
    _, erreurs = verifier_ligne(ligne)
    assert set(erreurs) == {"Transporteur", "Statut", "Date_Heure_Prévue", "Email_Contact"}


if __name__ == "__main__":
    test_normaliser_choix()
    test_parser_date()
    test_ligne_propre()
    test_corrections_auto()
    test_erreurs_signalees()
    print("Tous les tests passent.")
