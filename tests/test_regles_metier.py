"""Tests de la logique métier — aucun fichier ni réseau requis.

Compatible pytest, mais fonctionne aussi sans :
    python tests/test_regles_metier.py
"""

import sys
from datetime import datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from regles_metier import (ALERTE_H2, ALERTE_LITIGE, ALERTE_RETARD,
                           calculer_kpi, detecter_alertes)

NOW = datetime(2026, 12, 21, 12, 0)


def liv(statut, decalage_h):
    prevue = NOW + timedelta(hours=decalage_h) if decalage_h is not None else None
    return {"ID_Expédition": "EXP-TEST", "Client": "Client X",
            "Transporteur": "Transporteur Y", "Date_Heure_Prévue": prevue,
            "Statut": statut, "Priorité": "Normale"}


def test_h2():
    assert detecter_alertes(liv("En cours", 1), NOW) == [ALERTE_H2]
    assert detecter_alertes(liv("Planifié", 2), NOW) == [ALERTE_H2]
    assert detecter_alertes(liv("Planifié", 3), NOW) == []  # hors fenêtre


def test_retard():
    assert detecter_alertes(liv("En cours", -1), NOW) == [ALERTE_RETARD]
    assert detecter_alertes(liv("Planifié", 0), NOW) == [ALERTE_RETARD]


def test_litige_et_livre():
    assert detecter_alertes(liv("Litige", 5), NOW) == [ALERTE_LITIGE]
    assert detecter_alertes(liv("Livré", -5), NOW) == []


def test_donnees_sales():
    assert detecter_alertes(liv("Planifié", None), NOW) == []   # date vide
    assert detecter_alertes(liv(None, 1), NOW) == []            # statut vide


def test_kpi():
    livraisons = [liv("Livré", -5), liv("En cours", -1), liv("Litige", 1),
                  liv("Planifié", 10)]
    livraisons[1]["Transporteur"] = "Mauvais"
    kpi = calculer_kpi(livraisons, NOW)
    assert kpi["total"] == 4 and kpi["livrees"] == 1 and kpi["retards"] == 1
    assert kpi["litiges"] == 1 and kpi["otd"] == 50.0
    assert kpi["retards_transporteur"] == {"Mauvais": 1}


if __name__ == "__main__":
    test_h2()
    test_retard()
    test_litige_et_livre()
    test_donnees_sales()
    test_kpi()
    print("Tous les tests passent.")
