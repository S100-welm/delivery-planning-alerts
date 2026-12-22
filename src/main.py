"""Point d'entrée : scanne le planning, envoie les alertes, met à jour les KPI.

Usage : python src/main.py
À planifier toutes les 15 min (Planificateur de tâches Windows / cron / launchd).
"""

import logging
import os
import sys
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))

from excel_io import (clefs_alertes_envoyees, ecrire, lire_livraisons,
                      lire_parametres)
from notifications import envoyer
from regles_metier import (ALERTE_RETARD, calculer_kpi, detecter_alertes,
                           formater_message)

load_dotenv(BASE / ".env")

EXCEL = Path(os.getenv("EXCEL_PATH", "data/planning_livraisons.xlsx"))
if not EXCEL.is_absolute():
    EXCEL = BASE / EXCEL

(BASE / "logs").mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler(BASE / "logs" / "app.log", encoding="utf-8"),
              logging.StreamHandler()],
)


def main(excel: Path = EXCEL) -> int:
    maintenant = datetime.now()
    # Copie de l'anti-spam hors d'Excel : un classeur ouvert ne peut pas la bloquer.
    envoyees = BASE / "logs" / f"{excel.stem}_alertes_envoyees.txt"
    logging.info("Scan du planning : %s", excel)

    try:
        params = lire_parametres(excel)
        livraisons = lire_livraisons(excel)
        deja_envoyees = clefs_alertes_envoyees(excel)
    except FileNotFoundError:
        logging.error("Classeur introuvable. Lance d'abord : python src/generer_modele.py")
        return 1
    except PermissionError:
        logging.error("Classeur verrouillé : ferme Excel puis relance.")
        return 1
    except (ValueError, KeyError) as e:
        logging.error("Structure du classeur invalide (%s). Lance : python src/verifier_excel.py", e)
        return 1
    if envoyees.exists():
        deja_envoyees |= set(envoyees.read_text(encoding="utf-8").splitlines())

    horizon = int(params.get("HORIZON_ALERTE_H", 2))
    jour = maintenant.date().isoformat()
    logs, statuts_maj = [], {}
    nb_alertes = 0

    for liv in livraisons:
        for type_alerte in detecter_alertes(liv, maintenant, horizon):
            cle = f"{liv['ID_Expédition']}|{type_alerte}|{jour}"
            if cle in deja_envoyees:
                continue  # anti-spam : une alerte max par livraison/type/jour
            titre, corps = formater_message(type_alerte, liv)
            resultats = envoyer(titre, corps, type_alerte)
            for canal, ok in resultats.items():
                logs.append([maintenant, cle, liv["ID_Expédition"], type_alerte,
                             canal, f"{titre} | {corps}", "OK" if ok else "ERREUR"])
                if ok:
                    nb_alertes += 1
            if any(resultats.values()):
                with envoyees.open("a", encoding="utf-8") as f:
                    f.write(cle + "\n")
            deja_envoyees.add(cle)
            if type_alerte == ALERTE_RETARD:
                statuts_maj[liv["ID_Expédition"]] = "Retard"

    try:
        ecrire(excel, logs=logs, statuts=statuts_maj,
               kpi=calculer_kpi(livraisons, maintenant))
    except PermissionError:
        logging.error("Excel ouvert : %d notification(s) envoyée(s) mais Historique_Logs et "
                      "Dashboard non mis à jour. Pas de doublon au prochain scan.", nb_alertes)
        return 1

    logging.info("Terminé : %d notification(s) envoyée(s), %d statut(s) passé(s) en Retard.",
                 nb_alertes, len(statuts_maj))
    return 0


if __name__ == "__main__":
    sys.exit(main())
