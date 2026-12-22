"""Envoi des notifications : bureau (Windows/macOS) + mobile (ntfy.sh).

Chaque canal est indépendant : si l'un échoue (pas de réseau, lib manquante),
l'autre fonctionne quand même et l'échec est journalisé dans Historique_Logs.
"""

import logging
import os

import requests

# Priorité et émoji ntfy selon la gravité métier.
NTFY_CONFIG = {
    "H-2": {"priority": 3, "tags": ["truck"]},
    "RETARD": {"priority": 5, "tags": ["rotating_light", "truck"]},
    "LITIGE": {"priority": 4, "tags": ["warning", "truck"]},
}


def envoyer(titre: str, message: str, type_alerte: str) -> dict:
    """Envoie sur tous les canaux configurés. Renvoie {canal: succès}."""
    resultats = {"Bureau": _envoyer_desktop(titre, message)}
    if os.getenv("NTFY_TOPIC"):
        resultats["ntfy.sh"] = _envoyer_ntfy(titre, message, type_alerte)
    return resultats


def _envoyer_desktop(titre: str, message: str) -> bool:
    try:
        from plyer import notification
        notification.notify(title=titre, message=message, app_name="Planning Livraisons", timeout=10)
        return True
    except Exception as e:  # plyer lève des exceptions variées selon l'OS
        logging.warning("Notification bureau impossible : %s", e)
        return False


def _envoyer_ntfy(titre: str, message: str, type_alerte: str) -> bool:
    cfg = NTFY_CONFIG.get(type_alerte, {"priority": 3, "tags": ["truck"]})
    try:
        # Envoi en JSON : les en-têtes HTTP refusent accents et « — », le JSON accepte tout.
        r = requests.post(
            "https://ntfy.sh/",
            json={"topic": os.environ["NTFY_TOPIC"], "title": titre, "message": message, **cfg},
            timeout=10,
        )
        r.raise_for_status()
        return True
    except requests.RequestException as e:
        logging.warning("ntfy.sh : %s", e)
        return False
