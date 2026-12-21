"""Logique métier transport : détection des alertes et calcul des KPI.

Fonctions pures (pas de lecture de fichier, pas de réseau) : c'est le seul
module qui connaît les règles d'exploitation. Il est couvert par
tests/test_regles_metier.py.
"""

from datetime import datetime, timedelta

ALERTE_H2 = "H-2"
ALERTE_RETARD = "RETARD"
ALERTE_LITIGE = "LITIGE"

# Statuts sur lesquels une alerte temporelle a encore un sens.
STATUTS_ACTIFS = {"Planifié", "En cours"}

# Action conseillée dans le message, par type d'alerte.
ACTIONS = {
    ALERTE_H2: "Vérifier que le chargement est terminé et le chauffeur en route.",
    ALERTE_RETARD: "Contacter le transporteur, prévenir le client, recalculer l'ETA.",
    ALERTE_LITIGE: "Ouvrir un dossier litige : photos, BL, réserves à l'arrivée.",
}


def _statut(livraison: dict) -> str:
    return str(livraison.get("Statut") or "").strip()


def est_en_retard(livraison: dict, maintenant: datetime) -> bool:
    """Vrai si l'heure prévue est dépassée et la livraison n'est pas clôturée."""
    prevue = livraison.get("Date_Heure_Prévue")
    statut = _statut(livraison)
    if statut == "Retard":
        return True
    return statut in STATUTS_ACTIFS and isinstance(prevue, datetime) and prevue <= maintenant


def detecter_alertes(livraison: dict, maintenant: datetime, horizon_h: int = 2) -> list:
    """Renvoie les types d'alerte déclenchés pour une livraison.

    - LITIGE : statut Litige (alerte curative)
    - RETARD : heure prévue dépassée, pas encore livrée (alerte curative)
    - H-2    : livraison prévue dans moins de `horizon_h` heures (alerte préventive)
    """
    alertes = []
    statut = _statut(livraison)
    prevue = livraison.get("Date_Heure_Prévue")

    if statut == "Litige":
        alertes.append(ALERTE_LITIGE)

    if statut not in STATUTS_ACTIFS or not isinstance(prevue, datetime):
        return alertes

    if prevue <= maintenant:
        alertes.append(ALERTE_RETARD)
    elif prevue - maintenant <= timedelta(hours=horizon_h):
        alertes.append(ALERTE_H2)

    return alertes


def formater_message(type_alerte: str, livraison: dict) -> tuple:
    """Renvoie (titre, corps) d'une notification prête à envoyer."""
    prevue = livraison.get("Date_Heure_Prévue")
    titre = f"{type_alerte} — {livraison.get('ID_Expédition', '?')} [{livraison.get('Priorité', '?')}]"
    corps = (
        f"Client : {livraison.get('Client') or '?'} | "
        f"Transporteur : {livraison.get('Transporteur') or '?'}\n"
        f"Livraison prévue : {prevue.strftime('%d/%m %H:%M') if isinstance(prevue, datetime) else '?'}\n"
        f"Action : {ACTIONS[type_alerte]}"
    )
    return titre, corps


def calculer_kpi(livraisons: list, maintenant: datetime) -> dict:
    """KPI exploitation.

    OTD (On-Time Delivery) = part des livraisons arrivées à échéance
    (livrees + en retard) qui ont été livrées à l'heure.
    """
    total = len(livraisons)
    livrees = sum(1 for l in livraisons if _statut(l) == "Livré")
    litiges = sum(1 for l in livraisons if _statut(l) == "Litige")
    en_retard = [l for l in livraisons if est_en_retard(l, maintenant)]

    echues = livrees + len(en_retard)
    otd = round(100 * livrees / echues, 1) if echues else None

    par_transporteur = {}
    for l in en_retard:
        t = str(l.get("Transporteur") or "Inconnu")
        par_transporteur[t] = par_transporteur.get(t, 0) + 1

    return {
        "total": total,
        "livrees": livrees,
        "retards": len(en_retard),
        "litiges": litiges,
        "otd": otd,
        "retards_transporteur": dict(sorted(par_transporteur.items(), key=lambda kv: -kv[1])),
    }
