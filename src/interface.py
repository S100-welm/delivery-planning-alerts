"""Fenêtre d'exploitation : KPI, graphiques, planning coloré, vérification et scan.

Lancement : double-clic sur Lancer_Planning.bat (ou python src/interface.py).
Aucune logique métier ici : la fenêtre appelle les modules existants.
"""

import contextlib
import io
import logging
import os
import subprocess
import sys
import threading
import tkinter as tk
from collections import Counter
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import main as moteur
from excel_io import lire_livraisons, lire_parametres
from regles_metier import calculer_kpi, detecter_alertes, est_en_retard
from verifier_excel import verifier_classeur

BLEU, FOND, BLANC, GRIS = "#1F4E78", "#F3F5F8", "#FFFFFF", "#5F6B7A"
VERT, ROUGE, ORANGE = "#2E7D32", "#C62828", "#B26A00"
# Mêmes couleurs que la mise en forme conditionnelle du classeur Excel.
COULEUR_STATUT = {"Retard": "#FFC7CE", "Litige": "#FFEB9C", "Livré": "#E2EFDA",
                  "En cours": "#DDEBF7", "Planifié": BLANC}
BARRE_STATUT = {"Retard": ROUGE, "Litige": ORANGE, "Livré": VERT,
                "En cours": "#2F75B5", "Planifié": "#8EA9C1"}
POLICE = "Segoe UI"
COLONNES = [("ID_Expédition", "Expédition", 110), ("Client", "Client", 140),
            ("Transporteur", "Transporteur", 120), ("Date_Heure_Prévue", "Prévue", 115),
            ("Statut", "Statut", 85), ("Priorité", "Priorité", 75), ("Alerte", "Alerte", 90)]


class _VersListe(logging.Handler):
    """Récupère les messages du scan (lancé dans un thread) pour les afficher."""

    def __init__(self, cible: list):
        super().__init__()
        self.cible = cible

    def emit(self, record):
        self.cible.append(record.getMessage())


class Application(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Planning Livraisons — Exploitation")
        self.geometry("1200x760")
        self.minsize(1000, 640)
        self.configure(bg=FOND)
        self.chemin = moteur.EXCEL
        self._kpi, self._statuts, self._journal = None, Counter(), []
        logging.getLogger().addHandler(_VersListe(self._journal))
        self._styles()
        self._construire()
        self.rafraichir()

    # ---------- Construction de la fenêtre ----------
    def _styles(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Treeview", font=(POLICE, 10), rowheight=26, background=BLANC,
                    fieldbackground=BLANC, borderwidth=0)
        s.configure("Treeview.Heading", font=(POLICE, 10, "bold"), background=BLEU,
                    foreground=BLANC, relief="flat")
        s.map("Treeview.Heading", background=[("active", "#2F5F8F")])
        s.configure("Action.TButton", font=(POLICE, 10), padding=(12, 6))
        s.configure("Principal.TButton", font=(POLICE, 10, "bold"), padding=(12, 6),
                    background="#FFC000")
        s.map("Principal.TButton", background=[("active", "#FFD24D"), ("disabled", "#DDD")])

    def _construire(self):
        entete = tk.Frame(self, bg=BLEU, padx=20, pady=14)
        entete.pack(fill="x")
        tk.Label(entete, text="Planning Livraisons", font=(POLICE, 18, "bold"),
                 fg=BLANC, bg=BLEU).pack(side="left")
        self.lbl_fichier = tk.Label(entete, font=(POLICE, 10), fg="#C9D7E6", bg=BLEU)
        self.lbl_fichier.pack(side="left", padx=16)

        self.boutons = []
        for texte, action, style in (("Lancer un scan", self.scanner, "Principal.TButton"),
                                     ("Vérifier le fichier", self.verifier, "Action.TButton"),
                                     ("Ouvrir dans Excel", self.ouvrir, "Action.TButton"),
                                     ("Choisir un fichier…", self.choisir, "Action.TButton"),
                                     ("Actualiser", self.rafraichir, "Action.TButton")):
            b = ttk.Button(entete, text=texte, command=action, style=style)
            b.pack(side="right", padx=4)
            self.boutons.append(b)

        cartes = tk.Frame(self, bg=FOND, padx=14, pady=12)
        cartes.pack(fill="x")
        self.valeurs = {}
        for cle, libelle in (("total", "Livraisons"), ("livrees", "Livrées"),
                             ("retards", "En retard"), ("litiges", "Litiges"),
                             ("otd", "Ponctualité (OTD)")):
            carte = tk.Frame(cartes, bg=BLANC, padx=16, pady=10,
                             highlightbackground="#DDE3EA", highlightthickness=1)
            carte.pack(side="left", fill="both", expand=True, padx=6)
            self.valeurs[cle] = tk.Label(carte, text="–", font=(POLICE, 24, "bold"),
                                         fg=BLEU, bg=BLANC)
            self.valeurs[cle].pack(anchor="w")
            tk.Label(carte, text=libelle, font=(POLICE, 10), fg=GRIS, bg=BLANC).pack(anchor="w")
        self.lbl_cible = tk.Label(carte, font=(POLICE, 9), fg=GRIS, bg=BLANC)
        self.lbl_cible.pack(anchor="w")

        centre = tk.Frame(self, bg=FOND, padx=20)
        centre.pack(fill="both", expand=True)
        cadre_table = tk.Frame(centre, bg=BLANC, highlightbackground="#DDE3EA",
                               highlightthickness=1)
        cadre_table.pack(side="left", fill="both", expand=True)
        self.table = ttk.Treeview(cadre_table, columns=[c[0] for c in COLONNES],
                                  show="headings", selectmode="browse")
        for cle, titre, largeur in COLONNES:
            self.table.heading(cle, text=titre)
            self.table.column(cle, width=largeur, minwidth=60)
        for statut, couleur in COULEUR_STATUT.items():
            self.table.tag_configure(statut, background=couleur)
        defil = ttk.Scrollbar(cadre_table, orient="vertical", command=self.table.yview)
        self.table.configure(yscrollcommand=defil.set)
        self.table.pack(side="left", fill="both", expand=True)
        defil.pack(side="right", fill="y")

        self.graphique = tk.Canvas(centre, width=340, bg=BLANC, highlightthickness=1,
                                   highlightbackground="#DDE3EA")
        self.graphique.pack(side="right", fill="y", padx=(12, 0))
        self.graphique.bind("<Configure>", lambda _: self._dessiner())

        bas = tk.Frame(self, bg=FOND, padx=20, pady=12)
        bas.pack(fill="x")
        tk.Label(bas, text="Journal", font=(POLICE, 10, "bold"), fg=GRIS,
                 bg=FOND).pack(anchor="w")
        self.journal = tk.Text(bas, height=7, font=("Consolas", 9), bg=BLANC, fg="#222",
                               relief="flat", highlightthickness=1,
                               highlightbackground="#DDE3EA", wrap="word")
        self.journal.pack(fill="x")

    # ---------- Affichage ----------
    def _ecrire(self, texte: str):
        self.journal.insert("end", texte.rstrip() + "\n")
        self.journal.see("end")

    def rafraichir(self):
        self.lbl_fichier.config(text=self.chemin.name)
        try:
            livraisons = lire_livraisons(self.chemin)
            params = lire_parametres(self.chemin)
        except (OSError, ValueError, KeyError) as e:
            self._ecrire(f"Lecture impossible de {self.chemin.name} : {e}\n"
                         "→ Clique sur « Vérifier le fichier » pour réparer la structure.")
            return

        maintenant = datetime.now()
        horizon = int(params.get("HORIZON_ALERTE_H", 2))
        cible = float(params.get("OTD_CIBLE", 95))
        self._kpi = calculer_kpi(livraisons, maintenant)
        self._statuts = Counter("Retard" if est_en_retard(l, maintenant) else
                                str(l.get("Statut") or "Vide") for l in livraisons)

        for cle in ("total", "livrees", "retards", "litiges"):
            self.valeurs[cle].config(text=self._kpi[cle])
        self.valeurs["retards"].config(fg=ROUGE if self._kpi["retards"] else BLEU)
        self.valeurs["litiges"].config(fg=ORANGE if self._kpi["litiges"] else BLEU)
        otd = self._kpi["otd"]
        self.valeurs["otd"].config(text="n/a" if otd is None else f"{otd:.1f} %",
                                   fg=GRIS if otd is None else VERT if otd >= cible else ROUGE)
        self.lbl_cible.config(text=f"objectif {cible:.0f} %")

        self.table.delete(*self.table.get_children())
        def par_date(l):
            d = l.get("Date_Heure_Prévue")
            return (0, d) if isinstance(d, datetime) else (1, datetime.max)
        for l in sorted(livraisons, key=par_date):
            d = l.get("Date_Heure_Prévue")
            statut = str(l.get("Statut") or "")
            # Couleur selon la réalité : une livraison « En cours » dont l'heure est passée est en retard.
            retard = est_en_retard(l, maintenant)
            tag = "Retard" if retard else statut
            valeurs = [l.get(c) or "" for c, _, _ in COLONNES[:3]]
            valeurs += [d.strftime("%d/%m %H:%M") if isinstance(d, datetime) else "?",
                        statut, l.get("Priorité") or "",
                        "RETARD" if retard else ", ".join(detecter_alertes(l, maintenant, horizon))]
            self.table.insert("", "end", values=valeurs, tags=(tag,))
        self._dessiner()

    def _barres(self, y, titre, donnees, couleur):
        """Dessine un graphique en barres horizontales, renvoie la hauteur suivante."""
        c, largeur = self.graphique, self.graphique.winfo_width()
        c.create_text(16, y, text=titre, anchor="w", font=(POLICE, 11, "bold"), fill=BLEU)
        y += 30
        if not donnees:
            c.create_text(16, y, text="Aucun", anchor="w", font=(POLICE, 10), fill=GRIS)
            return y + 40
        maxi, debut = max(donnees.values()), 118
        for nom, n in donnees.items():
            fin = debut + max(4, (largeur - debut - 40) * n / maxi)
            c.create_text(16, y, text=str(nom)[:14], anchor="w", font=(POLICE, 10), fill="#333")
            c.create_rectangle(debut, y - 9, fin, y + 9, fill=couleur(nom), width=0)
            c.create_text(fin + 6, y, text=n, anchor="w", font=(POLICE, 10, "bold"), fill="#333")
            y += 28
        return y + 24

    def _dessiner(self):
        self.graphique.delete("all")
        if self._kpi is None:
            return
        y = self._barres(28, "Retards par transporteur", self._kpi["retards_transporteur"],
                         lambda _: ROUGE)
        ordre = [s for s in BARRE_STATUT if s in self._statuts] + \
                [s for s in self._statuts if s not in BARRE_STATUT]
        self._barres(y, "Répartition des statuts", {s: self._statuts[s] for s in ordre},
                     lambda s: BARRE_STATUT.get(s, GRIS))

    # ---------- Actions ----------
    def choisir(self):
        f = filedialog.askopenfilename(title="Choisir un planning", initialdir=moteur.BASE / "data",
                                       filetypes=[("Classeur Excel", "*.xlsx")])
        if f:
            self.chemin = Path(f)
            self._ecrire(f"Fichier sélectionné : {self.chemin}")
            self.rafraichir()

    def ouvrir(self):
        if sys.platform == "win32":
            os.startfile(self.chemin)
        else:
            subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(self.chemin)])

    def verifier(self):
        if not messagebox.askyesno("Vérifier le fichier",
                                   f"{self.chemin.name} va être contrôlé et corrigé.\n"
                                   "Une copie de sauvegarde est faite avant. Continuer ?"):
            return
        sortie = io.StringIO()
        with contextlib.redirect_stdout(sortie):
            verifier_classeur(self.chemin)
        self._ecrire(sortie.getvalue())
        self.rafraichir()

    def scanner(self):
        for b in self.boutons:
            b.state(["disabled"])  # évite deux écritures simultanées dans le classeur
        self._ecrire("Scan en cours…")
        # Thread : l'envoi réseau ne doit pas figer la fenêtre.
        self._thread = threading.Thread(target=moteur.main, args=(self.chemin,), daemon=True)
        self._thread.start()
        self.after(200, self._suivre_scan)

    def _suivre_scan(self):
        while self._journal:
            self._ecrire(self._journal.pop(0))
        if self._thread.is_alive():
            self.after(200, self._suivre_scan)
            return
        for b in self.boutons:
            b.state(["!disabled"])
        self.rafraichir()


if __name__ == "__main__":
    Application().mainloop()
