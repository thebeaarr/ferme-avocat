"""Fabrique des classeurs Excel FICTIFS, mal tenus exprès. Aucune donnée réelle.

Chaque erreur semée est listée dans ERREURS ; le test vérifie qu'elles sont toutes
retrouvées, et qu'aucune autre n'est inventée.
"""
from datetime import date, datetime, timedelta
from pathlib import Path
from openpyxl import Workbook

DOSSIER = Path(__file__).parent / "donnees"

# (type d'anomalie, fichier!feuille!cellule)
ERREURS = {
    ("case_vide", "pointage.xlsx!S49!E7"),
    ("demi_devenue_date", "pointage.xlsx!S49!F9"),
    ("total_different", "pointage.xlsx!S50!H6"),
    ("nom_ambigu", "pointage.xlsx!S50!A8"),
    ("nom_inconnu", "pointage.xlsx!S50!A13"),
    ("sous_smag", "ouvriers.xlsx!Ouvriers!D9"),
    ("recolte_avant_delai", "recolte.xlsx!Recolte!A5"),
    ("quantite_incoherente", "traitements.xlsx!Traitements!F5"),
    ("champ_manquant", "traitements.xlsx!Traitements!G6"),
    ("releve_manquant", "irrigation.xlsx!Compteurs!D8"),
    ("compteur_recule", "irrigation.xlsx!Compteurs!C10"),
    ("releve_aberrant", "irrigation.xlsx!Compteurs!F12"),
    ("facture_en_double", "factures.xlsx!Factures!B6"),
    ("total_facture_faux", "factures.xlsx!Factures!G4"),
    ("ice_invalide", "factures.xlsx!Factures!C5"),
    ("stock_insuffisant", "stock.xlsx!Stock!C4"),
}

OUVRIERS = [  # code, nom, nom arabe, tarif/jour, tarif/caisse
    ("O-01", "Ahmed Benali", "أحمد بنعلي", 110, 4), ("O-02", "Fatima Zahra Idrissi", "فاطمة الزهراء الإدريسي", 105, 4),
    ("O-03", "Fatima Zahra Naciri", "فاطمة الزهراء الناصري", 105, 4), ("O-04", "Said Ouali", "سعيد الوالي", 110, 4),
    ("O-05", "Khadija Amrani", "خديجة العمراني", 100, 4), ("O-06", "Youssef Tazi", "يوسف التازي", 120, 4),
    ("O-07", "Hassan Rami", "حسن الرامي", 110, 4), ("O-08", "Malika Saidi", "مليكة السعيدي", 93, 4),
]


def feuille(nom, titre, entetes):
    wb = Workbook(); ws = wb.active; ws.title = nom
    if titre:
        ws.append([titre])
    ws.append(entetes)
    return wb, ws


def main():
    DOSSIER.mkdir(exist_ok=True)
    wb, ws = feuille("Ouvriers", None, ["Code", "Nom", "الاسم", "Tarif jour (DH)", "Tarif caisse (DH)"])
    for o in OUVRIERS:
        ws.append(o)
    wb.save(DOSSIER / "ouvriers.xlsx")

    # Pointage : une grille par semaine, noms écrits comme ça vient, 3 lignes de titre.
    wb = Workbook(); wb.remove(wb.active)
    noms = {
        "S49": ["Ahmed Benali", "Fatima Zahra Idrissi", "فاطمة الزهراء الناصري", "SAID OUALI", "Khadija Amrani", "Youssef  Tazi", "حسن الرامي", "Malika Saidi"],
        "S50": ["أحمد بنعلي", "Fatima Zahra Idrissi", "Saïd Ouali", "Fatima Zahra", "Khadija AMRANI", "Youssef Tazi", "Hassan Rami", "Malika Saïdi", "Brahim"],
    }
    for sem, lundi in (("S49", date(2026, 11, 30)), ("S50", date(2026, 12, 7))):
        ws = wb.create_sheet(sem)
        ws.append([f"Pointage {sem}"]); ws.append(["1 = journée, ½ = demi, A = absent, T.. = caisses à la tâche"]); ws.append([])
        jours = [lundi + timedelta(i) for i in range(6)]
        # une semaine avec de vraies dates, l'autre en texte
        ws.append(["Nom"] + ([datetime(d.year, d.month, d.day) for d in jours] if sem == "S49" else [d.strftime("%d/%m") for d in jours]) + ["Total"])
        for n in noms[sem]:
            ws.append([n] + [1] * 6 + [6])
    a, b = wb["S49"], wb["S50"]
    a["C5"] = "x"
    a["D6"] = "½"; a["H6"] = 5.5
    a["E7"] = None; a["H7"] = 5                       # case vide : absent ou oubli ?
    a["F9"] = datetime(2026, 2, 1); a["H9"] = 5.5      # « 1/2 » transformé en 1er février par Excel
    a["G10"] = "A"; a["H10"] = 5
    for c in "BCD":
        b[f"{c}9"] = "T30"                            # trois jours payés à la caisse
    b["H9"] = 3
    b["H6"] = 7                                       # total tapé à la main, faux
    wb.save(DOSSIER / "pointage.xlsx")

    wb, ws = feuille("Traitements", None, ["Date", "Parcelle", "Produit", "Dose/ha (L)", "Surface (ha)", "Quantité (L)", "Opérateur", "Motif", "Délai avant récolte (j)"])
    for r in [
        ("2026-11-20", "P1", "Produit A", 2, 5, 10, "O-06", "cochenille", 14),
        ("2026-11-24", "P3", "Produit A", 2, 5, 10, "O-06", "cochenille", 14),
        ("2026-12-01", "P2", "Produit B", 1.5, 5, 7.5, "O-06", "champignon", 7),
        ("2026-12-02", "P4", "Produit B", 1.5, 5, 75, "O-06", "champignon", 7),   # virgule perdue
        ("2026-12-03", "P5", "Produit B", 1.5, 5, 7.5, None, "champignon", 7),
    ]:
        ws.append(r)
    wb.save(DOSSIER / "traitements.xlsx")

    wb, ws = feuille("Recolte", None, ["Date", "Parcelle", "Lot", "Caisses", "Poids (kg)"])
    for r in [("2026-12-07", "P1", "L-101", 90, 1800), ("2026-12-09", "P3", "L-102", 85, 1700),
              ("2026-12-10", "P2", "L-103", 80, 1600), ("2026-12-05", "P4", "L-104", 70, 1400)]:
        ws.append(r)
    wb.save(DOSSIER / "recolte.xlsx")

    wb, ws = feuille("Compteurs", None, ["Date"] + [f"P{i}" for i in range(1, 9)])
    index = [1000 * i for i in range(1, 9)]
    for j in range(13):
        ws.append([date(2026, 11, 30) + timedelta(j)] + [x + 150 * j for x in index])
    ws["D8"] = None
    ws["C10"] = 1200          # index plus petit que la veille
    for l in range(12, 15):   # saut de 1 500 m³ en un jour
        ws[f"F{l}"] = ws[f"F{l}"].value + 1350
    wb.save(DOSSIER / "irrigation.xlsx")

    wb, ws = feuille("Factures", None, ["Date", "Numéro", "ICE", "Fournisseur", "HT (DH)", "TVA (DH)", "TTC (DH)", "Objet"])
    ice = "009999999000011"
    for r in [("2026-12-01", "F-1182", ice, "Fournisseur Un", 8000, 1600, 9600, "Produit A"),
              ("2026-12-02", "2026/77", ice[:-1] + "2", "Fournisseur Deux", 3000, 600, 3500, "Pièces goutteurs"),
              ("2026-12-04", "A-51", "99999", "Fournisseur Trois", 1200, 240, 1440, "Gasoil"),
              ("2026-12-08", "F1182", ice, "FOURNISSEUR UN", 8000, 1600, 9600, "Produit A")]:
        ws.append(r)
    # La ligne 4 doit porter le total faux, la 5 l'ICE, la 6 le doublon.
    ws.insert_rows(3); 
    for c, v in enumerate(("2026-12-01", "B-9", ice[:-1] + "4", "Fournisseur Quatre", 500, 100, 600, "Gants"), 1):
        ws.cell(3, c, v)
    wb.save(DOSSIER / "factures.xlsx")

    wb = Workbook(); ws = wb.active; ws.title = "Stock"
    for r in [("Produit", "Compté le", "Quantité (L)", "Délai livraison (j)"), ("Produit A", "2026-12-12", 40, 10),
              ("Engrais C", "2026-12-12", 500, 7), ("Produit B", "2026-12-12", 12, 10)]:
        ws.append(r)
    p = wb.create_sheet("Programme")
    for r in [("Date prévue", "Parcelle", "Produit", "Quantité (L)"), ("2026-12-18", "P6", "Produit A", 10), ("2026-12-19", "P7", "Produit B", 7.5),
              ("2026-12-21", "P8", "Produit B", 7.5), ("2026-12-28", "P1", "Engrais C", 100)]:
        p.append(r)
    wb.save(DOSSIER / "stock.xlsx")


if __name__ == "__main__":
    main(); print(f"Classeurs fictifs écrits dans {DOSSIER}")
