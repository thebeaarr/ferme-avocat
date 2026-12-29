import json, sys, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))
import ferme, generer_donnees
from openpyxl import load_workbook


class Ferme(unittest.TestCase):
    def setUp(self):
        generer_donnees.main()
        for f in (ferme.DECISIONS, ferme.RACINE / "journal.csv"):
            f.unlink(missing_ok=True)

    tearDown = setUp

    def id_de(self, type_):
        return next(a["id"] for a in ferme.anomalies(ferme.ouvrir()) if a["type"] == type_)

    def brut(self, p, code):
        return next(l["brut_dh"] for l in p["lignes"] if l["ouvrier"] == code)

    def test_toutes_les_erreurs_semees_et_aucune_autre(self):
        self.assertEqual({(a["type"], a["source"]) for a in ferme.anomalies(ferme.ouvrir())}, generer_donnees.ERREURS)

    def test_brut_calcule_a_la_main(self):
        p = ferme.paie(ferme.ouvrir())
        self.assertEqual(self.brut(p, "O-01"), 12 * 110)            # deux semaines pleines, nom en français puis en arabe
        self.assertEqual(self.brut(p, "O-06"), 11 * 120)            # un jour d'absence
        self.assertEqual(self.brut(p, "O-05"), 5 * 100 + 3 * 100 + 90 * 4)  # demi-journée inconnue non comptée, 90 caisses

    def test_case_vide_non_payee_en_silence(self):
        l = next(x for x in ferme.paie(ferme.ouvrir())["lignes"] if x["ouvrier"] == "O-03")
        self.assertEqual((l["jours"], l["cases_inconnues"], len(l["a_trancher"])), (5, 1, 1))

    def test_une_decision_change_la_paie_et_laisse_une_trace(self):
        avant = self.brut(ferme.paie(ferme.ouvrir()), "O-05")
        p = ferme.decider(self.id_de("demi_devenue_date"), "0.5", "chef d'équipe")
        self.assertEqual(self.brut(p, "O-05"), avant + 50)
        self.assertIn("chef d'équipe", (ferme.RACINE / "journal.csv").read_text("utf-8"))

    def test_nom_ambigu_attribue_apres_reponse(self):
        avant = self.brut(ferme.paie(ferme.ouvrir()), "O-03")
        self.assertEqual(self.brut(ferme.decider(self.id_de("nom_ambigu"), "O-03", "gérant"), "O-03"), avant + 6 * 105)

    def modifier(self, fichier, f):
        wb = load_workbook(ferme.DONNEES / fichier); f(wb); wb.save(ferme.DONNEES / fichier)

    def types(self):
        return [a["type"] for a in ferme.anomalies(ferme.ouvrir())]

    def test_un_ouvrier_n_est_jamais_paye_deux_fois_le_meme_jour(self):
        avant = self.brut(ferme.paie(ferme.ouvrir()), "O-02")
        p = ferme.decider(self.id_de("nom_ambigu"), "O-02", "gérant")   # mauvaise réponse
        self.assertEqual(self.brut(p, "O-02"), avant)
        self.assertEqual(p["statut"], "PROVISOIRE")
        with self.assertRaises(ValueError):
            ferme.decider(self.id_de("jour_en_double"), "ok", "gérant")
        ferme.decider(self.id_de("nom_ambigu"), "O-03", "gérant")       # la réponse se corrige
        self.assertNotIn("jour_en_double", self.types())

    def test_deux_demi_journees_sur_deux_lignes_sont_acceptees(self):
        def f(wb):
            ws = wb["S50"]
            ws["B5"] = "½"; ws["H5"] = 5.5
            ws.append(["Ahmed Benali", "½", "A", "A", "A", "A", "A", 0.5])
        self.modifier("pointage.xlsx", f)
        self.assertNotIn("jour_en_double", self.types())
        self.assertEqual(self.brut(ferme.paie(ferme.ouvrir()), "O-01"), 12 * 110)

    def test_une_ligne_inseree_ne_deplace_pas_une_decision(self):
        attendu = self.brut(ferme.decider(self.id_de("case_vide"), "1", "gérant"), "O-03")
        def f(wb):
            ws = wb["S49"]; ws.insert_rows(5)
            for c, v in enumerate(["Malika Saidi"] + ["A"] * 6 + [0], 1):
                ws.cell(5, c, v)
        self.modifier("pointage.xlsx", f)
        a = next(a for a in ferme.anomalies(ferme.ouvrir()) if a["type"] == "case_vide")
        self.assertEqual((a["source"], a["decision"]), ("pointage.xlsx!S49!E8", "1"))
        self.assertEqual(self.brut(ferme.paie(ferme.ouvrir()), "O-03"), attendu)

    def test_janvier_tombe_dans_la_bonne_annee(self):
        self.assertEqual((ferme.iso("07/12"), ferme.iso("05/01"), ferme.iso("05/01/2028"), ferme.iso("31/02")), ("2026-12-07", "2027-01-05", "2028-01-05", None))

    def test_n_importe_quelle_cellule_vide_pose_une_question_sans_planter(self):
        for fichier, feuille in (("ouvriers.xlsx", "Ouvriers"), ("traitements.xlsx", "Traitements"), ("recolte.xlsx", "Recolte"), ("factures.xlsx", "Factures"), ("stock.xlsx", "Stock"), ("stock.xlsx", "Programme")):
            nb = load_workbook(ferme.DONNEES / fichier)[feuille].max_column
            for c in range(1, nb + 1):
                with self.subTest(feuille=feuille, colonne=c):
                    generer_donnees.main()
                    self.modifier(fichier, lambda wb: wb[feuille].cell(2, c).__setattr__("value", None))
                    sources = {a["source"] for a in ferme.anomalies(ferme.ouvrir()) if a["type"] == "champ_manquant"}
                    self.assertIn(f"{fichier}!{feuille}!{chr(64 + c)}2", sources)
                    ferme.paie(ferme.ouvrir()); ferme.etat_stock(ferme.ouvrir())

    def test_l_ordre_des_colonnes_est_libre(self):
        def f(wb):
            ws = wb["Recolte"]
            for l in range(1, ws.max_row + 1):
                ws.cell(l, 1).value, ws.cell(l, 4).value = ws.cell(l, 4).value, ws.cell(l, 1).value
        self.modifier("recolte.xlsx", f)
        attendu = {(t, "recolte.xlsx!Recolte!D5" if t == "recolte_avant_delai" else src) for t, src in generer_donnees.ERREURS}
        self.assertEqual({(a["type"], a["source"]) for a in ferme.anomalies(ferme.ouvrir())}, attendu)

    def test_refus(self):
        for type_, v in (("case_vide", "3"), ("nom_ambigu", "Fatima"), ("sous_smag", "ok")):
            with self.assertRaises(ValueError):
                ferme.decider(self.id_de(type_), v, "x")

    def test_aucun_nom_ne_part_vers_claude(self):
        db = ferme.ouvrir()
        sortie = json.dumps([ferme.anomalies(db), ferme.paie(db), ferme.etat_stock(db)], ensure_ascii=False).lower()
        for _, nom, ar, *_ in generer_donnees.OUVRIERS:
            for mot in (nom + " " + ar).lower().split():
                self.assertNotIn(mot, sortie)


if __name__ == "__main__":
    unittest.main()
