import json, sys, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))
import ferme, generer_donnees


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
