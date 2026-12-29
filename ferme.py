"""Excel -> SQLite -> contrôles. Tout ce qui est calcul est ici, jamais dans le modèle.

Trois règles, reprises de Claude for Small Business :
  1. une case vide n'est pas un zéro ;  2. on signale, on ne corrige pas ;  3. un humain tranche.
Aucun nom d'ouvrier ne sort dans une anomalie : un code ou une cellule, rien d'autre.
"""
import hashlib, json, re, sqlite3, unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path
from statistics import median
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as col

RACINE = Path(__file__).parent
DONNEES, BASE, DECISIONS, SORTIES = RACINE / "donnees", RACINE / "ferme.db", RACINE / "decisions.json", RACINE / "sorties"
PARAMS = json.loads((RACINE / "parametres.json").read_text("utf-8"))

SCHEMA = """
CREATE TABLE ouvrier(code TEXT PRIMARY KEY, nom TEXT, nom_ar TEXT, tarif_jour REAL, tarif_caisse REAL);
CREATE TABLE pointage(ouvrier TEXT, jour TEXT, fraction REAL, caisses INTEGER, source TEXT PRIMARY KEY);
CREATE TABLE traitement(jour TEXT, parcelle TEXT, produit TEXT, dose REAL, surface REAL, quantite REAL, operateur TEXT, motif TEXT, delai INTEGER, ligne INTEGER);
CREATE TABLE recolte(jour TEXT, parcelle TEXT, lot TEXT, caisses INTEGER, kg REAL, ligne INTEGER);
CREATE TABLE compteur(jour TEXT, parcelle TEXT, m3 REAL, source TEXT);
CREATE TABLE facture(jour TEXT, numero TEXT, ice TEXT, fournisseur TEXT, ht REAL, tva REAL, ttc REAL, objet TEXT, ligne INTEGER);
CREATE TABLE stock(produit TEXT PRIMARY KEY, compte_le TEXT, quantite REAL, delai INTEGER, ligne INTEGER);
CREATE TABLE programme(jour TEXT, parcelle TEXT, produit TEXT, quantite REAL);
CREATE TABLE anomalie(id TEXT PRIMARY KEY, domaine TEXT, type TEXT, source TEXT, constat TEXT, question TEXT, ouvrier TEXT);
"""


def cle(texte):
    """« Saïd  OUALI » et « said ouali » donnent la même clé ; l'arabe est conservé."""
    t = unicodedata.normalize("NFKD", str(texte))
    return " ".join("".join(c for c in t if not unicodedata.combining(c)).lower().split())


def iso(v, annee=2026):
    if isinstance(v, (date, datetime)):
        return v.strftime("%Y-%m-%d")
    if m := re.fullmatch(r"(\d{1,2})/(\d{1,2})", str(v)):
        return f"{annee}-{int(m[2]):02d}-{int(m[1]):02d}"
    return date.fromisoformat(str(v)).isoformat()


def lire_case(v):
    """-> (fraction de journée, caisses, type d'anomalie)"""
    if v is None or str(v).strip() == "":
        return None, None, "case_vide"
    if isinstance(v, (date, datetime)):
        return None, None, "demi_devenue_date" if (v.day, v.month) in ((1, 2), (2, 1)) else "case_illisible"
    t = str(v).strip().lower()
    if t in ("1", "1.0", "x"):
        return 1.0, None, None
    if t in ("½", "1/2", "0.5", "0,5"):
        return 0.5, None, None
    if t in ("a", "0", "0.0"):
        return 0.0, None, None
    if m := re.fullmatch(r"t\s*(\d+)", t):
        return 0.0, int(m[1]), None
    return None, None, "case_illisible"


class Import:
    def __init__(self):
        BASE.unlink(missing_ok=True)
        self.db = sqlite3.connect(BASE); self.db.row_factory = sqlite3.Row
        self.db.executescript(SCHEMA)
        self.decisions = json.loads(DECISIONS.read_text("utf-8")) if DECISIONS.exists() else {}

    def signaler(self, domaine, type_, source, constat, question, ouvrier=None):
        id_ = hashlib.sha1(f"{type_}|{source}".encode()).hexdigest()[:6]
        self.db.execute("INSERT INTO anomalie VALUES(?,?,?,?,?,?,?)", (id_, domaine, type_, source, constat, question, ouvrier))
        return self.decisions.get(id_)

    def lignes(self, fichier, feuille):
        ws = load_workbook(DONNEES / fichier, data_only=True)[feuille]
        for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
            if any(v is not None for v in r):
                yield i, r

    def tout(self):
        db = self.db
        for i, r in self.lignes("ouvriers.xlsx", "Ouvriers"):
            db.execute("INSERT INTO ouvrier VALUES(?,?,?,?,?)", r[:5])
            if r[3] < PARAMS["smag_jour_dh"]:
                self.signaler("paie", "sous_smag", f"ouvriers.xlsx!Ouvriers!D{i}",
                              f"{r[0]} : tarif de {r[3]} DH/jour, sous le SMAG paramétré ({PARAMS['smag_jour_dh']} DH).",
                              "Quel est le bon tarif ? À corriger dans le fichier ouvriers.", r[0])
        self.pointage()
        for i, r in self.lignes("traitements.xlsx", "Traitements"):
            db.execute("INSERT INTO traitement VALUES(?,?,?,?,?,?,?,?,?,?)", (iso(r[0]), *r[1:9], i))
        for i, r in self.lignes("recolte.xlsx", "Recolte"):
            db.execute("INSERT INTO recolte VALUES(?,?,?,?,?,?)", (iso(r[0]), *r[1:5], i))
        for i, r in self.lignes("factures.xlsx", "Factures"):
            db.execute("INSERT INTO facture VALUES(?,?,?,?,?,?,?,?,?)", (iso(r[0]), *r[1:8], i))
        for i, r in self.lignes("stock.xlsx", "Stock"):
            db.execute("INSERT INTO stock VALUES(?,?,?,?,?)", (r[0], iso(r[1]), r[2], r[3], i))
        for _, r in self.lignes("stock.xlsx", "Programme"):
            db.execute("INSERT INTO programme VALUES(?,?,?,?)", (iso(r[0]), *r[1:4]))
        self.certification(); self.eau(); self.factures(); self.stock()
        db.commit()
        return db

    def trouver_ouvrier(self, nom):
        k = cle(nom)
        tous = self.db.execute("SELECT * FROM ouvrier").fetchall()
        exact = [o["code"] for o in tous if k in (cle(o["nom"]), cle(o["nom_ar"]))]
        return exact or [o["code"] for o in tous if cle(o["nom"]).startswith(k + " ")]

    def pointage(self):
        wb = load_workbook(DONNEES / "pointage.xlsx", data_only=True)
        for ws in wb:
            entete = next(r for r in range(1, 20) if ws.cell(r, 1).value == "Nom")
            cols = [c for c in range(2, ws.max_column + 1) if ws.cell(entete, c).value not in (None, "Total")]
            c_total = next(c for c in range(2, ws.max_column + 1) if ws.cell(entete, c).value == "Total")
            for l in range(entete + 1, ws.max_row + 1):
                nom = ws.cell(l, 1).value
                if not nom:
                    continue
                ici = f"pointage.xlsx!{ws.title}!"
                codes = self.trouver_ouvrier(nom)
                code = codes[0] if len(codes) == 1 else None
                if len(codes) > 1:
                    deja = {c for r in range(entete + 1, ws.max_row + 1) if r != l and ws.cell(r, 1).value for c in self.trouver_ouvrier(ws.cell(r, 1).value)}
                    indice = "".join(f" {c} a déjà une ligne cette semaine." for c in codes if c in deja)
                    code = self.signaler("paie", "nom_ambigu", f"{ici}A{l}", f"Le nom écrit correspond à {len(codes)} ouvriers : {', '.join(codes)}.{indice}", "De qui s'agit-il ? Répondre par un code.")
                elif not codes:
                    code = self.signaler("paie", "nom_inconnu", f"{ici}A{l}", "Le nom écrit n'est pas dans la liste des ouvriers.", "Nouvel ouvrier, ou nom mal écrit ? Répondre par un code existant.")
                somme, sur = 0, True
                for c in cols:
                    src = f"{ici}{col(c)}{l}"
                    jour = iso(ws.cell(entete, c).value)
                    fraction, caisses, pb = lire_case(ws.cell(l, c).value)
                    if pb:
                        qui = code or "ligne non attribuée"
                        constat, question = {
                            "case_vide": (f"{qui}, {jour} : case vide.", "Absent (0), demi (0.5) ou journée (1) ?"),
                            "demi_devenue_date": (f"{qui}, {jour} : Excel affiche une date ; sans doute « 1/2 » converti tout seul.", "Demi-journée (0.5) ?"),
                            "case_illisible": (f"{qui}, {jour} : valeur illisible.", "Absent (0), demi (0.5) ou journée (1) ?"),
                        }[pb]
                        d = self.signaler("paie", pb, src, constat, question, code)
                        fraction = float(d) if d is not None else None
                        sur = False
                    somme += (fraction or 0) + (1 if caisses else 0) if caisses is not None or fraction is not None else 0
                    self.db.execute("INSERT INTO pointage VALUES(?,?,?,?,?)", (code, jour, fraction, caisses, src))
                total = ws.cell(l, c_total).value
                # Comparer n'a de sens que si toute la ligne est lisible.
                if codes and sur and total is not None and not code is None and total != somme and not self._tache(ws, l, cols, total):
                    self.signaler("paie", "total_different", f"{ici}{col(c_total)}{l}", f"{code} : total écrit {total}, somme des cases {somme:g}.", "Quelle case est fausse ? Le calcul suit les cases.", code)

    @staticmethod
    def _tache(ws, l, cols, total):
        """Certains totaux ne comptent que les journées, pas les jours à la tâche : accepté."""
        jours = sum(lire_case(ws.cell(l, c).value)[0] or 0 for c in cols)
        return any(lire_case(ws.cell(l, c).value)[1] for c in cols) and total == jours

    def certification(self):
        T, R = "traitements.xlsx!Traitements!", "recolte.xlsx!Recolte!"
        for t in self.db.execute("SELECT * FROM traitement").fetchall():
            for champ, c in (("operateur", "G"), ("motif", "H"), ("delai", "I")):
                if t[champ] is None:
                    self.signaler("certification", "champ_manquant", f"{T}{c}{t['ligne']}", f"Traitement du {t['jour']} sur {t['parcelle']} : « {champ} » manque.", "Quelle est la valeur ? À demander sur le terrain, pas à deviner.")
            if t["quantite"] is not None and abs(t["quantite"] - t["dose"] * t["surface"]) > 0.05 * t["dose"] * t["surface"]:
                self.signaler("certification", "quantite_incoherente", f"{T}F{t['ligne']}", f"{t['parcelle']}, {t['jour']} : {t['quantite']:g} L notés, {t['dose'] * t['surface']:g} L attendus ({t['dose']:g} L/ha × {t['surface']:g} ha).", "Virgule oubliée ou vraie quantité ?")
        for r in self.db.execute("""SELECT r.*, t.produit, t.jour AS traite, t.delai FROM recolte r JOIN traitement t
                ON t.parcelle=r.parcelle AND t.jour<=r.jour AND julianday(r.jour)-julianday(t.jour) < t.delai""").fetchall():
            ecart = (date.fromisoformat(r["jour"]) - date.fromisoformat(r["traite"])).days
            self.signaler("certification", "recolte_avant_delai", f"{R}A{r['ligne']}", f"Lot {r['lot']} ({r['parcelle']}) récolté {ecart} jours après {r['produit']} ; délai noté : {r['delai']} jours.", "Bloquer le lot et vérifier les deux dates avant toute expédition.")

    def eau(self):
        ws = load_workbook(DONNEES / "irrigation.xlsx", data_only=True)["Compteurs"]
        for c in range(2, ws.max_column + 1):
            p, dernier, deltas = ws.cell(1, c).value, None, []
            for l in range(2, ws.max_row + 1):
                jour, v, src = iso(ws.cell(l, 1).value), ws.cell(l, c).value, f"irrigation.xlsx!Compteurs!{col(c)}{l}"
                self.db.execute("INSERT INTO compteur VALUES(?,?,?,?)", (jour, p, v, src))
                if v is None:
                    self.signaler("eau", "releve_manquant", src, f"{p}, {jour} : pas de relevé.", "Compteur non lu ou en panne ?")
                elif dernier and v < dernier[1]:
                    self.signaler("eau", "compteur_recule", src, f"{p}, {jour} : index {v:g}, plus bas que le précédent ({dernier[1]:g}).", "Erreur de lecture ou compteur changé ?")
                else:
                    if dernier:
                        deltas.append(((v - dernier[1]) / (l - dernier[0]), src, jour))
                    dernier = (l, v)
            m = median(d[0] for d in deltas)
            for d, src, jour in deltas:
                if d > PARAMS["eau_seuil_multiple"] * m:
                    self.signaler("eau", "releve_aberrant", src, f"{p}, {jour} : {d:g} m³ en un jour, contre {m:g} d'habitude.", "Fuite, vanne ouverte ou erreur de saisie ?")

    def factures(self):
        F, vues = "factures.xlsx!Factures!", {}
        for f in self.db.execute("SELECT * FROM facture ORDER BY ligne").fetchall():
            k = (f["ice"], re.sub(r"\W", "", f["numero"]).lower(), f["ttc"])
            if k in vues:
                self.signaler("factures", "facture_en_double", f"{F}B{f['ligne']}", f"Facture {f['numero']} ({f['ttc']:g} DH) : semble déjà saisie ligne {vues[k]}.", "Même facture ? Ne pas payer deux fois.")
            vues.setdefault(k, f["ligne"])
            if abs(f["ht"] + f["tva"] - f["ttc"]) > 0.01:
                self.signaler("factures", "total_facture_faux", f"{F}G{f['ligne']}", f"Facture {f['numero']} : HT + TVA = {f['ht'] + f['tva']:g} DH, TTC noté {f['ttc']:g} DH.", "Relire la facture papier.")
            if not re.fullmatch(r"\d{15}", str(f["ice"] or "")):
                self.signaler("factures", "ice_invalide", f"{F}C{f['ligne']}", f"Facture {f['numero']} : l'ICE n'a pas 15 chiffres.", "Demander l'ICE au fournisseur.")

    def stock(self):
        for s in etat_stock(self.db):
            if s["manque_l"] > 0:
                self.signaler("stock", "stock_insuffisant", f"stock.xlsx!Stock!C{s['ligne']}", f"{s['produit']} : {s['stock_l']:g} L comptés, {s['besoin_l']:g} L prévus ; rupture le {s['rupture']}, " + (f"commande déjà en retard (il fallait commander le {s['commander_avant']})." if s['commander_avant'] < s['compte_le'] else f"commander avant le {s['commander_avant']}."), f"Commander au moins {s['manque_l']:g} L ?")


def etat_stock(db):
    """Besoin = programme de traitement, pas vitesse de vente : une ferme ne vend pas ses intrants."""
    res = []
    for s in db.execute("SELECT * FROM stock").fetchall():
        reste, rupture, besoin = s["quantite"], None, 0
        for p in db.execute("SELECT * FROM programme WHERE produit=? AND jour>=? ORDER BY jour", (s["produit"], s["compte_le"])):
            reste -= p["quantite"]; besoin += p["quantite"]
            if reste < 0 and not rupture:
                rupture = p["jour"]
        res.append({"produit": s["produit"], "compte_le": s["compte_le"], "stock_l": s["quantite"], "besoin_l": besoin, "manque_l": max(0, -reste), "rupture": rupture,
                    "commander_avant": rupture and (date.fromisoformat(rupture) - timedelta(s["delai"])).isoformat(), "ligne": s["ligne"]})
    return res


def ouvrir():
    return Import().tout()


def anomalies(db, domaine=None):
    dec = json.loads(DECISIONS.read_text("utf-8")) if DECISIONS.exists() else {}
    q = db.execute("SELECT * FROM anomalie WHERE ?1 IS NULL OR domaine=?1 ORDER BY domaine, source", (domaine,))
    return [{**{k: a[k] for k in ("id", "domaine", "type", "source", "constat", "question")}, "decision": dec.get(a["id"])} for a in q]


def paie(db):
    """Brut seulement. CNSS, AMO et impôt restent au comptable."""
    ouvertes = {}
    for a in db.execute("SELECT id, ouvrier, type FROM anomalie WHERE domaine='paie' AND ouvrier IS NOT NULL"):
        ouvertes.setdefault(a["ouvrier"], []).append(a["id"])
    tranchees = set(json.loads(DECISIONS.read_text("utf-8"))) if DECISIONS.exists() else set()
    lignes = []
    for o in db.execute("""SELECT o.code, o.tarif_jour, o.tarif_caisse, COALESCE(SUM(p.fraction),0) j, COALESCE(SUM(p.caisses),0) c,
            SUM(p.source IS NOT NULL AND p.fraction IS NULL AND p.caisses IS NULL) inconnues FROM ouvrier o LEFT JOIN pointage p ON p.ouvrier=o.code GROUP BY o.code"""):
        lignes.append({"ouvrier": o["code"], "jours": o["j"], "caisses": o["c"], "brut_dh": round(o["j"] * o["tarif_jour"] + o["c"] * o["tarif_caisse"], 2),
                       "cases_inconnues": o["inconnues"], "a_trancher": [i for i in ouvertes.get(o["code"], []) if i not in tranchees]})
    non_attribuees = db.execute("SELECT COUNT(DISTINCT substr(source,1,18)||substr(source,20)) FROM pointage WHERE ouvrier IS NULL").fetchone()[0]
    ouvertes_total = [a["id"] for a in anomalies(db, "paie") if a["decision"] is None]
    return {"lignes": lignes, "total_brut_dh": round(sum(l["brut_dh"] for l in lignes), 2), "lignes_de_pointage_non_attribuees": non_attribuees,
            "a_trancher": ouvertes_total, "statut": "PROVISOIRE" if ouvertes_total else "PRET POUR VALIDATION"}


def decider(id_, valeur, decide_par):
    db = ouvrir()
    a = db.execute("SELECT * FROM anomalie WHERE id=?", (id_,)).fetchone()
    if not a:
        raise ValueError(f"Anomalie inconnue : {id_}")
    if a["type"] == "sous_smag":
        raise ValueError("Un tarif sous le SMAG ne se valide pas : corriger le fichier ouvriers.")
    if a["type"] in ("case_vide", "case_illisible", "demi_devenue_date") and str(valeur) not in ("0", "0.5", "1"):
        raise ValueError("Valeur attendue : 0, 0.5 ou 1")
    if a["type"] in ("nom_ambigu", "nom_inconnu") and not db.execute("SELECT 1 FROM ouvrier WHERE code=?", (valeur,)).fetchone():
        raise ValueError("Valeur attendue : un code ouvrier existant")
    dec = json.loads(DECISIONS.read_text("utf-8")) if DECISIONS.exists() else {}
    dec[id_] = str(valeur)
    DECISIONS.write_text(json.dumps(dec, ensure_ascii=False, indent=1), "utf-8")
    with open(RACINE / "journal.csv", "a", encoding="utf-8") as j:
        j.write(f"{datetime.now():%Y-%m-%d %H:%M};{id_};{a['source']};{valeur};{decide_par}\n")
    return paie(ouvrir())


def exporter_paie(db):
    """Les noms sont ajoutés ici, sur la machine de la ferme. Le modèle ne les voit pas."""
    p = paie(db); SORTIES.mkdir(exist_ok=True)
    noms = {o["code"]: o["nom"] for o in db.execute("SELECT code, nom FROM ouvrier")}
    wb = Workbook(); ws = wb.active; ws.title = "Paie"
    ws.append([f"Préparation de la paie : {p['statut']}"]); ws.append(["Code", "Nom", "Jours", "Caisses", "Brut (DH)", "Points à trancher"])
    for l in p["lignes"]:
        ws.append([l["ouvrier"], noms[l["ouvrier"]], l["jours"], l["caisses"], l["brut_dh"], len(l["a_trancher"])])
    n = ws.max_row
    ws.append(["Total", None, f"=SUM(C3:C{n})", f"=SUM(D3:D{n})", f"=SUM(E3:E{n})"])
    ws.column_dimensions["B"].width = 26
    chemin = SORTIES / "paie.xlsx"; wb.save(chemin)
    return {"fichier": str(chemin), "statut": p["statut"], "total_brut_dh": p["total_brut_dh"]}


if __name__ == "__main__":
    db = ouvrir()
    for a in anomalies(db):
        print(f"[{a['id']}] {a['domaine']:<13} {a['source']:<38} {a['constat']}")
    p = paie(db)
    print(f"\nPaie {p['statut']} : {p['total_brut_dh']} DH brut, {len(p['a_trancher'])} points à trancher")
