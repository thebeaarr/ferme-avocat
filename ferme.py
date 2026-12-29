"""Excel -> SQLite -> contrôles. Tout ce qui est calcul est ici, jamais dans le modèle.

Trois règles, reprises de Claude for Small Business :
  1. une case vide n'est pas un zéro ;  2. on signale, on ne corrige pas ;  3. un humain tranche.
Aucun nom d'ouvrier ne sort dans une anomalie : un code ou une cellule, rien d'autre.
"""
import csv, hashlib, json, re, sqlite3, unicodedata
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


def iso(v):
    """Date ISO, ou None si la valeur n'est pas une date. « 05/01 » prend l'année de la saison en cours."""
    if isinstance(v, (date, datetime)):
        return v.strftime("%Y-%m-%d")
    t = str(v or "").strip()
    try:
        if m := re.fullmatch(r"(\d{1,2})/(\d{1,2})(?:/(\d{4}))?", t):
            jour, mois = int(m[1]), int(m[2])
            if m[3]:
                return date(int(m[3]), mois, jour).isoformat()
            debut = date.fromisoformat(PARAMS["debut_saison"])
            d = date(debut.year, mois, jour)
            return (d if d >= debut else date(debut.year + 1, mois, jour)).isoformat()
        return date.fromisoformat(t).isoformat()
    except ValueError:
        return None


def nombre(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    try:
        return float(str(v).replace(",", ".").replace(" ", ""))
    except ValueError:
        return None


def texte(v):
    return str(v).strip() or None if v is not None else None


# Colonnes reconnues par le début de leur titre : leur ordre dans le classeur n'a pas d'importance.
OUVRIERS = {"code": ("Code", texte), "nom": ("Nom", texte), "nom_ar": ("الاسم", texte), "tarif_jour": ("Tarif jour", nombre), "tarif_caisse": ("Tarif caisse", nombre)}
TRAITEMENTS = {"jour": ("Date", iso), "parcelle": ("Parcelle", texte), "produit": ("Produit", texte), "dose": ("Dose", nombre), "surface": ("Surface", nombre),
               "quantite": ("Quantité", nombre), "operateur": ("Opérateur", texte), "motif": ("Motif", texte), "delai": ("Délai avant récolte", nombre)}
RECOLTE = {"jour": ("Date", iso), "parcelle": ("Parcelle", texte), "lot": ("Lot", texte), "caisses": ("Caisses", nombre), "kg": ("Poids", nombre)}
FACTURES = {"jour": ("Date", iso), "numero": ("Numéro", texte), "ice": ("ICE", texte), "fournisseur": ("Fournisseur", texte), "ht": ("HT", nombre),
            "tva": ("TVA", nombre), "ttc": ("TTC", nombre), "objet": ("Objet", texte)}
STOCK = {"produit": ("Produit", texte), "compte_le": ("Compté le", iso), "quantite": ("Quantité", nombre), "delai": ("Délai livraison", nombre)}
PROGRAMME = {"jour": ("Date prévue", iso), "parcelle": ("Parcelle", texte), "produit": ("Produit", texte), "quantite": ("Quantité", nombre)}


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
        self.vues, self.cols = {}, {}

    def signaler(self, domaine, type_, source, constat, question, ouvrier=None, empreinte=None):
        """Enregistre une anomalie et renvoie la décision déjà prise, s'il y en a une.

        L'identifiant vient du contenu, pas de la cellule : si quelqu'un insère une ligne
        dans Excel, une ancienne réponse ne peut pas glisser sur une autre personne.
        """
        k = f"{type_}|{empreinte or constat}"
        self.vues[k] = n = self.vues.get(k, 0) + 1
        id_ = hashlib.sha1(f"{k}|{n}".encode()).hexdigest()[:8]
        self.db.execute("INSERT INTO anomalie VALUES(?,?,?,?,?,?,?)", (id_, domaine, type_, source, constat, question, ouvrier))
        return self.decisions.get(id_)

    def table(self, domaine, fichier, feuille, champs, unique=None):
        """Lit une feuille. Une cellule vide ou illisible devient None et est signalée, jamais remplacée."""
        ws = load_workbook(DONNEES / fichier, data_only=True)[feuille]
        titres = {c: cle(ws.cell(1, c).value or "") for c in range(1, ws.max_column + 1)}
        cols = {}
        for champ, (titre, _) in champs.items():
            cols[champ] = next((c for c, t in titres.items() if t.startswith(cle(titre))), None)
            if cols[champ] is None:
                raise ValueError(f"{fichier}, feuille {feuille} : colonne « {titre} » introuvable.")
        self.cols[feuille] = cols
        deja = set()
        for i in range(2, ws.max_row + 1):
            brut = {ch: ws.cell(i, c).value for ch, c in cols.items()}
            if all(v is None for v in brut.values()):
                continue
            ligne = {ch: champs[ch][1](v) for ch, v in brut.items()}
            code = ligne.get("code")
            # Pour la liste des ouvriers, le code seul : jamais le nom.
            repere = (code or "code absent") if "code" in champs else ", ".join(str(v) for v in list(ligne.values())[:2] if v is not None)
            for ch, v in ligne.items():
                if v is None:
                    self.signaler(domaine, "champ_manquant", f"{fichier}!{feuille}!{col(cols[ch])}{i}", f"{feuille}, {repere} : « {champs[ch][0]} » manque ou est illisible.",
                                  "Quelle est la valeur ? La demander, puis corriger le classeur.", code)
            if unique:
                if ligne[unique] is None:
                    continue
                if ligne[unique] in deja:
                    self.signaler(domaine, "ligne_repetee", f"{fichier}!{feuille}!{col(cols[unique])}{i}", f"{feuille} : {ligne[unique]} apparaît deux fois ; seule la première ligne est lue.", "Quelle ligne garder ? Corriger le classeur.", code)
                    continue
                deja.add(ligne[unique])
            yield i, ligne

    def ou(self, fichier, feuille, champ, ligne):
        return f"{fichier}!{feuille}!{col(self.cols[feuille][champ])}{ligne}"

    def ranger(self, table, ligne, i=None):
        v = {**ligne, **({"ligne": i} if i else {})}
        self.db.execute(f"INSERT INTO {table}({','.join(v)}) VALUES({','.join('?' * len(v))})", tuple(v.values()))

    def tout(self):
        for i, o in self.table("paie", "ouvriers.xlsx", "Ouvriers", OUVRIERS, "code"):
            self.ranger("ouvrier", o)
            if o["tarif_jour"] is not None and o["tarif_jour"] < PARAMS["smag_jour_dh"]:
                self.signaler("paie", "sous_smag", self.ou("ouvriers.xlsx", "Ouvriers", "tarif_jour", i),
                              f"{o['code']} : tarif de {o['tarif_jour']:g} DH/jour, sous le SMAG paramétré ({PARAMS['smag_jour_dh']} DH).",
                              "Quel est le bon tarif ? À corriger dans le fichier ouvriers.", o["code"])
        self.pointage()
        for table, domaine, fichier, feuille, champs in (
            ("traitement", "certification", "traitements.xlsx", "Traitements", TRAITEMENTS), ("recolte", "certification", "recolte.xlsx", "Recolte", RECOLTE),
            ("facture", "factures", "factures.xlsx", "Factures", FACTURES), ("stock", "stock", "stock.xlsx", "Stock", STOCK)):
            for i, ligne in self.table(domaine, fichier, feuille, champs, "produit" if table == "stock" else None):
                self.ranger(table, ligne, i)
        for _, ligne in self.table("stock", "stock.xlsx", "Programme", PROGRAMME):
            self.ranger("programme", ligne)
        self.certification(); self.eau(); self.factures(); self.stock()
        self.db.commit()
        return self.db

    def trouver_ouvrier(self, nom):
        k = cle(nom)
        tous = [dict(o) for o in self.db.execute("SELECT * FROM ouvrier")]
        exact = [o["code"] for o in tous if k in (cle(o["nom"] or ""), cle(o["nom_ar"] or ""))]
        return exact or [o["code"] for o in tous if cle(o["nom"] or "").startswith(k + " ")]

    def pointage(self):
        occupe = {}  # (ouvrier, jour) -> part de journée déjà comptée
        for ws in load_workbook(DONNEES / "pointage.xlsx", data_only=True):
            entete = next((r for r in range(1, 20) if ws.cell(r, 1).value == "Nom"), None)
            if entete is None:
                raise ValueError(f"pointage.xlsx, feuille {ws.title} : ligne de titre « Nom » introuvable.")
            ici, jours, c_total = f"pointage.xlsx!{ws.title}!", {}, None
            for c in range(2, ws.max_column + 1):
                titre = ws.cell(entete, c).value
                if titre == "Total":
                    c_total = c
                elif titre is not None:
                    jours[c] = iso(titre)
                    if jours[c] is None:
                        del jours[c]
                        self.signaler("paie", "date_illisible", f"{ici}{col(c)}{entete}", f"Feuille {ws.title}, colonne {col(c)} : date illisible, colonne non comptée.", "Quel jour ? Corriger le titre dans le classeur.")
            semaine = min(jours.values(), default=ws.title)
            noms = {l: ws.cell(l, 1).value for l in range(entete + 1, ws.max_row + 1) if ws.cell(l, 1).value}
            for l, nom in noms.items():
                valeurs = {c: ws.cell(l, c).value for c in jours}
                qui_empreinte = f"{cle(nom)}|{semaine}|{list(valeurs.values())}"
                codes = self.trouver_ouvrier(nom)
                code = codes[0] if len(codes) == 1 else None
                if len(codes) > 1:
                    deja = {c for r, n in noms.items() if r != l for c in self.trouver_ouvrier(n)}
                    indice = "".join(f" {c} a déjà une ligne cette semaine." for c in codes if c in deja)
                    code = self.signaler("paie", "nom_ambigu", f"{ici}A{l}", f"Le nom écrit correspond à {len(codes)} ouvriers : {', '.join(codes)}.{indice}", "De qui s'agit-il ? Répondre par un code.", empreinte=qui_empreinte)
                elif not codes:
                    code = self.signaler("paie", "nom_inconnu", f"{ici}A{l}", "Le nom écrit n'est pas dans la liste des ouvriers.",
                                         "Nom mal écrit : répondre par un code existant. Nouvel ouvrier : l'ajouter d'abord au fichier ouvriers.", empreinte=qui_empreinte)
                cases, sur = {}, True
                for c, jour in jours.items():
                    fraction, caisses, pb = lire_case(valeurs[c])
                    if pb:
                        qui = code or "ligne non attribuée"
                        constat, question = {
                            "case_vide": (f"{qui}, {jour} : case vide.", "Absent (0), demi (0.5) ou journée (1) ?"),
                            "demi_devenue_date": (f"{qui}, {jour} : Excel affiche une date ; sans doute « 1/2 » converti tout seul.", "Demi-journée (0.5) ?"),
                            "case_illisible": (f"{qui}, {jour} : valeur illisible.", "Absent (0), demi (0.5) ou journée (1) ?"),
                        }[pb]
                        d = self.signaler("paie", pb, f"{ici}{col(c)}{l}", constat, question, code, f"{cle(nom)}|{jour}|{valeurs[c]}")
                        fraction, sur = (float(d) if d is not None else None), False
                    cases[c] = (jour, fraction, caisses)
                part = {c: 1 if caisses else fraction or 0 for c, (_, fraction, caisses) in cases.items()}
                total = ws.cell(l, c_total).value if c_total else None
                # Un total peut ne compter que les journées, pas les jours à la tâche.
                possibles = {sum(part.values()), sum(f or 0 for _, f, _ in cases.values())}
                if code and sur and total is not None and total not in possibles:
                    self.signaler("paie", "total_different", f"{ici}{col(c_total)}{l}", f"{code} : total écrit {total}, somme des cases {sum(part.values()):g}.",
                                  "Quelle case est fausse ? Le calcul suit les cases.", code, f"{code}|{semaine}|{total}|{list(valeurs.values())}")
                if code:
                    trop = [jour for c, (jour, _, _) in cases.items() if part[c] and occupe.get((code, jour), 0) + part[c] > 1]
                    if trop:
                        self.signaler("paie", "jour_en_double", f"{ici}A{l}", f"{code} dépasse une journée sur {len(trop)} jour(s), à partir du {min(trop)} : une autre ligne le compte déjà. Cette ligne n'est pas payée.",
                                      "Mauvais ouvrier, ou ligne recopiée ? Changer la réponse sur le nom, ou corriger le classeur.", code)
                        code = None
                    else:
                        for c, (jour, _, _) in cases.items():
                            occupe[code, jour] = occupe.get((code, jour), 0) + part[c]
                for c, (jour, fraction, caisses) in cases.items():
                    self.db.execute("INSERT INTO pointage VALUES(?,?,?,?,?)", (code, jour, fraction, caisses, f"{ici}{col(c)}{l}"))

    def certification(self):
        for t in self.db.execute("SELECT * FROM traitement").fetchall():
            if None in (t["quantite"], t["dose"], t["surface"]):
                continue
            if abs(t["quantite"] - t["dose"] * t["surface"]) > 0.05 * t["dose"] * t["surface"]:
                self.signaler("certification", "quantite_incoherente", self.ou("traitements.xlsx", "Traitements", "quantite", t["ligne"]), f"{t['parcelle']}, {t['jour']} : {t['quantite']:g} L notés, {t['dose'] * t['surface']:g} L attendus ({t['dose']:g} L/ha × {t['surface']:g} ha).", "Virgule oubliée ou vraie quantité ?")
        for r in self.db.execute("""SELECT r.*, t.produit, t.jour AS traite, t.delai FROM recolte r JOIN traitement t
                ON t.parcelle=r.parcelle AND t.jour<=r.jour AND julianday(r.jour)-julianday(t.jour) < t.delai""").fetchall():
            ecart = (date.fromisoformat(r["jour"]) - date.fromisoformat(r["traite"])).days
            self.signaler("certification", "recolte_avant_delai", self.ou("recolte.xlsx", "Recolte", "jour", r["ligne"]), f"Lot {r['lot']} ({r['parcelle']}) récolté {ecart} jours après {r['produit']} ; délai noté : {r['delai']} jours.", "Bloquer le lot et vérifier les deux dates avant toute expédition.")

    def eau(self):
        ws = load_workbook(DONNEES / "irrigation.xlsx", data_only=True)["Compteurs"]
        for c in range(2, ws.max_column + 1):
            p, dernier, deltas = ws.cell(1, c).value, None, []
            for l in range(2, ws.max_row + 1):
                jour, v, src = iso(ws.cell(l, 1).value), nombre(ws.cell(l, c).value), f"irrigation.xlsx!Compteurs!{col(c)}{l}"
                self.db.execute("INSERT INTO compteur VALUES(?,?,?,?)", (jour, p, v, src))
                if v is None:
                    self.signaler("eau", "releve_manquant", src, f"{p}, {jour} : pas de relevé.", "Compteur non lu ou en panne ?")
                elif dernier and v < dernier[1]:
                    self.signaler("eau", "compteur_recule", src, f"{p}, {jour} : index {v:g}, plus bas que le précédent ({dernier[1]:g}).", "Erreur de lecture ou compteur changé ?")
                else:
                    if dernier:
                        deltas.append(((v - dernier[1]) / (l - dernier[0]), src, jour))
                    dernier = (l, v)
            m = median(d[0] for d in deltas) if deltas else 0
            for d, src, jour in deltas:
                if m and d > PARAMS["eau_seuil_multiple"] * m:
                    self.signaler("eau", "releve_aberrant", src, f"{p}, {jour} : {d:g} m³ en un jour, contre {m:g} d'habitude.", "Fuite, vanne ouverte ou erreur de saisie ?")

    def factures(self):
        vues = {}
        for f in self.db.execute("SELECT * FROM facture ORDER BY ligne").fetchall():
            k = (f["ice"], re.sub(r"\W", "", f["numero"] or "").lower(), f["ttc"])
            if None not in k and k[1] and k in vues:
                self.signaler("factures", "facture_en_double", self.ou("factures.xlsx", "Factures", "numero", f["ligne"]), f"Facture {f['numero']} ({f['ttc']:g} DH) : semble déjà saisie ligne {vues[k]}.", "Même facture ? Ne pas payer deux fois.")
            vues.setdefault(k, f["ligne"])
            if None not in (f["ht"], f["tva"], f["ttc"]) and abs(f["ht"] + f["tva"] - f["ttc"]) > 0.01:
                self.signaler("factures", "total_facture_faux", self.ou("factures.xlsx", "Factures", "ttc", f["ligne"]), f"Facture {f['numero']} : HT + TVA = {f['ht'] + f['tva']:g} DH, TTC noté {f['ttc']:g} DH.", "Relire la facture papier.")
            if f["ice"] and not re.fullmatch(r"\d{15}", f["ice"]):
                self.signaler("factures", "ice_invalide", self.ou("factures.xlsx", "Factures", "ice", f["ligne"]), f"Facture {f['numero']} : l'ICE n'a pas 15 chiffres.", "Demander l'ICE au fournisseur.")

    def stock(self):
        for s in etat_stock(self.db):
            if s["manque_l"]:
                self.signaler("stock", "stock_insuffisant", self.ou("stock.xlsx", "Stock", "quantite", s["ligne"]), f"{s['produit']} : {s['stock_l']:g} L comptés, {s['besoin_l']:g} L prévus ; rupture le {s['rupture']}, " + ("délai de livraison inconnu." if not s['commander_avant'] else f"commande déjà en retard (il fallait commander le {s['commander_avant']})." if s['commander_avant'] < s['compte_le'] else f"commander avant le {s['commander_avant']}."), f"Commander au moins {s['manque_l']:g} L ?")


def etat_stock(db):
    """Besoin = programme de traitement, pas vitesse de vente : une ferme ne vend pas ses intrants."""
    res = []
    for s in db.execute("SELECT * FROM stock").fetchall():
        if s["quantite"] is None or s["compte_le"] is None:  # comptage inconnu : on ne conclut rien
            res.append({"produit": s["produit"], "compte_le": s["compte_le"], "stock_l": s["quantite"], "besoin_l": None, "manque_l": None, "rupture": None, "commander_avant": None, "ligne": s["ligne"]})
            continue
        reste, rupture, besoin = s["quantite"], None, 0
        for p in db.execute("SELECT * FROM programme WHERE produit=? AND jour>=? AND quantite IS NOT NULL ORDER BY jour", (s["produit"], s["compte_le"])):
            reste -= p["quantite"]; besoin += p["quantite"]
            if reste < 0 and not rupture:
                rupture = p["jour"]
        res.append({"produit": s["produit"], "compte_le": s["compte_le"], "stock_l": s["quantite"], "besoin_l": besoin, "manque_l": max(0, -reste), "rupture": rupture,
                    "commander_avant": rupture and s["delai"] is not None and (date.fromisoformat(rupture) - timedelta(s["delai"])).isoformat() or None, "ligne": s["ligne"]})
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
        du = [(o["j"], o["tarif_jour"]), (o["c"], o["tarif_caisse"])]
        brut = None if any(n and t is None for n, t in du) else round(sum(n * (t or 0) for n, t in du), 2)
        lignes.append({"ouvrier": o["code"], "jours": o["j"], "caisses": o["c"], "brut_dh": brut,
                       "cases_inconnues": o["inconnues"], "a_trancher": [i for i in ouvertes.get(o["code"], []) if i not in tranchees]})
    non_attribuees = len({re.sub(r"[A-Z]+(\d+)$", r"\1", r["source"]) for r in db.execute("SELECT source FROM pointage WHERE ouvrier IS NULL")})
    ouvertes_total = [a["id"] for a in anomalies(db, "paie") if a["decision"] is None]
    return {"lignes": lignes, "total_brut_dh": round(sum(l["brut_dh"] or 0 for l in lignes), 2), "lignes_de_pointage_non_attribuees": non_attribuees,
            "a_trancher": ouvertes_total, "statut": "PROVISOIRE" if ouvertes_total else "PRET POUR VALIDATION"}


def decider(id_, valeur, decide_par):
    db = ouvrir()
    a = db.execute("SELECT * FROM anomalie WHERE id=?", (id_,)).fetchone()
    if not a:
        raise ValueError(f"Anomalie inconnue : {id_}")
    if a["type"] in ("sous_smag", "jour_en_double", "date_illisible", "ligne_repetee") or (a["type"], a["domaine"]) == ("champ_manquant", "paie"):
        raise ValueError("Ce point ne se valide pas ici : corriger le classeur (ou la réponse sur le nom), puis relancer.")
    if a["type"] in ("case_vide", "case_illisible", "demi_devenue_date") and str(valeur) not in ("0", "0.5", "1"):
        raise ValueError("Valeur attendue : 0, 0.5 ou 1")
    if a["type"] in ("nom_ambigu", "nom_inconnu") and not db.execute("SELECT 1 FROM ouvrier WHERE code=?", (valeur,)).fetchone():
        raise ValueError("Valeur attendue : un code ouvrier existant")
    dec = json.loads(DECISIONS.read_text("utf-8")) if DECISIONS.exists() else {}
    dec[id_] = str(valeur)
    DECISIONS.write_text(json.dumps(dec, ensure_ascii=False, indent=1), "utf-8")
    with open(RACINE / "journal.csv", "a", encoding="utf-8", newline="") as j:
        csv.writer(j, delimiter=";").writerow([f"{datetime.now():%Y-%m-%d %H:%M}", id_, a["source"], valeur, decide_par])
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
