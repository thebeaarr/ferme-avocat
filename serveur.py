"""Serveur MCP local : le pont entre Claude et les classeurs de la ferme.

Claude reçoit des codes (O-03), des cellules et des totaux. Ni noms, ni classeurs bruts.
"""
from mcp.server.fastmcp import FastMCP
import ferme

mcp = FastMCP("ferme")


@mcp.tool()
def lister_anomalies(domaine: str | None = None) -> list[dict]:
    """Points à trancher, avec la cellule d'origine. domaine : paie, factures, stock, certification, eau (vide = tous)."""
    return ferme.anomalies(ferme.ouvrir(), domaine)


@mcp.tool()
def preparer_paie() -> dict:
    """Jours, caisses et brut par ouvrier (codes seulement). Ne calcule ni CNSS, ni AMO, ni impôt."""
    return ferme.paie(ferme.ouvrir())


@mcp.tool()
def etat_stock() -> list[dict]:
    """Stock compté contre besoins du programme de traitement, date de rupture, date limite de commande."""
    return ferme.etat_stock(ferme.ouvrir())


@mcp.tool()
def registre_traitements(parcelle: str | None = None) -> list[dict]:
    """Traitements enregistrés, tels quels : un champ null est un champ manquant."""
    q = ferme.ouvrir().execute("SELECT * FROM traitement WHERE ?1 IS NULL OR parcelle=?1 ORDER BY jour", (parcelle,))
    return [dict(r) for r in q]


@mcp.tool()
def enregistrer_decision(id_anomalie: str, valeur: str, decide_par: str) -> dict:
    """ÉCRIT la réponse donnée par une personne à UN point précis, avec une trace. Jamais une valeur supposée. Renvoie la paie recalculée."""
    return ferme.decider(id_anomalie, valeur, decide_par)


@mcp.tool()
def exporter_paie() -> dict:
    """ÉCRIT la fiche de paie Excel sur la machine de la ferme (les noms y sont ajoutés localement). Demander un oui avant."""
    return ferme.exporter_paie(ferme.ouvrir())


if __name__ == "__main__":
    mcp.run()
