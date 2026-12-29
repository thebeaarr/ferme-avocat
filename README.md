# Claude for Small Business, adapté à une ferme d'avocats

Réponse au challenge de stage. **Toutes les données sont fictives.**

Le plugin d'Anthropic (v1.35.4) sait déjà lire Excel et CSV. Ce qui lui manque, c'est la
logique d'une ferme : paie à la journée et à la caisse, intrants, registres. Cette démo
remplace ces parties-là et garde ses règles de prudence.

**Le circuit :** classeurs Excel → base SQL et contrôles → Claude explique et pose une question
à la fois → une personne tranche → fiche Excel. Claude ne fait aucun calcul et ne reçoit que
des codes d'ouvriers, pas les noms.

| Besoin | Dans Claude for Small Business | Ici |
|---|---|---|
| Paie | Heures supplémentaires, Gusto | Journées, demi-journées, caisses ; s'arrête au brut |
| Stock | Vitesse de vente | Programme de traitement |
| Factures | Photos, PDF, doublons | Doublons, totaux et ICE dans Excel |
| Certification | Rien | Registres incomplets, doses, délais avant récolte |

**Pour lire sans rien installer :** [une vraie session avec Claude](exemple-session.md).

## Essayer

Il faut [uv](https://docs.astral.sh/uv/) et, pour la partie Claude, Claude Code.

```bash
git clone https://github.com/thebeaarr/ferme-avocat && cd ferme-avocat
uv run python generer_donnees.py          # crée les classeurs fictifs, avec 16 erreurs semées
uv run python ferme.py                    # les retrouve et prépare la paie
uv run python -m unittest discover -s tests
claude --plugin-dir plugin                # puis : « prépare la paie de la quinzaine »
```

## Ce qu'il y a dedans

| Fichier | Rôle |
|---|---|
| `ferme.py` | Excel → SQLite → contrôles et calculs. Aucun appel à un modèle. |
| `serveur.py` | Serveur MCP local : ce que Claude a le droit de voir et de faire |
| `plugin/skills/` | Paie, factures, stock, registres |
| `plugin/regles/regles.md` | Règles communes aux quatre skills |
| `parametres.json` | SMAG, seuils : à changer sans toucher au code |
| `exemple-session.md` | Une vraie session, non retouchée |

## Ce que les tests protègent

- Un ouvrier n'est jamais payé plus d'une journée par jour, même si on répond le mauvais nom.
- Insérer une ligne dans Excel ne déplace pas une réponse déjà donnée sur quelqu'un d'autre.
- Une cellule vide ou illisible pose une question ; elle ne devient ni un zéro, ni une panne.
- « 05/01 » tombe dans la bonne année (`debut_saison`, à changer à chaque saison).
- Les réponses des outils de paie, de stock et d'anomalies ne contiennent aucun nom d'ouvrier.

## Limites

- J'ai semé les erreurs moi-même : 16 sur 16 prouve que les contrôles marchent, pas qu'ils
  suffiront sur les vrais classeurs. L'ordre des colonnes est libre, mais leurs titres doivent être reconnus.
- La paie s'arrête au brut. CNSS, AMO et impôt restent au comptable.
- La lecture de factures en photo et les réponses en arabe sont prévues, mais pas encore testées.
- Le serveur ne donne à Claude que des codes. Mais Claude Code peut techniquement ouvrir un
  fichier du dossier : en production, les classeurs doivent être hors de sa portée.
- Le formulaire de terrain n'est pas dans cette démo.

Les règles sont inspirées de Claude for Small Business (Anthropic, Apache 2.0) ; la licence
est dans `plugin/`.
