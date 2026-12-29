# Session réelle (données fictives)

Claude Code + ce plugin, 29 décembre 2026, réponse non retouchée.

**Demande :** Prépare la paie de la quinzaine. Je suis le gérant. Pour la case de O-05 du 4 décembre, le chef d'équipe confirme une demi-journée.

**Outils appelés :** `preparer_paie`, `lister_anomalies(paie)`, `enregistrer_decision(46afa4, 0.5)`

**Réponse :**

**La paie est PROVISOIRE : il reste 5 points à trancher. Je n'ai pas encore exporté la fiche.**

La demi-journée de O-05 du 4 décembre est enregistrée (`pointage.xlsx!S49!F9`) : O-05 passe de 1 160 à 1 210 MAD.

| Ouvrier | Jours | Caisses | Brut (MAD) | À trancher |
|---|---|---|---|---|
| O-01 | 12 | 0 | 1 320,00 | |
| O-02 | 11,5 | 0 | 1 207,50 | Total écrit 7, somme des cases 6 (`pointage.xlsx!S50!H6`) |
| O-03 | 5 | 0 | 525,00 | Case vide le 3 décembre (`pointage.xlsx!S49!E7`) |
| O-04 | 12 | 0 | 1 320,00 | |
| O-05 | 8,5 | 90 | 1 210,00 | |
| O-06 | 11 | 0 | 1 320,00 | |
| O-07 | 12 | 0 | 1 320,00 | |
| O-08 | 12 | 0 | 1 116,00 | Tarif sous le SMAG (`ouvriers.xlsx!Ouvriers!D9`) |
| **Total brut provisoire** | | | **9 338,50** | |

Deux lignes de la semaine 50 ne sont attribuées à personne, donc **elles ne sont pas dans ce total** :
- **`pointage.xlsx!S50!A8` :** le nom correspond à deux ouvriers.
- **`pointage.xlsx!S50!A13` :** le nom n'est pas dans la liste des ouvriers.

**À corriger de votre côté :** O-08 est à 93 MAD par jour, sous le SMAG paramétré de 97,44 MAD. Le bon tarif se corrige dans le fichier ouvriers, je ne peux pas le valider ici.

**Première question, car elle porte sur une semaine entière :** à qui est la ligne `pointage.xlsx!S50!A8`, **O-02 ou O-03** ? O-02 a déjà une ligne cette semaine-là, ce qui fait penser à O-03, mais c'est à vous ou au chef d'équipe de le confirmer.

Je vous poserai ensuite les autres questions une par une.
