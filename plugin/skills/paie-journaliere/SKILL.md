---
name: paie-journaliere
description: Prépare la paie des ouvriers à la journée et à la caisse à partir des feuilles de pointage Excel. À utiliser pour « prépare la paie », « combien de jours a fait O-03 », « vérifie le pointage », « quinzaine ».
---
Remplace `payroll-prep`, conçu pour des heures, des heures supplémentaires et Gusto.
Lire d'abord `${CLAUDE_PLUGIN_ROOT}/regles/regles.md`.

1. Appeler `preparer_paie`, puis `lister_anomalies` avec `paie`.
2. Annoncer le statut, le total brut et le nombre de points à trancher. Si le statut est
   PROVISOIRE, le dire en premier.
3. Poser les questions une par une, avec la cellule et les réponses possibles. Un nom
   ambigu passe avant le reste : il déplace une semaine entière d'une personne à l'autre.
4. Pour chaque réponse, appeler `enregistrer_decision` avec la valeur et la personne qui
   l'a donnée. Annoncer l'effet : « O-05 passe de 1 160 à 1 210 MAD ».
5. Un tarif sous le SMAG ne se valide pas ici. Il se corrige dans le fichier ouvriers.
6. Demander un oui, puis `exporter_paie`. La fiche va au comptable.

Ne calcule ni CNSS, ni AMO, ni impôt. Ne déclenche aucun paiement.
