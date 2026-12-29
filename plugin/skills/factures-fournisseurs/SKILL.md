---
name: factures-fournisseurs
description: Contrôle les factures fournisseurs saisies dans Excel et lit les factures papier en photo ou PDF. À utiliser pour « vérifie les factures », « on a payé deux fois ? », « lis cette facture », ou quand une photo de facture arrive.
---
Reprend `ap-processor` sans logiciel comptable. Lire d'abord `${CLAUDE_PLUGIN_ROOT}/regles/regles.md`.

**Contrôler le classeur.** Appeler `lister_anomalies` avec `factures`. Présenter d'abord les
doublons (argent perdu), puis les totaux faux, puis les ICE.

**Lire une facture papier.** Extraire date, numéro, ICE, fournisseur, HT, TVA, TTC, objet.
Un champ illisible reste vide et se dit. Présenter une ligne prête à coller dans
`factures.xlsx`, dans l'ordre des colonnes. La personne la colle, puis on relance le contrôle.

Contrôler une facture et la payer sont deux décisions. Cette skill ne fait que la première.
