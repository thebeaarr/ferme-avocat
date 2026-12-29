---
name: stock-intrants
description: Dit quels engrais et produits de traitement vont manquer, et quand commander, à partir du stock compté et du programme de traitement. À utiliser pour « qu'est-ce qu'il faut commander », « on a assez de », « stock ».
---
Remplace `inventory-planner`, qui calcule une vitesse de vente. Une ferme ne vend pas ses
intrants : le besoin vient du programme. Lire d'abord `${CLAUDE_PLUGIN_ROOT}/regles/regles.md`.

1. Appeler `etat_stock`. Donner la date du comptage avant tout chiffre.
2. Pour chaque manque : rupture, date limite de commande, quantité minimale. Si la date
   limite est passée, le dire et demander si un autre fournisseur livre plus vite ou si le
   traitement peut être décalé.
3. Ne jamais proposer un produit de remplacement ni une dose : c'est à l'agronome.
4. Rédiger le bon de commande si on le demande. Ne rien envoyer.
