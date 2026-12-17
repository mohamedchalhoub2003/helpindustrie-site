# Site HELP INDUSTRIE — mode d'emploi

## Contenu du dossier
- `site/` : le site prêt à mettre en ligne (c'est **ce dossier** qu'on envoie chez l'hébergeur).
  - `index.html` : page de présentation (accueil)
  - `catalogue.html` : recherche et filtres sur toutes les pièces
  - `gammes/adn.html`, `dsbc.html`, `dsnu.html` : une page par type de vérin, avec configurateur
  - `produits/…html` : une page par référence (générée automatiquement)
  - `services.html` : nos métiers, calculateur de fuites d'air, FAQ
  - `contact.html` : coordonnées et demande de devis
  - `docs/` : y déposer les fiches techniques PDF
  - `images/produits/` : y déposer les photos des pièces
- `source/produits.xlsx` : **la base produits**
  - onglet **Gammes** : une ligne par type de vérin (ADN, DSBC, DSNU)
  - onglet **Produits** : une ligne par référence exacte = une page
  - onglet **En attente** : les autres produits de l'ancien site, non publiés pour l'instant
- `build.py` : le programme qui fabrique toutes les pages à partir du fichier Excel

## Ajouter ou modifier des pièces
1. Ouvrir `source/produits.xlsx`, onglet **Produits** (l'onglet « Mode d'emploi » explique chaque colonne).
2. Ajouter une ligne par pièce. Pour un document ou une photo, mettre le **nom du fichier** dans la colonne
   `fiche_technique` / `image` et copier le fichier dans `site/docs/` ou `site/images/produits/`.
3. Lancer : `python3 build.py` (nécessite Python 3 et `pip install openpyxl`).
4. Remettre en ligne le dossier `site/`.

Tout est régénéré : pages produits, catalogue, compteurs, menu et `sitemap.xml` pour Google.
