# Office Suite

Traitement de texte, tableur et présentations, pour Windows et Mac. Ouvre et enregistre les fichiers `.docx`, `.xlsx` et `.pptx`.

## Texte (`.docx`)

- Styles (titres, sous-titre, citation), police, taille, gras, italique, souligné, barré, exposant, indice, couleurs, surlignage
- Alignement, listes à puces et numérotées, retraits, interligne, espacement
- Tableaux (lignes, colonnes, fusion à droite, couleur de cellule), images, liens, ligne horizontale, symboles, date
- Saut de page, table des matières, plan, en-tête, pied de page, numéros de page
- Format A3, A4, A5 ou Lettre, orientation, marges
- Rechercher et remplacer, correcteur orthographique, statistiques, zoom
- Ouvre aussi `.txt` et `.html` ; exporte en `.txt`, `.html` et PDF

## Tableur (`.xlsx`)

- 160 fonctions, en français ou en anglais (`=SOMME(A1:A3)`, `=SI(…)`, `=RECHERCHEV(…)`, `=RECHERCHEX(…)`), références absolues, entre feuilles, noms définis, détection des références circulaires
- Poignée de recopie (suites de nombres, jours, mois), copier-coller qui décale les formules
- Formats de nombres, polices, couleurs, bordures, fusion, renvoi à la ligne, volets figés
- Plusieurs feuilles, insertion et suppression de lignes et colonnes, masquage
- Tri, filtre, mise en forme conditionnelle, listes déroulantes
- Graphiques (histogramme, barres, courbe, aires, secteurs, anneau, nuage de points) et images
- Ouvre aussi `.csv` ; exporte en `.csv` et PDF

## Présentations (`.pptx`)

- Dispositions, 6 thèmes, formats 16:9 et 4:3, fond uni ou image
- Zones de texte, 17 formes, lignes, flèches, images, tableaux, liens
- Déplacement, redimensionnement, rotation, alignement, ordre des objets
- Notes, transitions (fondu, poussée, balayage), animations d'entrée (apparaître, fondu, venir du bas)
- Diaporama : notes et chronomètre (`N`), pointeur laser (`L`), écran noir (`B`)

## Ce qui n'est pas géré

Ce logiciel ne reprend **pas toutes** les fonctions de Microsoft Office. Il manque notamment :

- **Texte** : suivi des modifications, commentaires, publipostage, colonnes, sections multiples, notes de bas de page modifiables, équations, zones de texte, formes, affichage page par page à l'écran
- **Tableur** : macros VBA, tableaux croisés dynamiques, formules matricielles dynamiques, commentaires, protection de feuille, Power Query, et les fonctions au-delà des 160 gérées
- **Présentations** : SmartArt, graphiques, vidéos, sons, dégradés, ombres, effets avancés, modification du masque
- **Fichiers** : mots de passe et anciens formats `.doc`, `.xls`, `.ppt`

À l'ouverture, l'appli signale les éléments détectés qu'elle ne sait pas reprendre ; cette détection ne couvre pas tout. Au premier enregistrement par-dessus un fichier ouvert, une copie « (original) » est gardée à côté.

## Construire les installeurs

Comme pour Mes Devoirs : onglet **Actions** → **Construire Office Suite (Windows + macOS)** → **Run workflow**. Le workflow produit les `.msi` (x64, 32 bits, ARM64) et les `.dmg` (Apple Silicon, Intel), puis publie la release que l'appli utilise pour ses mises à jour.

En développement : `npm install` puis `npm start`. Tests des formules : `npm test`.
