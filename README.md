# Office Suite

Traitement de texte, tableur et présentations, pour Windows et Mac. Ouvre et enregistre les fichiers `.docx`, `.xlsx` et `.pptx`.

## Texte (`.docx`)

- Styles (titres, sous-titre, citation), police, taille, gras, italique, souligné, barré, exposant, indice, couleurs, surlignage
- Alignement, listes à puces et numérotées, retraits, interligne, espacement
- Tableaux (lignes, colonnes, fusion à droite, couleur de cellule), images, liens, ligne horizontale, symboles, date
- Saut de page, table des matières, plan, en-tête, pied de page, numéros de page
- Format A3, A4, A5 ou Lettre, orientation, marges
- Rechercher et remplacer, correcteur orthographique, statistiques, zoom
- Commentaires, notes de bas de page, suivi des modifications (saisie et suppression de texte, accepter/refuser, volet de révision), colonnes
- Publipostage : fichier CSV, champs de fusion, aperçu, fusion en un document
- Ouvre aussi `.txt` et `.html` ; exporte en `.txt`, `.html` et PDF

## Tableur (`.xlsx`)

- 319 fonctions, dont les matricielles dynamiques (`UNIQUE`, `FILTRE`, `TRIER`, `SEQUENCE`, `LET`…) avec débordement, en français ou en anglais (`=SOMME(A1:A3)`, `=SI(…)`, `=RECHERCHEV(…)`, `=RECHERCHEX(…)`), références absolues, entre feuilles, noms définis, détection des références circulaires
- Poignée de recopie (suites de nombres, jours, mois), copier-coller qui décale les formules
- Formats de nombres, polices, couleurs, bordures, fusion, renvoi à la ligne, volets figés
- Plusieurs feuilles, insertion et suppression de lignes et colonnes, masquage
- Tri, filtre, mise en forme conditionnelle, listes déroulantes
- Commentaires, protection de feuille et de cellules, suppression des doublons, convertir (texte en colonnes), valeur cible, tableau de synthèse
- Graphiques (histogramme, barres, courbe, aires, secteurs, anneau, nuage de points) et images
- Ouvre aussi `.csv` ; exporte en `.csv` et PDF

## Présentations (`.pptx`)

- Dispositions, 6 thèmes, formats 16:9 et 4:3, fond uni ou image
- Zones de texte, 17 formes, lignes, flèches, images, tableaux, liens
- Déplacement, redimensionnement, rotation, alignement, ordre des objets
- Notes, transitions (fondu, poussée, balayage), animations d'entrée (apparaître, fondu, venir du bas)
- Graphiques modifiables avec classeur intégré (compatibles PowerPoint), diagrammes (processus, cycle, hiérarchie, liste, pyramide), dégradés, ombres, vidéo et son (MP4/WebM, MP3/WAV/OGG/M4A), numéro de diapositive et pied de page, rechercher et remplacer
- Diaporama : stylo (`P`, effacer `E`), lecteur vidéo et son, notes et chronomètre (`N`), pointeur laser (`L`), écran noir (`B`)

## Ce qui n'est pas géré

Ce logiciel ne reprend **pas toutes** les fonctions de Microsoft Office. Il manque notamment :

- **Texte** : suivi des ajouts et suppressions de paragraphes entiers (seul le texte saisi est suivi), sections multiples, équations, zones de texte, formes, affichage page par page à l'écran
- **Tableur** : macros VBA, vrais tableaux croisés dynamiques (le « tableau de synthèse » est une feuille de formules), réponses aux commentaires, Power Query, et les fonctions au-delà des 319 gérées
- **Présentations** : SmartArt modifiable (importé en formes), animations d'accentuation, de sortie et de trajectoire, dégradés à plus de deux couleurs, modification du masque
- **Fichiers** : mots de passe et anciens formats `.doc`, `.xls`, `.ppt`

À l'ouverture, l'appli signale les éléments détectés qu'elle ne sait pas reprendre ; cette détection ne couvre pas tout. Au premier enregistrement par-dessus un fichier ouvert, une copie « (original) » est gardée à côté.

## Construire les installeurs

Comme pour Mes Devoirs : onglet **Actions** → **Construire Office Suite (Windows + macOS)** → **Run workflow**. Le workflow produit les `.msi` (x64, 32 bits, ARM64) et les `.dmg` (Apple Silicon, Intel), puis publie la release que l'appli utilise pour ses mises à jour.

En développement : `npm install` puis `npm start`. Tests des formules : `npm test`.
