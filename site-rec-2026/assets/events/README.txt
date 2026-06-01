VISUELS DES EVENEMENTS, REC! 2026
=================================

Format attendu : portrait 4:5, ideal 1080 x 1350 px (publication Instagram).

Comment remplacer un placeholder par un vrai visuel :
1. Nommez votre image avec le slug de l'evenement, par exemple :
   conference-vfx-studio-independant.jpg
   (le slug est le nom du fichier .html dans le dossier programme/,
    sans l'extension .html)
2. Deposez le fichier dans ce dossier (assets/events/).
   Extensions acceptees : .jpg, .jpeg, .png, .webp
3. Relancez le build : python3 build.py

Le build utilise automatiquement votre visuel a la place du placeholder
SVG. Les fichiers .svg sont regeneres a chaque build ; vos fichiers
raster (.jpg, .png, .webp) ne sont jamais supprimes.

Astuce cadrage : l'affichage recadre en object-fit cover (centre).
Composez donc l'essentiel de l'image au centre du portrait.
