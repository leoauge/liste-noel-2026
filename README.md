# Listes de Noël 2026 – Nino et Ariane

Page publiée avec GitHub Pages : https://leoauge.github.io/liste-noel-2026/

- `index.html` : la page que voit la famille. Elle lit les listes dans le Google Sheet et y écrit les réservations.
- `apps-script/Code.gs` : le script à coller dans le Google Sheet (Extensions → Apps Script), puis à déployer comme application Web (Exécuter en tant que : Moi ; Qui a accès : Tout le monde).

L'adresse de l'application Web (`…/exec`) se met dans la constante `SCRIPT_URL` en haut du script de `index.html`.

## Gérer les listes

Tout se fait dans le Google Sheet, un onglet par enfant (« Nino » et « Ariane »), à partir de la ligne 5 :

| A Cadeau | B Photo | C Lien | D Réservé par | E code (ne pas toucher) |
|---|---|---|---|---|

- **Photo** : colle l'adresse d'une image. Pour l'obtenir, fais un clic droit sur la photo du produit, puis « Copier l'adresse de l'image ».
- Pour annuler une réservation à la main, efface les colonnes D et E de la ligne.
