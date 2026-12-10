# Stock SII

Consulter le stock des composants du labo (base Notion **BDD_SII_COMPOSANTS**) et ajouter une commande au Google Sheets **commandes**.
Adresse : https://mike8999.github.io/stock-sii/

## Fonctions
- Recherche, filtres par catégorie à cocher, photo, prix, fiche produit, lien vers la fiche Notion
- Badge **stock bas** quand Quantité en stock ≤ Seuil mini, onglet « Stock bas » avec compteur
- « x en commande » : quantités déjà commandées mais pas encore reçues (tous onglets du Sheets)
- **Commander** : la ligne s'écrit dans l'onglet placé en **1re position** du Sheets, sur la 1re ligne libre (fournisseur, lien, réf., qté, unité, désignation, P.U. HT, demandeur, motif, case « à passer »)
- **Article hors base** pour ce qui n'est pas dans Notion
- Commandes en cours de l'onglet + **total HT par fournisseur**
- Case **Reçue** cochée dans le Sheets → la quantité s'ajoute au stock Notion (décochée → retirée). Colonnes R (id Notion) et S (trace) remplies par l'appli.

## Installation (une fois)
1. **Notion** : notion.so/profile/integrations → *Nouvelle intégration* « Stock SII » (interne) → copier le secret `ntn_…`.
   Ouvrir BDD_SII_COMPOSANTS → `•••` → *Connexions* → ajouter « Stock SII ».
2. **Apps Script** : script.google.com → *Nouveau projet* « Stock SII » → coller `apps-script/Code.gs`.
   *Paramètres du projet* → *Propriétés du script* → `NOTION_TOKEN` = le secret.
3. Choisir la fonction `installer` → *Exécuter* → autoriser. Le journal doit afficher « Notion OK : … composants ».
4. *Déployer* → *Nouveau déploiement* → type *Application web* → Exécuter en tant que **moi**, Accès **Tout le monde** → copier l'URL `/exec`.
5. L'URL `/exec` est intégrée dans `index.html` (constante `API_DEFAUT`). Lien à donner aux collègues : https://mike8999.github.io/stock-sii/
6. Code d'équipe : propriété du script `PIN` (demandé une fois par navigateur). Sans cette propriété, pas de contrôle.

Après une modification du script : *Gérer les déploiements* → crayon → *Nouvelle version* (l'URL ne change pas).

## Nouvel onglet de commandes
Dupliquer l'onglet VIERGE, le renommer et le **placer en première position** : l'appli écrit toujours dans le premier onglet.

Anciennes versions conservées dans des dossiers `v1`, `v2`…
