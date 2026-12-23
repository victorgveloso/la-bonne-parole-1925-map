# Les femmes de *La Bonne Parole*, 1925

Carte interactive des femmes nommées dans *La Bonne Parole* (organe de la Fédération nationale Saint-Jean-Baptiste, Montréal), numéros de janvier à décembre 1925.

Chaque épingle relie une femme à un lieu que la revue lui associe, avec son rôle, le contexte de ses mentions (mois, page) et ce que ce lieu représente pour elle. Les portraits viennent de Wikidata et Wikipédia (Wikimedia Commons).

**Deux vues**, à choisir en haut du menu :
- *Personnes* : chaque femme à l'endroit que la revue lui associe ;
- *Lieux* : les lieux d'abord, avec le nombre de femmes. Les lieux proches sont réunis selon l'échelle ; la fiche d'un lieu liste les femmes qui y sont rattachées et pourquoi. Lien direct : `?vue=lieux`, ou `?vue=lieux&lieu=hochelaga` pour ouvrir un lieu.

**Fond de carte au plus près de 1925 :**
- monde : [OpenHistoricalMap](https://www.openhistoricalmap.org) filtré au 1er juillet 1925 ;
- Montréal : plan Rand McNally de 1924 ([David Rumsey Map Collection](https://www.davidrumsey.com/luna/servlet/detail/RUMSEY~8~1~201811~3000718)) ;
- Paris : *Plan commode de Paris, métropolitain et Nord-Sud*, 1925 ([Stanford University Libraries](https://purl.stanford.edu/sq074pg5236), domaine public),

géoréférencés avec [Allmaps](https://allmaps.org).

**Filtres :**
- contemporaines ou figures historiques ;
- positions approximatives ;
- femmes connues seulement à la ville près (désactivé par défaut) ;
- « Vivantes en… », qui montre les femmes vivantes une année donnée.

## Structure

| Chemin | Rôle |
|---|---|
| `index.html` | la carte (MapLibre GL, sans étape de compilation) |
| `data/femmes_BonneParole_1925.xlsx` | données sources (femmes, lieux, occurrences) |
| `build/build_data.py` | produit `data.js` à partir du tableau |
| `georef_*.js`, `build/gcp*.py` | géoréférencement des plans anciens |
| `portraits/` | vignettes Wikimedia Commons (auteur et licence dans `portraits/_cache.json` et sous chaque portrait) |

## Déploiement

GitHub Actions (`.github/workflows/pages.yml`) reconstruit `data.js` et publie le site sur GitHub Pages à chaque commit sur `main` qui touche les sources. Pour un aperçu local :

    python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
    .venv/bin/python build/build_data.py data/femmes_BonneParole_1925.xlsx build/portraits.json .
    python3 -m http.server 8000   # puis http://localhost:8000

(Le plan ancien ne s'affiche pas toujours si `index.html` est ouvert directement comme fichier ; passez par un serveur local.)
