# Excel Finance | Analyse des écarts de marge
**Freddy Asiani — étude pédagogique, données 100 % fictives.** 

[ Télécharger le classeur Excel](Excel-Marges-Volume-Prix-Cout.xlsx)

96 observations mensuelles, quatre produits, deux canaux, année 2026. Le tableau de bord permet de filtrer le canal et de comparer la marge réalisée au budget, puis d'expliquer l'écart en volume, prix et coûts unitaires.

| Indicateur | Budget | Réel |
|---|---:|---:|
| Chiffre d'affaires (USD) | 2 084 945 | 2 211 027 |
| Marge brute (USD) | 864 374 | 716 435 |
| Taux de marge brute | 41,46 % | 32,40 % |

L'écart de marge de −147 939 USD se réconcilie exactement : +102 381 (volume), −120 953 (prix), −129 367 (coût). Un chiffre d'affaires en hausse de 6,05 % ne suffit donc pas à assurer une meilleure rentabilité.

## Méthode
Au niveau mois-produit-canal : volume = (quantité réelle − quantité budgétée) × marge unitaire budgétée ; prix = quantité réelle × (prix réel − prix budgété) ; coût = quantité réelle × (coût budgété − coût réel). Un effet positif est favorable. Le mix n'est pas isolé ; les charges fixes et les taxes sont exclues. La marge brute n'est pas le résultat net.

Dans Dashboard, choisir le canal en D3. Donnees contient la table source et les formules ; Calculs expose les agrégations et le contrôle d'écart. Les taux utilisent des totaux et non des moyennes de pourcentages.

## Reproduction / vérification
Installer Python et les dépendances `xlsxwriter` et `openpyxl` ; lancer `python build.py` puis `python verify.py`. Données et résultats sont aussi fournis au format CSV et JSON. Le jeu est déterministe ; aucune donnée client réelle.

## English
A fictional 2026 gross-margin variance dashboard with channel selection, native Excel charts, transparent calculation, synthetic source data and reproducible code. Revenue rises by 6.05% while gross margin falls by USD 147,939. Favorable volume variance is outweighed by price and unit-cost erosion. No fixed costs or taxes, no separate mix effect.
