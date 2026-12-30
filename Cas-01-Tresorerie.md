# Prévoir la trésorerie à quatre semaines avec Excel

Cas de démonstration pédagogique sur des **données fictives**, réalisé avec assistance technique. Il ne représente pas une mission client.

[Télécharger le classeur Excel](Excel-Prevision-Tresorerie-4-Semaines.xlsx)

- `Pilotage` : choix du scénario, trois KPI, tableau hebdomadaire et graphique natif.
- `Hypotheses` : solde initial (4 000 USD), prévisions d'encaissements fermes et incertains, décaissements.
- `Mode emploi` : formules, interprétation et limites.

Choisissez Prudent (0 %), Central (50 %) ou Favorable (100 %) des encaissements incertains. Ces taux illustrent des hypothèses, pas des probabilités estimées.

| Scénario | Fin S1 | Fin S2 | Fin S3 | Fin S4 | Besoin maximal hebdomadaire |
|---|---:|---:|---:|---:|---:|
| Prudent | 2700 | -2300 | -3700 | -2400 | 3700 |
| Central | 3600 | -400 | -800 | 1250 | 800 |
| Favorable | 4500 | 1500 | 2100 | 4900 | 0 |

Montants en USD. Résultats des trois scénarios recalculés dans LibreOffice Calc, 0 erreur de formule ; pas de test sur Excel natif. Les encaissements fermes restent des prévisions. Horizon fixe de 4 semaines, pas de granularité quotidienne ni de seuil de sécurité : le besoin intra-semaine peut être supérieur.

Accès gratuit pour reproduire le cas, sans inscription.
