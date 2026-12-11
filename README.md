# Financement de projet : centrale solaire de 50 MWc

Ce projet construit le modèle financier d'une centrale photovoltaïque de 50 MWc financée à 75 % par la dette, comme le ferait une banque qui étudie un financement de projet sans recours. Le modèle existe en deux versions qui se contrôlent l'une l'autre : un **classeur Excel entièrement en formules**, que l'on modifie en changeant une cellule jaune, et un **script Python** qui refait le même calcul et produit les sensibilités et les graphiques. Les deux donnent les mêmes résultats au centime près.

**Outils** : Excel (IRR, NPV, IPMT, PPMT), Python (numpy, matplotlib, openpyxl).

## Les hypothèses

La centrale produit 1 350 kWh par kWc la première année, soit 67 500 MWh, puis perd 0,4 % par an avec le vieillissement des panneaux. L'électricité est vendue 60 €/MWh sous contrat, indexée de 1 % par an. L'investissement atteint 32,5 M€ (650 000 € par MWc) et les charges d'exploitation 18 000 € par MWc et par an. La dette, de 24,4 M€, est remboursée par annuités constantes sur 18 ans au taux de 4,5 %. Toutes ces valeurs se trouvent dans l'onglet `Hypotheses` du classeur.

## Les résultats

| Indicateur | Valeur |
|---|---|
| TRI du projet | 7,47 % |
| TRI de l'actionnaire | 13,46 % |
| VAN du projet au CMPC de 5,5 % | 7,16 M€ |
| DSCR minimum / moyen | 1,42 / 1,48 |
| Coût complet de l'électricité (LCOE) | 52,0 €/MWh |

Le TRI de l'actionnaire dépasse nettement celui du projet parce que la dette coûte 4,5 % alors que le projet rapporte 7,5 %, et que l'écart revient à l'actionnaire : c'est l'effet de levier. Ce levier n'est acceptable pour la banque que si les flux couvrent largement les échéances. Le DSCR, qui rapporte le flux disponible (CFADS) au service de la dette, ne descend jamais sous 1,42, alors que les prêteurs exigent en général 1,20 pour un actif solaire sous contrat. Il resterait donc de la marge pour lever un peu plus de dette.

![Flux et dette](sorties/1_flux_dette.png)
![DSCR](sorties/2_dscr.png)

## Ce qui fait bouger la rentabilité

Le prix de vente est la variable la plus sensible : 10 % de prix en moins coûtent 3,4 points de TRI à l'actionnaire. Viennent ensuite l'investissement et la production. Un scénario P90, c'est-à-dire une année d'ensoleillement que l'on dépasse neuf fois sur dix (environ 7 % sous le P50), retire 2,4 points. C'est sur ce P90 que les banques dimensionnent la dette, puisqu'elles veulent être remboursées même lors d'une mauvaise année.

![Sensibilités](sorties/3_tornade.png)

## Limites

Le modèle ne reporte pas les déficits fiscaux et ne prévoit pas de compte de réserve du service de la dette (DSRA), deux éléments présents dans un vrai modèle bancaire. La dette n'est pas « sculptée », c'est-à-dire que ses échéances ne suivent pas le profil des flux pour viser un DSCR constant.

## Reproduire

```
pip install -r requirements.txt
python analyse.py
```
Le script écrit `sorties/modele_financement.xlsx` et les graphiques, puis vérifie quelques résultats attendus.
