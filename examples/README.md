# Exemples

`plan_nlm_layer.csv` est un plan pour `ssm batch`. Il fait varier quelques
paramètres du modèle multicouche `SSM_nlm_layer` : puissance de l'aire foliaire
`PLAPOW`, durée de croissance foliaire `tuEMRTLM`, date de semis, densité, et
les modes eau et azote. Une dernière ligne simule un autre classeur.

```bash
ssm batch examples/plan_nlm_layer.csv --vars LAI,WTOP,WGRN --out runs/example
```

Les colonnes du plan sont des références de cellules : `Feuille:NOM` pour un
paramètre nommé, `Feuille!A1` pour une cellule (`Run!B9` est la densité de
semis). Une case vide garde la valeur du classeur.
