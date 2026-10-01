# TODO

## Régression

- [x] `9 SSM_nlm_layer.xls` : macro `nlm_L` relancée dans Excel, 9387/9387 cellules
  conformes. La conversion est validée pour l'eau et l'azote du sol multicouche.
- [x] `5 SSM_srad_from_temp.xls` : cellule `Srad!J17` restaurée dans Excel, 528/528 cellules conformes.

## Portage

- [x] Extraction des modules VBA et des feuilles (`pipeline/xls_extract.py`).
- [x] Conversion VBA → VB.NET avec GoSub, Variant et erreurs VBA
  (`pipeline/convert_vba.py`).
- [x] CLI `ssm list` / `ssm run` avec `--set` et `run.json`.
- [x] Mode lot `ssm batch` (plan CSV, parallèle, `status.csv`), sortie limitée
  `--vars`, paramètres nommés `Feuille:NOM` et commande `ssm params`.
- [x] Plan d'exemple `examples/plan_nlm_layer.csv` et tests du CLI
  `pipeline/test_cli.py`, lancés par `sync.sh`.
- [ ] Wrapper R pour CroptimizR (`ssm_wrapper`) sur le modèle du notebook
  `LowInput/script/optimize_sorghum_millet.ipynb`, avec des observations.
- [ ] Variables dérivées pour la calibration (dates de stades en jour de
  l'année, à la manière de `imats` dans STICS) dans `summary.csv` ou le
  wrapper.
- [x] Régression cellule par cellule contre Excel (`pipeline/regression.py`).
- [ ] Ajouter une intégration continue (build + `ssm --help` + régression, qui
  ne demande pas Excel) une fois le dépôt Git créé.
- [ ] Décider du sort de `0 sugarcane.xls` (données sans VBA).
- [ ] Noms de code des onglets `Sheet1` et `Figures` des classeurs `my_nlm_*`
  déduits de manière ambiguë ; sans effet tant que le code actif n'y accède pas.
- [ ] calibration
