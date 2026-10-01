# TODO

## Régression

- [ ] Rafraîchir les résultats Excel de `9 SSM_nlm_layer.xls` : relancer la
  macro `nlm_L` dans Excel, enregistrer, relancer `pipeline/sync.sh`, puis
  retirer l'entrée de `pipeline/regression_known.json` si tout correspond.
- [x] `5 SSM_srad_from_temp.xls` : cellule `Srad!J17` restaurée dans Excel, 528/528 cellules conformes.

## Portage

- [x] Extraction des modules VBA et des feuilles (`pipeline/xls_extract.py`).
- [x] Conversion VBA → VB.NET avec GoSub, Variant et erreurs VBA
  (`pipeline/convert_vba.py`).
- [x] CLI `ssm list` / `ssm run` avec `--set` et `run.json`.
- [x] Régression cellule par cellule contre Excel (`pipeline/regression.py`).
- [ ] Ajouter une intégration continue (build + `ssm --help` + régression, qui
  ne demande pas Excel) une fois le dépôt Git créé.
- [ ] Décider du sort de `0 sugarcane.xls` (données sans VBA).
- [ ] Noms de code des onglets `Sheet1` et `Figures` des classeurs `my_nlm_*`
  déduits de manière ambiguë ; sans effet tant que le code actif n'y accède pas.
- [ ] calibration
