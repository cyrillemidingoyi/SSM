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
- [x] Entrée directe `.xlsx`/`.xlsm` avec `--model`, cache traçable et
  extraction des météos du dossier `Climate/`, sans exécution du VBA.
- [x] Mode lot `ssm batch` (plan CSV, parallèle, `status.csv`), sortie limitée
  `--vars`, paramètres nommés `Feuille:NOM` et commande `ssm params`.
- [x] Plan d'exemple `examples/plan_nlm_layer.csv` et tests du CLI
  `pipeline/test_cli.py`, lancés par `sync.sh`.
- [x] Wrapper R pour CroptimizR (`calibration/R/ssm_wrapper.R`), notebook
  `calibration/calibrate_ssm.ipynb`, modèles de fichiers et observations
  synthétiques. Les stades sont des variables dérivées (`DTEMR`...`DTMAT`).
- [ ] Remplacer les observations synthétiques par des mesures réelles
  (`calibration/templates/`).
- [x] Calibration en plusieurs étapes par processus avec sélection de
  candidats (`calibration/calibrate_ssm_multistep.ipynb`).
- [x] Comparaison avec `run_protocol_agmip`
  (`calibration/compare_multistep_agmip.ipynb`).
- [ ] Mesurer la stabilité de la sélection des candidats : relancer les deux
  procédures avec plusieurs graines et compter la fréquence de chaque
  décision.
- [x] Régression cellule par cellule contre Excel (`pipeline/regression.py`).
- [x] Intégration continue (`.github/workflows/ci.yml`) : build, `ssm --help`,
  régression et tests du CLI sur Ubuntu, sans Excel ni Windows, la comparaison
  lisant les valeurs mises en cache dans `data/workbooks`.
- [x] Archive de distribution publiée en Release GitHub sur un tag `v*`
  (`.github/workflows/release.yml`) : exécutable autonome, `data/workbooks`,
  README et guide Windows, `SHA256SUMS.txt`. L'archive se suffit à elle-même
  (ni .NET, ni Excel, ni Python, ni `SSM_DATA` : `DataDirectory` remonte
  l'arborescence depuis l'exécutable), ce qui est vérifié dans le workflow en
  exécutant l'archive extraite avec `env -i`. `-p:Version` du tag l'emporte
  sur la version figée dans `SsmCli.vbproj`.
- [x] Lanceur `ssm-shell` joint à l'archive (`packaging/ssm-shell.cmd` et
  `packaging/ssm-shell.sh`, sur le modèle d'`agriscale-shell`) : un double-clic
  ouvre un terminal où `ssm` est une commande, sans installation ni
  modification du `PATH` du compte.
- [ ] Vérifier `ssm-shell.cmd` sur un vrai Windows : seule la variante `.sh` a
  pu être essayée ici.
- [ ] Ajouter `osx-arm64` à la matrice de publication une fois réglée la
  signature du binaire, sinon Gatekeeper le bloque.
- [ ] Ajouter un fichier de licence avant la première Release publique : le
  dépôt n'en a aucun alors que les classeurs Excel d'origine ne sont pas de
  nous.
- [ ] Rendre possible l'entrée directe d'un classeur `.xls` (format binaire
  ancien) : `ExcelImporter` ne lit que l'Open XML, donc un utilisateur sans
  Python doit d'abord ré-enregistrer son classeur en `.xlsm`. Le cas est
  désormais signalé explicitement par `ResolveWorkbook`.
- [x] Messages d'erreur de `ResolveWorkbook` distingués : fichier absent,
  `.xls` non géré, modèle `--model` inconnu et slug inconnu donnaient la même
  phrase sur le slug, ce qui oriente le diagnostic vers `--model` au lieu du
  chemin. Trois tests dans `pipeline/test_cli.py` (22 tests au total).
- [x] Chaîne de distribution validée de bout en bout sur Windows :
  `ssm-shell.cmd`, puis import direct du classeur pois chiche d'Hélène
  (510 jours, 29 184 cellules, `ok in 70 ms`).
- [ ] Décider du sort de `0 sugarcane.xls` (données sans VBA).
- [ ] Noms de code des onglets `Sheet1` et `Figures` des classeurs `my_nlm_*`
  déduits de manière ambiguë ; sans effet tant que le code actif n'y accède pas.
- [ ] calibration

## SSM-iCrop2

- [x] Extraction des classeurs en sous-dossier et des classeurs météo
  (`.xls`, `.xlsx`) dans `data/external/`.
- [x] Traduction de `ThisWorkbook`, `Worksheets(...)`, `Workbooks.Open`,
  `Set`, `Application`, `.Formula` ; typage des variables objet.
- [x] Régression du classeur complet : 2 805 cellules de `YearlyO` identiques.
- [x] Copie `SSM-iCrop2_2023_2_20_daily.xls` (1 scénario, 1 an) : 12 357
  cellules identiques, journal `DailyO` compris.
- [x] Calibration : wrapper R adapté (table `DailyO`, dates depuis
  `Pyear`/`DOY`/`DAP`, paramètres par ligne de la feuille `Crop`), notebook
  `calibration/calibrate_icrop2_multistep.ipynb` et observations synthétiques.
- [x] Protocole AgMIP sur SSM-iCrop2 et comparaison
  (`calibration/calibrate_icrop2_agmip.ipynb`).
- [x] Calibration de plusieurs variétés sur plusieurs sites
  (`calibration/calibrate_icrop2_multicultivar.ipynb`) : paramètres variétaux
  par variété, paramètres d'espèce communs, sélection variété par variété.
- [x] Export des valeurs calibrées (`ssm_write_calibrated` : cellules,
  options `--set`, plan pour `ssm batch`).
- [ ] Réduire le coût fixe par évaluation (environ 0,4 s : démarrage et
  relecture de la météo à chaque appel), par exemple avec un mode serveur du
  CLI qui garde les classeurs en mémoire entre deux évaluations.
- [ ] Protocole AgMIP pour plusieurs variétés et sites, et comparaison.
- [ ] SSM-iCrop2N (version azote) : même méthode.
- [x] Documentation scientifique et graphes des processus de SSM-iCrop2
  (`docs/SSM-iCrop2_Process_Graph.md`), avec comparaison à SSM.
- [ ] Faire valider par l'auteur les anomalies de `docs/SSM-iCrop2_issues.md`
  (8 points pour SSM-iCrop2, dont 2 qui changent les résultats et 1 qui arrête
  la simulation ; les points 1, 3 et 5 concernent aussi SSM-iCrop2N), puis
  corriger le VBA des classeurs et relancer `pipeline/sync.sh`.
- [ ] SSM-iCrop2N : ajouter à la régression un classeur dont une conduite
  simule l'azote (`Manag` colonne U = 2, par exemple la ligne 25), exécuté et
  enregistré dans Excel. Les routines d'azote ne sont pas encore comparées à
  Excel : le classeur actuel ne simule que des conduites sans azote.

## SSM-iCrop3 (`excel/SSM-iCrop3/`)

- [x] Extraction des classeurs `.xlsm` et des météos de `Climate/` et du
  dossier lui-même ; traduction de `Select Case`, `WorksheetFunction`,
  `Range(Cells, Cells)` et des fonctions de texte.
- [ ] `SSM_iLegume_april2015.xls` : ajouter les fichiers météo
  `TelHadya_legW1.xls` et `TelHadya_legW0.xls` cités par la feuille Run, puis
  relancer `pipeline/sync.sh` et retirer l'entrée de
  `pipeline/regression_known.json`.
- [x] `SSM_allcrop_fababean_may2020.xlsm` : 13 362 cellules identiques à
  Excel après une nouvelle exécution de `iCrops`.
- [x] Documentation scientifique de SSM_allcrop_fababean_may2020 et
  comparaison avec SSM-iCrop2N (`docs/SSM_allcrop_fababean_may2020_Process_Graph.md`).
- [ ] Faire valider par l'auteur les anomalies de
  `docs/SSM_allcrop_fababean_may2020_issues.md` (`IRUE2` jamais utilisé, `TP2`
  non défini pour le maïs, `StopDap` comparé au jour de l'année pour le blé :
  démontrées), et vérifier le report de la fixation `BNF` sur un scénario de
  légumineuse fertilisé (aussi présent dans SSM-iCrop2N).
- [ ] Vérifier le rendu des deux graphes Mermaid de ce document (Docker
  indisponible lors de la rédaction).

