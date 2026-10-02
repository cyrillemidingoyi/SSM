# Calibration de SSM avec CroptimizR

Ce dossier relie le CLI `ssm` à CroptimizR pour estimer des paramètres des
modèles SSM, sur le modèle du protocole utilisé pour STICS.

## Contenu

| fichier | rôle |
|---|---|
| `R/ssm_wrapper.R` | wrapper CroptimizR, table des paramètres, lecture et écriture des observations |
| `R/ssm_synthetic.R` | observations synthétiques produites par le modèle |
| `calibrate_ssm.ipynb` | calibration en une étape (simplexe), noyau R `rkernel` |
| `calibrate_ssm_multistep.ipynb` | calibration en plusieurs étapes par processus, avec sélection de paramètres candidats |
| `compare_multistep_agmip.ipynb` | même calibration avec `run_protocol_agmip`, et comparaison des deux procédures |
| `calibrate_icrop2_multistep.ipynb` | calibration en plusieurs étapes de SSM-iCrop2, blé irrigué à Gorgan |
| `calibrate_icrop2_agmip.ipynb` | même calibration avec `run_protocol_agmip`, et comparaison avec la précédente |
| `calibrate_icrop2_multicultivar.ipynb` | SSM-iCrop2 : deux variétés de blé sur quatre sites, paramètres variétaux et d'espèce |
| `make_synthetic_data_icrop2_multi.R`, `data/icrop2_multi/` | situations et observations synthétiques à plusieurs variétés et sites |
| `make_synthetic_data_icrop2.R`, `data/icrop2/` | situations, observations synthétiques et valeurs cachées de SSM-iCrop2 |
| `make_synthetic_data.R` | régénère les données synthétiques et les modèles de fichiers |
| `data/situations.csv` | 5 saisons de blé à Gorgan, semis 2003 à 2007 |
| `data/observations_synthetic.csv` | observations synthétiques, format long |
| `data/synthetic_truth.csv` | valeurs vraies des paramètres de ces observations |
| `data/observations_synthetic_multistep.csv`, `data/synthetic_truth_multistep.csv` | second jeu synthétique, pour le notebook en plusieurs étapes |
| `templates/situations_template.csv` | modèle de fichier de situations |
| `templates/observations_template.csv` | modèle de fichier d'observations |
| `tests/test_ssm_wrapper.R` | tests du wrapper |
| `results/` | sorties du notebook, ignorées par Git |

## Prérequis

- Le CLI compilé ou installé (voir le README principal). Le wrapper cherche
  l'exécutable dans la variable `SSM_EXE`, puis la commande `ssm` du `PATH`,
  puis les versions compilées ou publiées du projet.
- R avec CroptimizR, CroPlotR et nloptr. Pour le notebook, le noyau Jupyter
  `rkernel`.

## Fonctionnement du wrapper

`ssm_wrapper()` respecte l'interface des wrappers CroptimizR, comme
`stics_wrapper()` :

```r
source("calibration/R/ssm_wrapper.R")
situations <- ssm_read_situations("calibration/data/situations.csv")
param_table <- ssm_param_table("SSM_nlm_layer", sheets = "Crops")
model_options <- ssm_options(situations, param_table = param_table)
res <- ssm_wrapper(model_options, param_values = c(PLAPOW = 2.1), var = c("LAI", "WGRN"))
```

- **Un appel, une exécution** : chaque appel écrit un plan et lance un seul
  `ssm batch` pour toutes les situations demandées. Il prend environ 0,25 s
  pour 4 saisons. Les simulations tournent en parallèle sans dossier partagé.
- **Paramètres** : les noms viennent de la table générée par `ssm params`,
  comme `PLAPOW` ou `tuEMRTLM`. Une référence du CLI, comme `Crops!B20`, est
  aussi acceptée. Les valeurs peuvent dépendre de la situation : CroptimizR
  passe alors un tableau avec une colonne `situation`.
- **Variables** : les colonnes quotidiennes de la feuille Outputs (`LAI`,
  `WTOP`, `WGRN`, `NUP`...), et les stades en jours après semis tirés de la
  synthèse (`DTEMR`, `DTTLM`, `DTBSG`, `DTTSG`, `DTMAT`). Les stades sont
  répétés chaque jour, donc une observation de stade se compare à n'importe
  quelle date.
- **Dates** : la première journée simulée est le deuxième jour après le jour
  de semis, comme dans la feuille Outputs d'Excel. Une observation datée après
  la maturité simulée, par exemple à la récolte, est comparée à la dernière
  valeur simulée, à condition de passer `extend_dates = ssm_obs_dates(obs)`
  à `ssm_options()`.
- **Erreurs** : une situation en échec est retirée des résultats et
  `error = TRUE`, ce qui fait rejeter ce jeu de paramètres par CroptimizR.

## Préparer des observations réelles

1. **Situations** : partir de `templates/situations_template.csv`. Une ligne
   par saison et par site, avec le classeur et les modifications à appliquer.
   Les colonnes autres que `situation`, `site`, `year`, `workbook` et `comment`
   sont des références de cellules du CLI. Un autre site demande une copie du
   classeur avec sa propre feuille météo et son sol, que la colonne
   `workbook` désigne par son chemin. La météo doit couvrir toute la saison.
2. **Observations** : partir de `templates/observations_template.csv`. Une
   ligne par mesure :

   | colonne | contenu |
   |---|---|
   | `situation` | identifiant de la situation |
   | `site`, `year` | descriptifs ; `year` est l'année de semis |
   | `date` | date de la mesure, `AAAA-MM-JJ` |
   | `variable` | variable du modèle (`LAI`, `WTOP`, `WGRN`, `DTMAT`...) |
   | `value` | valeur, dans l'unité du modèle |
   | `unit`, `sd`, `comment` | facultatifs, non utilisés par le calcul |

   Unités du modèle : LAI en m²/m², biomasses en g/m² de matière sèche, azote
   en g N/m², stades en jours après semis. Un stade est daté au jour où il est
   observé.
3. Dans le notebook, changer `SITUATIONS_FILE`, `OBS_FILE`,
   `EVALUATION_SITUATIONS` et `PARAMS_TO_ESTIMATE`, et mettre `TRUTH_FILE` à
   `NULL`.

## Données synthétiques

`make_synthetic_data.R` simule les 5 saisons avec des valeurs vraies
différentes des valeurs par défaut, puis échantillonne :

- `LAI` et `WTOP` tous les 14 jours de la levée à la maturité, et chaque jour
  pour `Gorgan_2005` ;
- `WGRN` à maturité ;
- les stades `DTBSG` et `DTMAT`, datés au jour du stade.

Un bruit de mesure est ajouté : 10 % sur `LAI`, 8 % sur `WTOP`, 6 % sur
`WGRN`, et un écart-type de 1,5 jour sur les stades.

```bash
Rscript calibration/make_synthetic_data.R
```

## Résultat de référence

Avec les réglages du notebook, soit 3 répétitions de 150 évaluations au plus,
4 saisons de calibration et la saison 2007 en évaluation, la calibration
prend environ 2 minutes et retrouve les valeurs vraies :

| paramètre | défaut | vrai | estimé |
|---|---|---|---|
| `tuEMRTLM` | 724 | 680 | 676,8 |
| `PLAPOW` | 2,24 | 2,10 | 2,099 |
| `IRUE` | 2,2 | 2,0 | 2,048 |

Sur la saison d'évaluation, l'erreur relative sur le LAI passe de 0,42 à 0,08.

## Calibration en plusieurs étapes

`calibrate_ssm_multistep.ipynb` utilise l'argument `step` de `estim_param`.
Les étapes suivent l'ordre des processus du modèle, et chaque étape fixe les
paramètres estimés aux étapes précédentes :

| étape | paramètres majeurs | candidats | variables observées |
|---|---|---|---|
| phénologie | `tuEMRTLM` | `tuTSGMAT`, `tuBSGTSG` | `DTBSG`, `DTTSG`, `DTMAT` |
| surface foliaire | `PLAPOW` | `SLA`, `phyl` | `LAI` |
| biomasse | `IRUE` | `KPAR`, `FRTRL` | `WTOP`, `WGRN` |
| finale | tous les paramètres retenus | aucun | toutes |

- **Paramètres majeurs** : toujours estimés.
- **Candidats** : ajoutés un par un, dans l'ordre donné. Un candidat n'est
  retenu que s'il diminue le critère d'information AICc ; sinon il reste à sa
  valeur par défaut. CroptimizR ne calcule ces critères qu'avec `crit_ols`,
  donc chaque étape par processus utilise des variables de même nature.
- **Étape finale** : un second appel à `estim_param` ré-estime ensemble tous
  les paramètres retenus, sur toutes les variables, avec `crit_log_cwss`. La
  première répétition part des valeurs des étapes. Cette étape est construite
  après coup, parce que la liste des candidats retenus n'est connue qu'à la
  fin des étapes par processus.

- **Transformation** : LAI, biomasse et rendement sont transformés par
  `log1p` avant le calcul du critère (`TRANSFORM_VAR`). L'AICc suppose une
  erreur d'amplitude constante, alors que ces erreurs sont plutôt
  proportionnelles à la valeur. Sans cette transformation, la sélection
  retenait à tort `phyl`, `KPAR` et `FRTRL`, et les paramètres majeurs
  compensaient : `PLAPOW` à 2,31 et `IRUE` à 1,77.

Les étapes se modifient dans la variable `PROCESS_STEPS` du notebook. Le
second jeu synthétique modifie aussi `tuTSGMAT` et contient le stade `DTTSG`.

Résultat sur ce jeu, en une dizaine de minutes :

| paramètre | rôle | décision | défaut | vrai | final |
|---|---|---|---|---|---|
| `tuEMRTLM` | majeur | estimé | 724 | 680 | 681,4 |
| `tuTSGMAT` | candidat | rejeté | 285 | 255 | 285 |
| `tuBSGTSG` | candidat | rejeté | 588 | 588 | 588 |
| `PLAPOW` | majeur | estimé | 2,24 | 2,10 | 2,098 |
| `SLA`, `phyl` | candidats | rejetés | défaut | défaut | défaut |
| `IRUE` | majeur | estimé | 2,2 | 2,0 | 2,013 |
| `KPAR`, `FRTRL` | candidats | rejetés | défaut | défaut | défaut |

Les candidats inutiles sont tous rejetés. `tuTSGMAT` l'est aussi, bien que sa
vraie valeur diffère : il raccourcit la maturité d'environ 1,5 jour, autant
que l'erreur d'observation des stades, sur 4 saisons seulement. Avec si peu
d'information, ce rejet est la réponse attendue de la procédure, pas un
défaut. Le notebook discute ces limites : puissance de la sélection,
équifinalité entre paramètres corrélés, propagation des erreurs d'une étape
à l'autre.

## Comparaison avec le protocole AgMIP

`compare_multistep_agmip.ipynb` lance `run_protocol_agmip` avec exactement les
mêmes observations, étapes, candidats, bornes et transformation, et compare
le résultat à celui de `calibrate_ssm_multistep.ipynb`, qu'il faut exécuter
avant. Le protocole garde ses réglages par défaut : 10 départs par étape,
5 par candidat ajouté, puis 20 pour le step 7, une estimation conjointe par
moindres carrés pondérés.

| paramètre | vrai | plusieurs étapes | AgMIP step 6 | AgMIP step 7 |
|---|---|---|---|---|
| `tuEMRTLM` | 680 | 681,1 | 678,2 | 682,5 |
| `PLAPOW` | 2,10 | 2,087 | 2,19 | 1,87 |
| `SLA` | 0,021 | rejeté | 0,0228 | 0,0188 |
| `phyl` | 112 | rejeté | 125 | 86 |
| `IRUE` | 2,00 | 2,03 | 1,91 | 2,40 |
| `KPAR` | 0,65 | rejeté | 0,73 | 0,49 |
| `FRTRL` | 0,22 | rejeté | 0,163 | 0,245 |
| évaluations du modèle | | 1 494 | 2 126 | 3 672 |
| durée | | 7 min | 10 min | 19 min |

- **Les décisions de sélection diffèrent** avec la même règle. Le protocole
  retient quatre candidats inutiles avec des gains d'AICc de 0,04 à 1,4 pour
  trois d'entre eux. De si faibles écarts basculent sous l'effet de
  différences minimes en amont, par exemple `tuEMRTLM` à 678 au lieu de 681.
- **Le step 7 illustre l'équifinalité.** Avec 7 paramètres corrélés, il
  trouve des valeurs éloignées des vraies, mais des simulations aussi bonnes
  qu'avec les vraies valeurs, en calibration comme en évaluation.
- **La parcimonie de la sélection compte plus que la procédure.** Avec des
  mesures réelles, il faut lire les tables de sélection, se méfier des
  candidats retenus avec un gain d'AICc inférieur à 2, et vérifier la
  stabilité des décisions avec d'autres graines.

## SSM-iCrop2

`calibrate_icrop2_multistep.ipynb` applique la même procédure à SSM-iCrop2.
Trois points diffèrent de SSM, et le wrapper les prend en charge :

- **Une situation est un scénario sur une année**, seul cas où la macro
  écrit le journal `DailyO`. Le fichier `data/icrop2/situations_wheat_gorgan.csv`
  règle pour chaque saison `Run!B5` (ligne du scénario), `Run!B6 = 1`,
  l'année de semis `Manag!D5` et `Manag!E5 = 1`. Le wrapper reçoit
  `table = "DailyO"`.
- **Les paramètres d'une culture sont une ligne de la feuille `Crop`.**
  `ssm_param_table_row(workbook, "Crop", row = 72)` construit la table de
  `Wheat_Irr`, par exemple `IRUE` en `Crop!AC72`.
- **Les dates** sont reconstituées depuis `Pyear`, `DOY` et `DAP`, la saison
  de blé passant d'une année civile à l'autre.
- **Les résultats annuels** sont lus dans `YearlyO` par le nom de leur
  colonne, avec `yearly_table = "YearlyO"` : toute colonne, par exemple
  `dtHAR`, `MXLAI` ou, pour SSM-iCrop2N, `ISOLN`, se demande par son nom. Les
  noms présents aussi dans `DailyO`, comme `WGRN` ou `NGRN`, gardent leurs
  valeurs quotidiennes. Le même code sert à SSM-iCrop2 et SSM-iCrop2N, dont
  les colonnes ne sont pas aux mêmes places.

| étape | majeur | candidats | observations |
|---|---|---|---|
| phénologie | `tuHAR` | `frBSG`, `frTSG` | `dtBSG`, `dtHAR` |
| surface foliaire | `LAIMX` | `x2`, `frBLS` | `LAI` |
| biomasse | `IRUE` | `KPAR`, `HImax` | `WTOP`, `WGRN` |

Résultat sur le jeu synthétique, saisons 2010 à 2013 en calibration, 2014 en
évaluation, environ 12 minutes et 1 900 simulations :

| paramètre | rôle | décision | défaut | vrai | final |
|---|---|---|---|---|---|
| `tuHAR` | majeur | estimé | 2400 | 2250 | 2249 |
| `frBSG` | candidat | retenu | 0,675 | 0,63 | 0,629 |
| `frTSG` | candidat | rejeté | 0,905 | 0,905 | 0,905 |
| `LAIMX` | majeur | estimé | 6,5 | 5,5 | 5,56 |
| `x2` | candidat | retenu | 0,495 | 0,495 | 0,500 |
| `frBLS` | candidat | rejeté | 0,675 | 0,675 | 0,675 |
| `IRUE` | majeur | estimé | 2,2 | 2,0 | 2,003 |
| `KPAR` | candidat | retenu | 0,65 | 0,65 | 0,644 |
| `HImax` | candidat | rejeté | 0,5 | 0,5 | 0,5 |

- **Le candidat utile est retrouvé** : `frBSG`, qui avance le début du
  remplissage d'environ 8 jours, est retenu avec un gain d'AICc de 10.
- **Deux candidats inutiles sont retenus** avec des gains faibles : 1,0 pour
  `x2` et 1,4 pour `KPAR`. Leurs valeurs restent à 1 % de la valeur du
  classeur, donc sans conséquence ici, mais cela confirme la règle : un gain
  inférieur à 2 n'est pas convaincant.
- Sur la saison d'évaluation 2014, l'erreur relative sur le LAI passe de
  0,39 à 0,12, sur la biomasse de 0,42 à 0,16 et sur le rendement de 0,19 à
  0,07.

```bash
Rscript calibration/make_synthetic_data_icrop2.R
```

`calibrate_icrop2_agmip.ipynb` lance `run_protocol_agmip` avec les mêmes
entrées et compare les deux procédures :

| paramètre | vrai | plusieurs étapes | AgMIP step 6 | AgMIP step 7 |
|---|---|---|---|---|
| `tuHAR` | 2250 | 2249 | 2239 | 2249 |
| `frBSG` | 0,63 | 0,629 | 0,627 | 0,627 |
| `LAIMX` | 5,5 | 5,56 | 5,53 | 5,55 |
| `x2` | 0,495 | retenu : 0,500 | retenu : 0,500 | 0,498 |
| `frBLS` | 0,675 | rejeté | retenu : 0,684 | 0,676 |
| `IRUE` | 2,0 | 2,003 | 1,986 | 1,993 |
| `KPAR` | 0,65 | retenu : 0,644 | rejeté | rejeté |
| évaluations du modèle | | 1 922 | 2 065 | 4 084 |
| durée | | 12 min | 12 min | 25 min |

- **Les deux procédures retrouvent les valeurs cachées** à moins de 1 % près
  et retiennent le candidat utile `frBSG`.
- **Les candidats inutiles retenus diffèrent** : `x2` et `KPAR` d'un côté,
  `x2` et `frBLS` de l'autre, avec des gains d'AICc de 0,6 à 3,1. Leurs
  valeurs restent à environ 1 % de celles du classeur.
- **Le step 7 ne s'éloigne pas des vraies valeurs**, contrairement au cas
  SSM : les observations contraignent mieux les paramètres retenus.
- **Le protocole coûte environ trois fois plus de calcul** pour un résultat
  équivalent.

## Plusieurs variétés sur plusieurs sites

`calibrate_icrop2_multicultivar.ipynb` calibre ensemble deux variétés de blé
de SSM-iCrop2, `Wheat_Irr` (ligne 72 de la feuille `Crop`) et `Wheat_Rfd_mild`
(ligne 77), sur quatre sites : Gorgan, Tabriz, Hamedan et Kerman. Une
situation est une variété sur un site pour une année, de 2010 à 2013, soit 32
situations : 2010 à 2012 pour la calibration, 2013 pour l'évaluation.

**Situations.** Chaque situation réutilise la ligne 8 de la feuille `Run` et y
règle le site (`Run!B8`), la conduite (`Run!C8`), le sol (`Run!D8`) et la
variété (`Run!E8`), puis un scénario sur une année. Voir
`data/icrop2_multi/situations_wheat_multisite.csv`.

**Paramètres variétaux et d'espèce.** `ssm_cultivar_param_table()` construit
la table :

- un paramètre variétal devient un paramètre par variété, par exemple
  `tuHAR.Wheat_Irr` en `Crop!H72` et `tuHAR.Wheat_Rfd_mild` en `Crop!H77` ;
- un paramètre d'espèce garde un seul nom et une référence modèle, par
  exemple `IRUE` en `Crop!AC{Run!E8}` : le wrapper remplace `{Run!E8}` par la
  ligne de la variété de chaque situation.

CroptimizR propose aussi `sit_list` pour donner une valeur par groupe de
situations, mais refuse de l'associer aux paramètres candidats. Avec un nom
par variété, la sélection fonctionne, et elle se fait variété par variété.

| étape | majeurs | candidats | observations |
|---|---|---|---|
| phénologie | `tuHAR` par variété | `frBSG` par variété | `dtBSG`, `dtHAR` |
| surface foliaire | `LAIMX` par variété | `x2` par variété | `LAI` |
| biomasse | `IRUE` (espèce) | `KPAR` (espèce) | `WTOP`, `WGRN` |

Résultat sur le jeu synthétique, environ 2 000 évaluations du modèle en
29 minutes :

| paramètre | décision | défaut | vrai | après les étapes | final |
|---|---|---|---|---|---|
| `tuHAR.Wheat_Irr` | estimé | 2400 | 2250 | 2234 | 2254 |
| `tuHAR.Wheat_Rfd_mild` | estimé | 2400 | 2500 | 2500 | 2499 |
| `frBSG.Wheat_Irr` | retenu | 0,675 | 0,63 | 0,637 | 0,631 |
| `frBSG.Wheat_Rfd_mild` | rejeté | 0,675 | 0,675 | 0,675 | 0,675 |
| `LAIMX.Wheat_Irr` | estimé | 6,5 | 6,0 | 6,10 | 5,99 |
| `LAIMX.Wheat_Rfd_mild` | estimé | 5,5 | 5,0 | 4,97 | 4,96 |
| `x2.Wheat_Irr` | retenu | 0,495 | 0,495 | 0,510 | 0,498 |
| `x2.Wheat_Rfd_mild` | rejeté | 0,5 | 0,5 | 0,5 | 0,5 |
| `IRUE` | estimé | 2,2 | 2,0 | 2,02 | 2,00 |
| `KPAR` | retenu | 0,65 | 0,65 | 0,634 | 0,656 |

- **Chaque variété retrouve ses propres valeurs**, et le paramètre d'espèce
  `IRUE` est retrouvé à 1 % près.
- **La sélection agit variété par variété** : `frBSG` est retenu pour
  `Wheat_Irr`, où il a été modifié, et rejeté pour `Wheat_Rfd_mild`.
- **Deux candidats inutiles sont retenus**, `x2.Wheat_Irr` et `KPAR`, avec des
  valeurs à moins de 3 % de celles du classeur.
- **En évaluation sur 2013**, l'erreur sur le LAI et la biomasse diminue pour
  chaque variété et chaque site. Le rendement se dégrade légèrement pour
  `Wheat_Rfd_mild` et à Kerman, mais les valeurs cachées elles-mêmes font
  aussi mal : l'écart est dans le bruit de mesure.

**Coût.** Une évaluation simule 24 situations en environ 0,8 s, dont une
partie fixe d'environ 0,4 s : démarrage du programme et relecture des fichiers
météo à chaque appel.

```bash
Rscript calibration/make_synthetic_data_icrop2_multi.R
```

## Utiliser les valeurs calibrées

Une calibration ne modifie ni le classeur Excel, ni les données extraites. Les
valeurs trouvées sont dans le fichier `parameter_summary.csv` du dossier de
résultats : colonne `after_steps` pour les valeurs des étapes par processus,
`final` pour celles de l'étape finale. La ligne `Retained values` du notebook
indique lesquelles ont été retenues.

`ssm_write_calibrated()` les traduit en trois fichiers. Le notebook
`calibrate_icrop2_multicultivar.ipynb` les écrit dans
`results/icrop2_multicultivar/calibrated/` :

| fichier | contenu | usage |
|---|---|---|
| `calibrated_cells.csv` | chaque cellule à modifier, par exemple `Crop!H72` = 2233,64 | à reporter dans une copie du classeur Excel |
| `calibrated_set.txt` | les mêmes cellules en options `--set` | `ssm run` |
| `calibrated_plan.csv` | toutes les situations avec les valeurs calibrées | `ssm batch` |

Un paramètre variétal correspond à une cellule, dans la ligne de sa variété.
Un paramètre d'espèce, comme `IRUE`, correspond à une cellule par variété :
`Crop!AC72` et `Crop!AC77`.

**Simuler toutes les situations** avec les valeurs calibrées :

```bash
ssm batch calibration/results/icrop2_multicultivar/calibrated/calibrated_plan.csv \
  --table DailyO --vars LAI,WTOP,WGRN --out runs/calibrated
```

Ce plan reproduit exactement les simulations faites par le wrapper avec les
valeurs calibrées.

**Lancer une simulation** avec les valeurs calibrées : `xargs` lit les options
`--set` du fichier et les ajoute à la commande, guillemets compris.

```bash
xargs -a calibration/results/icrop2_multicultivar/calibrated/calibrated_set.txt \
  ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Manag!E5=1' \
  --table DailyO --out runs/calibrated_wheat_gol
```

**Les rendre permanentes** : reporter les valeurs de `calibrated_cells.csv`
dans une copie du classeur Excel, puis relancer `pipeline/sync.sh`. Une copie
évite de perdre la référence d'origine, qui sert à la régression.

Dans un autre notebook, la même fonction s'applique aux valeurs retenues :

```r
ssm_write_calibrated(model_options, selected_values, "dossier/de/sortie")
```

## Tests

```bash
Rscript calibration/tests/test_ssm_wrapper.R
```

`pipeline/sync.sh` les lance lorsque R et CroptimizR sont disponibles.
