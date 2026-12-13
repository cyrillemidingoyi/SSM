# SSM CLI

Portage en ligne de commande des modèles de culture SSM (Soltani & Sinclair,
*Modeling Physiology of Crop Development, Growth and Yield*, 2012), écrits à
l'origine en VBA dans des classeurs Excel. Le code VBA est converti
automatiquement en VB.NET et exécuté par un CLI .NET 9, sous Linux ou Windows,
sans Excel.

Le flux suit la même logique que le portage CELSIUS :

```text
excel/*.xls (VBA + feuilles, source scientifique)
        │
        ├── pipeline/xls_extract.py
        ▼
vba/<slug>/*.bas|*.cls            modules VBA exportés (versionnés)
data/workbooks/<slug>/            feuilles en CSV + manifest.json
        │
        ├── pipeline/convert_vba.py
        ▼
SsmCli/Converted/<slug>/*.vb      code généré
        │
        ├── dotnet build
        ▼
ssm run <slug>                    CLI
```

Les fichiers de `SsmCli/Converted/` sont générés : une correction scientifique
se fait dans le classeur Excel (ou dans `vba/`), puis le pipeline est relancé.
Le runtime situé dans `SsmCli/Runtime/` et `SsmCli/Program.vb` est maintenu à
la main.

## Modèles disponibles

| slug | macro | classeur | contenu |
|---|---|---|---|
| `SSM_tu_calc` | `tt_calc` | 1 | unités thermiques (pas de 24 h, 3 h, 1 h) |
| `SSM_pheno_bd` | `Pheno_bd` | 2 | phénologie en jours biologiques, photopériode |
| `SSM_pheno_bd_vz` | `Pheno_vz` | 3 | idem + vernalisation et neige |
| `SSM_srad_from_sunh` | `Srad_sunh` | 4 | rayonnement depuis la durée d'insolation |
| `SSM_srad_from_temp` | `Srad_temp` | 5 | rayonnement depuis l'amplitude thermique |
| `SSM_ppm` | `ppm` | 6 | production potentielle |
| `SSM_wlm` | `wlm` | 7 | production limitée par l'eau |
| `SSM_nlm` | `nlm` | 8 | production limitée par l'azote |
| `SSM_nlm_layer` | `nlm_L` | 9 | idem, sol multicouche |
| `my_nlm_L_wht_009` | `nlm_L` | variante blé du modèle 9 |  |
| `my_nlm_Z_wht_009` | `nlm` | variante blé du modèle 8 |  |
| `SSM-iCrop2_2023_2_20` | `iCrop2` | `SSM-iCrop2/` | SSM-iCrop2 : 10 scénarios cultures × sites, 5 ans chacun |
| `SSM-iCrop2_2023_2_20_daily` | `iCrop2` | `SSM-iCrop2/` | copie réglée sur 1 scénario × 1 an, pour le journal quotidien |

`0 sugarcane.xls` ne contient pas de VBA et n'est pas porté.

### SSM-iCrop2

SSM-iCrop2 est le successeur des classeurs SSM : un simulateur par lots pour
de nombreuses cultures et de nombreux sites. La feuille `Run` liste des
scénarios ; chacun renvoie à une ligne des feuilles `Location`, `Manag`,
`Soil` et à une colonne de la feuille `Crop`, et est simulé sur plusieurs
années. Les résultats vont dans `YearlyO`, une ligne par scénario et par
année, et dans `DailyO`, le journal quotidien, que la macro n'écrit que pour
un seul scénario sur une seule année (`Run!B6 = 1` et colonne `yrno` de la
feuille `Manag` à 1).

La météo est lue dans un classeur par station, ouvert par la macro avec
`Workbooks.Open`. Les classeurs `.xls` et `.xlsm` sont pris en charge ; les
classeurs ouverts par les macros sont cherchés dans les sous-dossiers
`Weather` et `Climate` du dossier du modèle, et parmi ses classeurs sans VBA. Ces classeurs, dans `excel/SSM-iCrop2/Weather/`, sont
extraits dans `data/external/SSM-iCrop2/Weather/`. Le programme retrouve
chaque fichier par son nom, sans tenir compte des majuscules ni du dossier
écrit dans la colonne E de la feuille `Location` : un chemin
`D:\SSM-iCrop2\Weather\...` écrit pour une autre machine fonctionne aussi.

```bash
ssm run SSM-iCrop2_2023_2_20 --vars WTOP,WGRN               # table YearlyO par défaut
ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Run!B5=9'  # un seul scénario
ssm run SSM-iCrop2_2023_2_20 --table DailyO --set 'Run!B6=1' --set 'Manag!E5=1'  # journal : 1 scénario, 1 an
```

Une exécution complète, 10 scénarios sur 5 ans, prend environ 0,8 s.

Le déroulement des modèles et l'enchaînement des processus sont décrits dans
[`docs/SSM_Process_Graph.md`](docs/SSM_Process_Graph.md) pour les classeurs
SSM, et dans [`docs/SSM-iCrop2_Process_Graph.md`](docs/SSM-iCrop2_Process_Graph.md)
pour SSM-iCrop2, avec une comparaison des deux modèles. Le modèle
multi-cultures SSM_allcrop_fababean_may2020 (blé, maïs, légumineuses) est
décrit et comparé à SSM-iCrop2N dans
[`docs/SSM_allcrop_fababean_may2020_Process_Graph.md`](docs/SSM_allcrop_fababean_may2020_Process_Graph.md), ses anomalies dans
[`docs/SSM_allcrop_fababean_may2020_issues.md`](docs/SSM_allcrop_fababean_may2020_issues.md). Les anomalies
relevées dans le code VBA de SSM-iCrop2 sont décrites, avec une démonstration
et une correction proposée, dans
[`docs/SSM-iCrop2_issues.md`](docs/SSM-iCrop2_issues.md).

## Organisation

- `excel/` : classeurs d'origine, jamais modifiés par le pipeline.
- `vba/` : modules VBA extraits, pour relire et comparer le code source.
- `data/external/` : classeurs ouverts par les macros, comme la météo de
  SSM-iCrop2, extraits de la même façon.
- `data/workbooks/<slug>/` : entrées du CLI. Un CSV par feuille, nommé
  d'après l'onglet Excel (`Run.csv`, `Weather.csv`...), et un `manifest.json`
  qui associe onglets, noms de code VBA (`Sheet1`, `Sheet5`...) et macros.
- `pipeline/` : extraction, conversion, régression, tests du CLI et `sync.sh`.
- `examples/` : plan d'exemple pour `ssm batch`.
- `calibration/` : wrapper CroptimizR, notebook et données de calibration.
- `SsmCli/Runtime/` : émulation du sous-ensemble VBA/Excel utilisé.
- `SsmCli/Cli/` : références de cellules, tableaux de sortie et mode lot.
- `SsmCli/Converted/` : code généré et registre des macros.

## Prérequis

- Pour compiler : SDK .NET 9.
- Pour exécuter : runtime .NET 9, ou rien du tout avec la version autonome
  décrite plus bas.
- Pour régénérer le portage : Python 3 avec `pipeline/requirements.txt`, dont
  `openpyxl` pour les classeurs météo `.xlsx` de SSM-iCrop2.
  Excel n'est pas nécessaire.

## Compiler

```bash
dotnet build SsmCli/SsmCli.vbproj -c Release
```

L'exécutable de compilation, `SsmCli/bin/Release/net9.0/ssm`, sert au
développement et aux tests : il est remplacé à chaque compilation. Pour un
usage courant, on publie le CLI et on installe la commande `ssm` comme
ci-dessous.

## Installer la commande `ssm`

Deux formes de publication existent, sous Linux comme sous Windows :

| forme | taille | sur la machine cible |
|---|---|---|
| dépendante de .NET | moins de 1 Mo, quelques fichiers | runtime .NET 9 requis |
| autonome | environ 70 Mo, un seul fichier | rien à installer |

La publication demande le SDK .NET 9, mais une version autonome peut ensuite
être copiée sur une machine sans .NET. On peut publier pour Windows depuis
Linux, et inversement. Les fichiers `.pdb` sont facultatifs : ils ne servent
qu'au débogage.

### Où `ssm` trouve les classeurs

Un slug comme `SSM_nlm_layer` est cherché dans cet ordre :
1. le répertoire donné par `--data` ;
2. la variable d'environnement `SSM_DATA` ;
3. un dossier `data/workbooks` en remontant depuis le répertoire courant ;
4. un dossier `data/workbooks` en remontant depuis l'emplacement réel de
   l'exécutable, liens symboliques résolus.

Si l'exécutable reste dans `publish/` à l'intérieur du dépôt, les classeurs du
projet sont donc trouvés automatiquement, depuis n'importe quel répertoire. Si
l'exécutable est copié ailleurs, il faut définir `SSM_DATA`. Un chemin de
classeur, par exemple `ssm run chemin/vers/classeur`, fonctionne toujours.

### Linux

Avec le runtime .NET 9 ou plus récent installé (le projet utilise
`RollForward=LatestMajor`, donc un runtime majeur plus récent suffit) :

```bash
cd ~/projects/SSM
dotnet publish SsmCli/SsmCli.vbproj -c Release -r linux-x64 \
  --self-contained false -o publish/linux-x64
mkdir -p ~/.local/bin
ln -sf "$PWD/publish/linux-x64/ssm" ~/.local/bin/ssm
ssm --version
```

Sans .NET sur la machine cible :

```bash
dotnet publish SsmCli/SsmCli.vbproj -c Release -r linux-x64 \
  --self-contained true -p:PublishSingleFile=true -o publish/linux-x64-standalone
ln -sf "$PWD/publish/linux-x64-standalone/ssm" ~/.local/bin/ssm
```

`~/.local/bin` figure dans le `PATH` de la plupart des distributions. Sinon,
ajouter `export PATH="$HOME/.local/bin:$PATH"` à `~/.bashrc`. Comme `ssm` est
un lien vers `publish/`, il suffit de republier pour mettre la commande à jour.

Pour une autre machine Linux sans .NET, copier le seul fichier
`publish/linux-x64-standalone/ssm` et les données, puis définir `SSM_DATA` :

```bash
install -m 755 ssm ~/.local/bin/ssm
echo 'export SSM_DATA="$HOME/ssm-data/workbooks"' >> ~/.bashrc
```

### Windows

Dans PowerShell, depuis une copie du dépôt, par exemple `C:\projets\SSM`.

Avec le runtime .NET 9 ou plus récent installé (le projet utilise
`RollForward=LatestMajor`, donc un runtime majeur plus récent suffit) :

```powershell
cd C:\projets\SSM
dotnet publish SsmCli\SsmCli.vbproj -c Release -r win-x64 --self-contained false -o publish\win-x64
$dir = (Resolve-Path publish\win-x64).Path
$path = [Environment]::GetEnvironmentVariable('Path', 'User')
if (($path -split ';') -notcontains $dir) {
  [Environment]::SetEnvironmentVariable('Path', "$path;$dir", 'User')
}
```

Sans .NET sur la machine cible, publier la version autonome, puis ajouter
`publish\win-x64-standalone` au `PATH` de la même manière :

```powershell
dotnet publish SsmCli\SsmCli.vbproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o publish\win-x64-standalone
```

Ouvrir ensuite un nouveau terminal pour que le `PATH` soit pris en compte,
puis vérifier avec `ssm --version`.

Pour une autre machine Windows sans .NET, copier le seul fichier
`publish\win-x64-standalone\ssm.exe` dans un dossier, par exemple
`%LOCALAPPDATA%\ssm`, ajouter ce dossier au `PATH` comme ci-dessus, et
indiquer les données :

```powershell
[Environment]::SetEnvironmentVariable('SSM_DATA', 'C:\ssm-data\workbooks', 'User')
```

### Vérifications effectuées

- Linux : `ssm` installé par lien symbolique et lancé depuis un autre
  répertoire retrouve les classeurs du projet, pour les deux formes.
- Linux sans .NET, dans un conteneur Debian vierge : la version dépendante
  refuse de démarrer (« You must install .NET »), la version autonome exécute
  le plan d'exemple complet.
- Windows : les deux formes s'exécutent, trouvées par le `PATH` dans
  PowerShell, avec recherche automatique des données ou `SSM_DATA`. Elles
  donnent les mêmes résultats que sous Linux. La version autonome n'a pas pu
  être essayée sur un Windows sans .NET.

### Publier une version pour les utilisateurs

Les archives de distribution sont construites par GitHub Actions
(`.github/workflows/release.yml`), jamais à la main :

```bash
git tag v1.0.1
git push origin v1.0.1
```

Le workflow refait le build, la régression et les tests du CLI, puis publie
une Release contenant `ssm-<version>-linux-x64.tar.gz`,
`ssm-<version>-win-x64.zip` et `SHA256SUMS.txt`. Chaque archive contient
l'exécutable autonome, `data/workbooks`, le README et, pour Windows, le guide
d'installation. Elle se suffit à elle-même : l'utilisateur n'installe ni .NET,
ni Excel, ni Python, et n'a pas à définir `SSM_DATA`, puisque `ssm` trouve
`data/workbooks` à côté de lui. Le numéro du tag devient celui de
`ssm --version`.

Pour essayer le workflow sans créer de tag, le lancer à la main depuis l'onglet
Actions (`workflow_dispatch`) en saisissant la version.

### Ce que l'utilisateur fait de l'archive

L'archive contient un lanceur `ssm-shell` (`packaging/ssm-shell.cmd` sous
Windows, `packaging/ssm-shell.sh` ailleurs). Un double-clic ouvre un terminal
dans lequel `ssm` est une commande : le lanceur met son propre dossier en tête
du `PATH` de cette fenêtre, et se place dans le dossier personnel de
l'utilisateur. Rien n'est installé, rien n'est modifié hors de cette fenêtre,
et il n'y a rien à désinstaller.

C'est la voie recommandée : elle évite de taper le chemin complet de
`ssm.exe` et de modifier le `PATH` du compte. Le `PATH` permanent décrit dans
le guide Windows reste utile pour un poste de travail régulier.

Un double-clic sur `ssm.exe` lui-même n'est pas utile : `ssm` est un programme
en ligne de commande, il affiche son aide et se termine, donc la fenêtre se
referme aussitôt.

## Exécuter

```bash
ssm list
ssm params SSM_nlm_layer --sheet Crops
ssm run SSM_nlm_layer
ssm run SSM_nlm_layer --set Crops:PLAPOW=2.3 --set 'Run!B9=250' --vars LAI,WTOP,WGRN
ssm batch plan.csv --vars LAI,WGRN --out runs/calib
```

### Utiliser de nouvelles données dans un modèle existant

Un classeur Open XML (`.xlsx` ou `.xlsm`) dont les feuilles contiennent de
nouvelles données peut être lancé avec un modèle déjà converti :

```bash
ssm run SSM_allcrop_all_legumes_oct26_Chickpea.xlsm \
  --model SSM_allcrop_fababean_may2020 --table DailyO --out results/chickpea
```

Le classeur est lu sans exécuter son VBA. Ses feuilles et les classeurs du
sous-dossier voisin `Climate/` (casse ignorée, par exemple `climate/`) sont extraits dans le cache utilisateur. La clé
du cache inclut les chemins, tailles et dates de modification des entrées ; une
modification du classeur ou de la météo provoque donc une nouvelle extraction.
Le chemin du cache et le modèle choisi sont affichés lors de la première
importation et conservés dans les manifestes et `run.json`.

`--model` est obligatoire pour un fichier Excel : il rend explicite le moteur
scientifique utilisé. Les slugs et dossiers extraits existants restent
compatibles et ne demandent pas cette option.

- `<workbook>` est un slug ou un répertoire de classeur extrait. Les slugs sont
  cherchés dans `--data`, puis `$SSM_DATA`, puis le premier `data/workbooks`
  trouvé en remontant depuis le répertoire courant.
- Codes de sortie : `0` succès, `1` erreur d'utilisation ou d'entrée, `2`
  erreur d'exécution VBA. En cas d'erreur VBA, les résultats partiels sont
  écrits, comme dans Excel. Avec la variable `SSM_DEBUG=1`, `ssm run`
  affiche aussi la pile d'appels : elle donne la ligne du code traduit
  (`SsmCli/Converted/<slug>/Module2.vb`) où l'erreur s'est produite.

### Désigner une cellule

- `Feuille!A1` : une cellule. La feuille est désignée par son onglet (`Crops`)
  ou son nom de code VBA (`Sheet5`).
- `Feuille:NOM` : un paramètre nommé, c'est-à-dire la valeur en colonne B à
  côté de l'étiquette `NOM =` ou `NOM:` en colonne A. C'est la disposition des
  feuilles Run, Crops et Soils. `ssm params <workbook>` liste ces noms avec
  leur cellule et leur valeur.

Dans un terminal Bash, une référence qui contient `!` doit être entre
apostrophes, par exemple `--set 'Run!B9=250'` ou `--table 'Srad!16'` : sinon,
Bash interprète `!B9` comme un rappel de l'historique et répond
`event not found`. Les noms avec des espaces demandent aussi des apostrophes :
`--set 'Run:Sowing DOY=360'`. Dans un fichier de plan, aucune précaution n'est
nécessaire.

Deux autres façons d'éviter le problème :

- désigner la cellule par son nom plutôt que par son adresse, par exemple
  `--set 'Run:No of scenarios=1'` au lieu de `--set 'Run!B6=1'` ;
- désactiver cette fonction de Bash pour la session avec `set +H`.

Les noms sont ceux des étiquettes de la feuille, qui diffèrent parfois des
variables VBA : par exemple `tuTLGBSG` pour `tuTLMBSG`, `phyl` pour `PHYL`,
`iDEPORT` pour `DEPORT`. Les tableaux par couche de la feuille Soils se
désignent par cellule.

### Une simulation : `ssm run`

- `--set REF=VALEUR` modifie une entrée avant l'exécution, répétable.
- `--vars A,B,...` limite `daily.csv` aux variables demandées. Ce sont les
  en-têtes du tableau quotidien, la feuille `Outputs` par défaut. Les colonnes
  clés `Yr`, `DOY` et `DAP` sont ajoutées, sauf avec `--no-keys`.
- `--table FEUILLE[!LIGNE]` désigne un autre tableau quotidien, par exemple
  `Sheet2` pour `SSM_tu_calc`, `Srad!16` pour les classeurs de rayonnement ou
  `DailyO` pour le journal de SSM-iCrop2. Par défaut : la première des
  feuilles `Outputs`, `DailyO`, `YearlyO` dans laquelle l'exécution a écrit
  des lignes de résultats.
- `--out` choisit le répertoire de sortie, `output/<slug>` par défaut.
- `--no-workbook` n'écrit pas le classeur complet.

Si la table demandée avec `--table` reste vide, parce que la macro n'y a rien
écrit pendant cette exécution, `ssm` enregistre quand même les autres
résultats, n'écrit pas `daily.csv` et affiche un avertissement. Exemple :
`--table DailyO` sur SSM-iCrop2 sans régler un seul scénario sur un an.

Le répertoire de sortie contient :
- `daily.csv` : une ligne par jour simulé, avec uniquement les cellules
  écrites par cette exécution. Les valeurs restées d'une exécution antérieure,
  par exemple les colonnes d'eau quand `water = 0`, sont vides ;
- `summary.csv` : les autres cellules écrites, typiquement la synthèse de la
  feuille Run, avec leur libellé ;
- `run.json` : la liste de toutes les cellules écrites ;
- sauf avec `--no-workbook`, le classeur complet après exécution
  (`manifest.json` et `sheets/`), réutilisable comme entrée.

### Plusieurs simulations : `ssm batch`

Le mode lot exécute toutes les lignes d'un plan en un seul appel. Chaque
classeur n'est chargé qu'une fois, et les simulations tournent en parallèle.
C'est le mode à utiliser pour une calibration ou une analyse de sensibilité.

Le plan est un CSV, ou `-` pour l'entrée standard. Les colonnes `id` et
`workbook` sont obligatoires, `macro` est facultative, et chaque autre colonne
est une référence de cellule. Une valeur vide garde la valeur du classeur.

```csv
id,workbook,Crops:PLAPOW,Run:Sowing DOY
base,SSM_nlm_layer,,
p23,SSM_nlm_layer,2.3,
late,SSM_nlm_layer,,360
```

Options : `--vars`, `--table`, `--no-keys` et `--data` comme pour `run`,
`--parallel N` (nombre de processeurs par défaut) et `--save-workbooks` pour
écrire aussi chaque classeur complet.

Sorties dans `--out`, `output/batch` par défaut :
- `daily.csv` et `summary.csv`, avec une colonne `id` en tête ;
- `status.csv` : `ok`, `vba_error` ou `input_error` pour chaque ligne, avec
  le message. Une ligne en erreur n'arrête pas les autres.

Le résultat ne dépend pas de `--parallel`. À titre indicatif, 500 simulations
de `SSM_nlm_layer` prennent environ 5 s en séquentiel et 3 s sur 16 cœurs,
contre environ 85 s en appels `ssm run` séparés.

Les résultats se lisent dans les mêmes cellules que dans Excel : feuille
`Outputs` pour le journal quotidien, bloc de synthèse de la feuille `Run`.

## Calibration

Le dossier [`calibration/`](calibration/README.md) relie le CLI à CroptimizR.
Il contient un wrapper R, des notebooks de calibration pour SSM et
SSM-iCrop2, des modèles de fichiers pour les situations et les observations,
et des jeux d'observations synthétiques produits par le modèle pour valider
la chaîne. Les valeurs calibrées s'exportent en cellules du classeur, en
options `--set` et en plan pour `ssm batch` : voir la section « Utiliser les
valeurs calibrées » de son README.

## Principes de la conversion

- Chaque module devient une classe. Chaque appel de procédure s'exécute dans un
  objet « frame » dont les champs sont les variables locales. Les blocs
  `GoSub` deviennent des méthodes qui partagent ces variables.
- Toutes les variables sont des `VbaValue`, une émulation de `Variant` :
  `Empty` vaut 0 ou "", un nombre est inférieur à une chaîne, `And`/`Or` sont
  binaires sur les entiers.
- Les erreurs VBA sont reproduites : division par zéro (11), `0/0` et
  dépassement (6), argument invalide pour `Sqr`, `Log` ou `^` (5), cellule
  hors feuille (1004). Une boucle qui lit la météo au-delà des données
  s'arrête donc sur l'erreur 1004, comme Excel au-delà de la ligne 65536.
- `SheetN.[A1]`, `SheetN.Range("A1")` et `SheetN.Cells(r, c)` conservent leur
  syntaxe. `SheetN` désigne la feuille de nom de code `SheetN`. `[A1]` et
  `Range` sans feuille désignent la feuille active, la première feuille par
  défaut, modifiable avec `--active-sheet`.
- Une écriture de cellule suit Excel : une chaîne numérique devient un nombre,
  une chaîne vide ou `Empty` efface la cellule.
- `Select Case`, `WorksheetFunction` (`Max`, `Min`, `Sum`, `Average`, `Ln`),
  l'écriture d'un bloc `Range(Cells(...), Cells(...)) = valeur` et les
  fonctions de texte et de conversion (`UCase`, `Trim`, `Left`, `Mid`,
  `InStr`, `CStr`, `CDbl`, `Val`...) sont pris en charge. Un appel à une
  fonction ou à un objet inconnu arrête la conversion avec un message.
- `ThisWorkbook`, `ActiveWorkbook`, `Worksheets("Crop")` ou `Worksheets(1)`,
  `Workbooks.Open`, `Application` et `Cells(r, c).Formula` sont émulés. Une
  variable affectée par `Set` reçoit le type de l'objet quand il est connu,
  par exemple `Workbook` pour `Set wb = Workbooks.Open(...)` : l'accès à ses
  cellules est alors cinq fois plus rapide qu'en liaison tardive.
- Le convertisseur refuse explicitement toute construction non gérée
  (`GoTo`, `On Error`, `With`, `Select Case`, variables de module, `Sheets`,
  `MsgBox`...). Il ne produit pas de code approximatif.

Limites connues : seuls les modules standards (`.bas`) sont convertis. Les
fonctions `Area_Circle` des modules de feuille sont inutilisées par les
macros. Les formules Excel ne sont pas recalculées : les feuilles portent les
valeurs mises en cache à l'extraction.

## Tests du CLI

`pipeline/test_cli.py` vérifie les fonctions du CLI autour du modèle : une ligne
de `batch` donne le même résultat que `run`, le résultat ne dépend pas de
`--parallel`, `--vars` ne garde que les colonnes demandées, les colonnes
périmées sortent vides, les paramètres nommés équivalent aux cellules, et une
erreur sur une ligne du plan n'arrête pas les autres.

```bash
python3 pipeline/test_cli.py            # compile puis teste
python3 pipeline/test_cli.py --no-build
```

Un plan d'exemple est fourni dans `examples/plan_nlm_layer.csv`.

## Régénérer et vérifier

```bash
python3 -m venv .venv
.venv/bin/pip install -r pipeline/requirements.txt
pipeline/sync.sh
```

`sync.sh` utilise `.venv` automatiquement s'il existe, ou l'interpréteur
indiqué par la variable `PYTHON`.

Le script extrait, convertit, compile, lance la régression puis les tests du CLI. La régression
exécute chaque macro sur les entrées extraites et compare chaque cellule
écrite aux valeurs laissées par la dernière exécution Excel, avec une
tolérance relative de 1e-9.

État actuel : les 11 classeurs SSM et le classeur SSM-iCrop2 complet
(2 805 cellules de `YearlyO`) reproduisent Excel. Les seuls écarts sont au
dernier chiffre des nombres flottants, avec un écart relatif inférieur à 1e-15.
La copie journalière de SSM-iCrop2 attend une exécution dans Excel (voir
`pipeline/regression_known.json`).

Si les résultats Excel d'un classeur deviennent périmés, par exemple après une
modification des entrées sans relancer la macro, on peut l'inscrire dans
`pipeline/regression_known.json` avec la raison. Ses écarts sont alors affichés
sans faire échouer la régression. Retirer l'entrée dès que la macro a été
relancée dans Excel.
