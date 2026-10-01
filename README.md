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

`0 sugarcane.xls` ne contient pas de VBA et n'est pas porté.

Le déroulement des modèles et l'enchaînement des processus sont décrits dans
[`docs/SSM_Process_Graph.md`](docs/SSM_Process_Graph.md).

## Organisation

- `excel/` : classeurs d'origine, jamais modifiés par le pipeline.
- `vba/` : modules VBA extraits, pour relire et comparer le code source.
- `data/workbooks/<slug>/` : entrées du CLI. Un CSV par feuille, nommé
  d'après l'onglet Excel (`Run.csv`, `Weather.csv`...), et un `manifest.json`
  qui associe onglets, noms de code VBA (`Sheet1`, `Sheet5`...) et macros.
- `pipeline/` : extraction, conversion, régression et `sync.sh`.
- `SsmCli/Runtime/` : émulation du sous-ensemble VBA/Excel utilisé.
- `SsmCli/Converted/` : code généré et registre des macros.

## Prérequis

- SDK .NET 9 pour compiler et exécuter.
- Python 3 avec `pipeline/requirements.txt` pour régénérer le portage.
  Excel n'est pas nécessaire.

## Compiler

```bash
dotnet build SsmCli/SsmCli.vbproj -c Release
dotnet publish SsmCli/SsmCli.vbproj -c Release -r linux-x64 \
  --self-contained false -o publish/linux-x64
```

Remplacer `linux-x64` par `win-x64` pour Windows.

## Exécuter

```bash
ssm list
ssm run SSM_nlm_layer
ssm run SSM_nlm_layer --set Run!B9=250 --set Run!B11=1 --out runs/densite250
ssm run data/workbooks/SSM_ppm --quiet
```

- `<workbook>` est un slug ou un répertoire de classeur extrait. Les slugs sont
  cherchés dans `--data`, puis `$SSM_DATA`, puis le premier `data/workbooks`
  trouvé en remontant depuis le répertoire courant.
- `--set FEUILLE!A1=VALEUR` modifie une cellule d'entrée avant l'exécution.
  La feuille est désignée par son nom de code (`Sheet1`) ou son onglet (`Run`).
- `--out` choisit le répertoire de sortie, `output/<slug>` par défaut. Ce
  répertoire est un classeur complet, réutilisable comme entrée, accompagné de
  `run.json` qui liste toutes les cellules écrites par la macro.
- Codes de sortie : `0` succès, `1` erreur d'utilisation, `2` erreur
  d'exécution VBA. Dans ce dernier cas les résultats partiels sont écrits,
  comme dans Excel.

Les résultats se lisent dans les mêmes cellules que dans Excel : feuille
`Outputs` pour le journal quotidien, bloc de synthèse de la feuille `Run`.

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
- Le convertisseur refuse explicitement toute construction non gérée
  (`GoTo`, `On Error`, `With`, `Select Case`, variables de module, objets
  `Application`/`Worksheets`...). Il ne produit pas de code approximatif.

Limites connues : seuls les modules standards (`.bas`) sont convertis. Les
fonctions `Area_Circle` des modules de feuille sont inutilisées par les
macros. Les formules Excel ne sont pas recalculées : les feuilles portent les
valeurs mises en cache à l'extraction.

## Régénérer et vérifier

```bash
python3 -m venv .venv
.venv/bin/pip install -r pipeline/requirements.txt
pipeline/sync.sh
```

`sync.sh` utilise `.venv` automatiquement s'il existe, ou l'interpréteur
indiqué par la variable `PYTHON`.

Le script extrait, convertit, compile puis lance la régression. La régression
exécute chaque macro sur les entrées extraites et compare chaque cellule
écrite aux valeurs laissées par la dernière exécution Excel, avec une
tolérance relative de 1e-9.

État actuel : 10 classeurs reproduisent Excel à l'identique. Un classeur a
des résultats Excel périmés, décrits dans `pipeline/regression_known.json` :
ses écarts sont affichés sans faire échouer la régression.

- `SSM_nlm_layer` : les résultats Excel sont antérieurs à une modification
  des entrées. Le p-code compilé est identique au source.

Pour lever ces réserves, relancer la macro dans Excel, enregistrer, relancer
`pipeline/sync.sh`, puis retirer l'entrée de `regression_known.json`.
