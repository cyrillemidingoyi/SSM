# Installer SSM et simuler le pois chiche sous Windows

Ce guide explique, pas à pas, comment préparer un ordinateur Windows neuf, installer SSM et exécuter la simulation contenue dans le classeur `SSM_allcrop_all_legumes_oct26_Chickpea.xlsm`.

Il s'adresse à une personne qui n'est pas informaticienne. Les commandes peuvent être copiées telles quelles dans PowerShell. La simulation ne crée aucun dossier dans le dossier source de la plateforme SSM : ses résultats sont écrits uniquement dans le répertoire de travail du projet `EU_Legume_Futures`.

## 1. Ce qu'il faut avoir avant de commencer

Demander au responsable du projet de fournir les éléments suivants :

- l'exécutable Windows récent `ssm.exe`, publié en version autonome pour Windows 64 bits ;
- le répertoire de travail `EU_Legume_Futures`, qui doit contenir le classeur et le dossier climatique décrits ci-dessous ;
- si possible, la somme de contrôle SHA-256 de `ssm.exe`, afin de vérifier que le téléchargement n'a pas été altéré.

La version de `ssm.exe` fournie doit impérativement prendre en charge :

- les entrées Excel `.xlsx` et `.xlsm` ;
- l'option `--model` ;
- l'importateur Open XML `ssm-openxml-v1`.

> **Attention pour le responsable de la distribution :** l'ancien exécutable Windows daté du 1er octobre 2026 dans `publish/win-x64-standalone` est antérieur à l'ajout de l'import direct des classeurs Excel. Il ne doit pas être distribué pour ce cas d'usage. Il faut republier SSM à partir des sources actuelles en incluant `SsmCli/ExcelImporter.vb`. La procédure se trouve à l'annexe A.

## 2. Principe de l'installation retenue

L'installation recommandée utilise un exécutable autonome :

- Microsoft Excel n'est pas nécessaire pour exécuter SSM ;
- les macros VBA du classeur ne sont pas exécutées ;
- Python, R, Visual Studio, Git et le SDK .NET ne sont pas nécessaires sur le PC de l'utilisateur ;
- le programme est installé dans le profil Windows de l'utilisateur, sans droits administrateur ;
- le code de la plateforme et les données de simulation restent séparés.

Les trois emplacements sont les suivants :

| Rôle | Emplacement Windows |
|---|---|
| Programme installé | `%LOCALAPPDATA%\Programs\SSM\ssm.exe` |
| Répertoire de travail | `%USERPROFILE%\projects\EU_Legume_Futures\SSM` |
| Cache automatique des classeurs | `%LOCALAPPDATA%\ssm\imports` |

`%USERPROFILE%` correspond généralement à `C:\Users\Prénom.Nom`. Il ne faut pas saisir littéralement `%USERPROFILE%` dans l'Explorateur de fichiers si l'on utilise les commandes PowerShell proposées ci-dessous : PowerShell le déterminera automatiquement.

## 3. Vérifier le type du PC

1. Ouvrir le menu **Démarrer**.
2. Ouvrir **Paramètres**.
3. Sélectionner **Système**, puis **Informations système** ou **À propos**.
4. Repérer **Type du système**.

Si la ligne indique un système `x64` ou « processeur 64 bits », utiliser `ssm.exe` pour `win-x64`.

Si elle indique `ARM64`, demander au responsable une publication `win-arm64`. Ne pas supposer qu'un exécutable `win-x64` sera adapté à tous les PC ARM.

## 4. Ouvrir PowerShell

1. Ouvrir le menu **Démarrer**.
2. Taper `PowerShell`.
3. Ouvrir **Windows PowerShell** ou **Terminal** avec un onglet PowerShell.

Il n'est pas nécessaire de choisir « Exécuter en tant qu'administrateur ».

Dans la suite du guide, chaque bloc gris est une commande. La copier, la coller dans PowerShell, puis appuyer sur **Entrée**.

## 5. Installer l'exécutable autonome SSM

### 5.1 Créer le dossier d'installation du programme

Exécuter :

```powershell
$SsmInstall = Join-Path $env:LOCALAPPDATA "Programs\SSM"
New-Item -ItemType Directory -Path $SsmInstall -Force | Out-Null
Write-Host $SsmInstall
```

PowerShell affiche un chemin semblable à :

```text
C:\Users\Alice\AppData\Local\Programs\SSM
```

Ce dossier est distinct du répertoire source de la plateforme SSM.

### 5.2 Copier `ssm.exe`

Supposons que le fichier reçu se trouve dans le dossier **Téléchargements**. Exécuter :

```powershell
$DownloadedSsm = Join-Path $env:USERPROFILE "Downloads\ssm.exe"
Copy-Item -LiteralPath $DownloadedSsm -Destination (Join-Path $SsmInstall "ssm.exe") -Force
```

Si Windows utilise le nom français `Téléchargements`, la variable `Downloads` reste généralement correcte dans PowerShell. Si la commande indique que le fichier est absent, localiser `ssm.exe` dans l'Explorateur, maintenir la touche **Maj** enfoncée, faire un clic droit sur le fichier, choisir **Copier en tant que chemin**, puis utiliser ce chemin :

```powershell
Copy-Item -LiteralPath "C:\chemin\copié\ssm.exe" -Destination (Join-Path $SsmInstall "ssm.exe") -Force
```

### 5.3 Débloquer le fichier téléchargé

Exécuter uniquement si le fichier vient d'une source de confiance :

```powershell
Unblock-File -LiteralPath (Join-Path $SsmInstall "ssm.exe")
```

Si Microsoft Defender SmartScreen affiche un avertissement lors du premier lancement, vérifier l'origine du fichier et sa somme SHA-256 avant de continuer. Ne pas désactiver l'antivirus.

### 5.4 Vérifier la somme SHA-256, si elle a été fournie

```powershell
Get-FileHash -LiteralPath (Join-Path $SsmInstall "ssm.exe") -Algorithm SHA256
```

Comparer attentivement la valeur affichée à celle communiquée par le responsable. Elles doivent être strictement identiques.

### 5.5 Ajouter SSM au chemin des programmes de l'utilisateur

Cette opération permet de taper simplement `ssm` dans PowerShell :

```powershell
$CurrentUserPath = [Environment]::GetEnvironmentVariable("Path", "User")
$PathItems = @($CurrentUserPath -split ";" | Where-Object { $_ })
if ($PathItems -notcontains $SsmInstall) {
    $NewUserPath = (($PathItems + $SsmInstall) -join ";")
    [Environment]::SetEnvironmentVariable("Path", $NewUserPath, "User")
}
$env:Path = "$SsmInstall;$env:Path"
```

Fermer ensuite toutes les fenêtres PowerShell, puis en ouvrir une nouvelle. Cette fermeture est importante : les programmes déjà ouverts ne voient pas toujours la nouvelle variable `Path`.

### 5.6 Vérifier l'installation

Dans la nouvelle fenêtre PowerShell, exécuter :

```powershell
Get-Command ssm
ssm --version
ssm --help
```

Les résultats attendus sont :

- `Get-Command ssm` indique le chemin `%LOCALAPPDATA%\Programs\SSM\ssm.exe` ;
- `ssm --version` affiche un numéro de version ;
- `ssm --help` affiche notamment les commandes `list`, `params`, `run` et `batch`, ainsi que l'option `--model`.

Si `--model` n'apparaît pas, l'exécutable est trop ancien pour simuler directement le fichier `.xlsm`. Le remplacer par une publication récente.

## 6. Installer les données du projet

Le répertoire Linux indiqué dans le projet :

```text
/home/midingoyi/projects/EU_Legume_Futures/SSM
```

correspond, dans ce guide Windows, à :

```text
C:\Users\<utilisateur>\projects\EU_Legume_Futures\SSM
```

où `<utilisateur>` est le nom du compte Windows.

Copier le dossier `EU_Legume_Futures` reçu dans le dossier `projects` du compte Windows. À la fin, l'organisation minimale doit être la suivante :

```text
C:\Users\<utilisateur>\projects\EU_Legume_Futures\SSM\
├── SSM_allcrop_all_legumes_oct26_Chickpea.xlsm
└── climate\
    ├── Dedelow.xlsx
    ├── Muncheberg2021-2024.xlsx
    ├── Münchenberg.xlsx
    └── San_Piero.xlsx
```

Points importants :

- le dossier `climate` doit être placé à côté du fichier `.xlsm` ;
- SSM accepte `climate` ou `Climate`, sans distinction de majuscules ;
- le fichier utilisé ici s'appelle exactement `Muncheberg2021-2024.xlsx`, sans tréma ;
- ne pas déplacer les fichiers climatiques dans le dossier d'installation du programme ;
- ne pas créer de dossier de simulation dans le dépôt de la plateforme SSM ;
- fermer le classeur dans Excel avant la simulation, pour éviter les fichiers temporaires et toute confusion sur la version lue.

SSM lit le classeur et les fichiers climatiques, mais ne modifie pas les originaux. Il crée une copie technique dans le cache utilisateur.

## 7. Vérifier les fichiers avant la simulation

Ouvrir PowerShell et exécuter :

```powershell
$WorkDir = Join-Path $env:USERPROFILE "projects\EU_Legume_Futures\SSM"
$Workbook = Join-Path $WorkDir "SSM_allcrop_all_legumes_oct26_Chickpea.xlsm"
$ClimateFile = Join-Path $WorkDir "climate\Muncheberg2021-2024.xlsx"

Write-Host "Répertoire de travail : $WorkDir"
Test-Path -LiteralPath $WorkDir
Test-Path -LiteralPath $Workbook
Test-Path -LiteralPath $ClimateFile
```

Les trois dernières lignes doivent afficher :

```text
True
True
True
```

Si une ligne affiche `False`, ne pas lancer la simulation. Vérifier l'emplacement et l'orthographe du fichier concerné.

Pour afficher le contenu du dossier :

```powershell
Get-ChildItem -LiteralPath $WorkDir
Get-ChildItem -LiteralPath (Join-Path $WorkDir "climate")
```

## 8. Comprendre les options de cette simulation

La commande de référence utilise les réglages suivants :

| Option | Valeur | Rôle |
|---|---|---|
| Fichier d'entrée | `SSM_allcrop_all_legumes_oct26_Chickpea.xlsm` | Classeur du projet pois chiche |
| `--model` | `SSM_allcrop_fababean_may2020` | Moteur SSM converti qui exécute ce classeur |
| `--table` | `DailyO` | Feuille contenant les sorties journalières |
| `Location!B11` | `52.5` | Latitude utilisée pour la station Münchenberg |
| `Location!D11` | `Muncheberg2021-2024.xlsx` | Fichier climatique local, à la place de l'ancien chemin Linux |
| `--out` | `.\results\chickpea` | Dossier de résultats, situé dans le répertoire de travail |

Le point dans `52.5` est obligatoire. Dans la commande, ne pas écrire `52,5`.

Le modèle contient plusieurs scénarios, mais la configuration actuelle du classeur exécute un scénario à partir de la ligne définie dans la feuille `Run`. Ne modifier ni `Run!B5` ni `Run!B6` pour reproduire exactement la simulation de référence.

## 9. Lancer la simulation

### 9.1 Se placer dans le répertoire de travail

```powershell
$WorkDir = Join-Path $env:USERPROFILE "projects\EU_Legume_Futures\SSM"
Set-Location -LiteralPath $WorkDir
```

Vérifier l'emplacement courant :

```powershell
Get-Location
```

Le chemin affiché doit se terminer par :

```text
projects\EU_Legume_Futures\SSM
```

### 9.2 Exécuter la commande

La version sur une seule ligne est la plus simple à copier :

```powershell
ssm run ".\SSM_allcrop_all_legumes_oct26_Chickpea.xlsm" --model SSM_allcrop_fababean_may2020 --table DailyO --set "Location!B11=52.5" --set "Location!D11=Muncheberg2021-2024.xlsx" --out ".\results\chickpea"
```

SSM crée automatiquement `results\chickpea`. Il n'est pas nécessaire de créer ce dossier à la main.

La même commande, présentée sur plusieurs lignes pour être plus lisible, est :

```powershell
ssm run ".\SSM_allcrop_all_legumes_oct26_Chickpea.xlsm" `
  --model SSM_allcrop_fababean_may2020 `
  --table DailyO `
  --set "Location!B11=52.5" `
  --set "Location!D11=Muncheberg2021-2024.xlsx" `
  --out ".\results\chickpea"
```

Dans PowerShell, l'accent grave `` ` `` placé à la fin des lignes signifie « la commande continue à la ligne suivante ». Il ne doit y avoir aucun espace après ce caractère. En cas de doute, utiliser la commande sur une seule ligne.

### 9.3 Ce qui se passe au premier lancement

Lors de la première exécution, SSM :

1. lit le classeur `.xlsm` sans exécuter son VBA ;
2. lit les classeurs du dossier `climate` ;
3. extrait une représentation de travail dans `%LOCALAPPDATA%\ssm\imports` ;
4. exécute le modèle SSM converti ;
5. écrit les résultats dans `results\chickpea`.

Les lancements suivants peuvent réutiliser le cache. Sa clé tient compte des chemins, tailles et dates de modification des fichiers. Une modification du classeur ou du climat entraîne donc normalement un nouvel import automatique.

## 10. Vérifier que la simulation a réussi

Une exécution réussie se termine sans message commençant par `error:` et renvoie le code de sortie `0`.

Juste après la commande, afficher le code de sortie :

```powershell
$LASTEXITCODE
```

Le résultat attendu est :

```text
0
```

Vérifier les principaux fichiers :

```powershell
$ResultDir = Join-Path $WorkDir "results\chickpea"
Test-Path -LiteralPath (Join-Path $ResultDir "daily.csv")
Test-Path -LiteralPath (Join-Path $ResultDir "summary.csv")
Test-Path -LiteralPath (Join-Path $ResultDir "run.json")
Get-ChildItem -LiteralPath $ResultDir
```

Les trois tests doivent afficher `True`.

Les fichiers principaux sont :

- `daily.csv` : sorties journalières de la feuille `DailyO`, notamment l'identifiant du scénario, l'année, le jour de l'année, le nombre de jours après semis, le rendement grain, la biomasse aérienne et le LAI ;
- `summary.csv` : valeurs de synthèse écrites par le modèle, avec la feuille, la cellule, le libellé et la valeur ;
- `run.json` : traçabilité de l'exécution, incluant le modèle, le classeur source, les paramètres remplacés et l'état final ;
- `manifest.json` et `sheets\` : copie complète du classeur simulé sous forme exploitable, sauf si l'option `--no-workbook` est ajoutée.

Afficher rapidement les premières lignes :

```powershell
Get-Content -LiteralPath (Join-Path $ResultDir "daily.csv") -TotalCount 6
Get-Content -LiteralPath (Join-Path $ResultDir "summary.csv") -TotalCount 10
Get-Content -LiteralPath (Join-Path $ResultDir "run.json") -TotalCount 40
```

Les fichiers CSV peuvent être ouverts avec Excel. Pour préserver les types et les séparateurs, il est préférable de les importer avec **Données > À partir d'un fichier texte/CSV** plutôt que de les modifier directement.

## 11. Conserver plusieurs exécutions

Une nouvelle exécution utilisant le même `--out` peut remplacer des fichiers de résultats portant le même nom. Pour conserver plusieurs essais, donner à chaque dossier un nom différent :

```powershell
ssm run ".\SSM_allcrop_all_legumes_oct26_Chickpea.xlsm" --model SSM_allcrop_fababean_may2020 --table DailyO --set "Location!B11=52.5" --set "Location!D11=Muncheberg2021-2024.xlsx" --out ".\results\chickpea_essai_02"
```

Il est conseillé de ne jamais modifier manuellement `run.json`, car il sert à documenter exactement les options de la simulation.

## 12. Dépannage

### 12.1 « ssm n'est pas reconnu »

Fermer PowerShell et le rouvrir, puis essayer :

```powershell
& "$env:LOCALAPPDATA\Programs\SSM\ssm.exe" --version
```

Si cette commande fonctionne, le programme est installé mais le `Path` de la fenêtre courante n'est pas encore actualisé. Reprendre l'étape 5.5.

### 12.2 `unknown option '--model'` ou absence de `--model` dans l'aide

L'exécutable est ancien. Il ne sait pas importer directement un `.xlsm`. Demander une nouvelle publication autonome compilée avec `SsmCli/ExcelImporter.vb`.

### 12.3 `an .xlsx/.xlsm input requires --model SLUG`

L'option `--model` manque. Utiliser exactement :

```text
--model SSM_allcrop_fababean_may2020
```

### 12.4 Le classeur ou le climat est introuvable

Vérifier :

```powershell
Test-Path -LiteralPath "$env:USERPROFILE\projects\EU_Legume_Futures\SSM\SSM_allcrop_all_legumes_oct26_Chickpea.xlsm"
Test-Path -LiteralPath "$env:USERPROFILE\projects\EU_Legume_Futures\SSM\climate\Muncheberg2021-2024.xlsx"
```

Vérifier également que Windows n'a pas ajouté une seconde extension cachée, telle que `.xlsx.xlsx`. Dans l'Explorateur, activer **Affichage > Afficher > Extensions de noms de fichiers**.

### 12.5 Erreur liée à une ancienne adresse Linux ou WSL

La cellule `Location!D11` du classeur source peut contenir un ancien chemin commençant par `/home/` ou `/mnt/`. La commande de ce guide le remplace temporairement par :

```text
Muncheberg2021-2024.xlsx
```

Ne pas supprimer l'option correspondante de la commande Windows.

### 12.6 Erreur d'exécution du modèle ou code de sortie `2`

Le code `2` correspond à une erreur d'exécution dans le modèle converti. Relancer une fois en mode diagnostic :

```powershell
$env:SSM_DEBUG = "1"
ssm run ".\SSM_allcrop_all_legumes_oct26_Chickpea.xlsm" --model SSM_allcrop_fababean_may2020 --table DailyO --set "Location!B11=52.5" --set "Location!D11=Muncheberg2021-2024.xlsx" --out ".\results\chickpea_debug"
Remove-Item Env:SSM_DEBUG
```

Conserver le message complet, ainsi que `run.json` s'il a été créé, puis les transmettre au responsable du modèle.

### 12.7 Vider un cache manifestement incohérent

Cette opération n'est normalement pas nécessaire. Fermer SSM et Excel, puis renommer le cache au lieu de le supprimer :

```powershell
$CacheDir = Join-Path $env:LOCALAPPDATA "ssm\imports"
if (Test-Path -LiteralPath $CacheDir) {
    $BackupCache = Join-Path $env:LOCALAPPDATA ("ssm\imports_backup_" + (Get-Date -Format "yyyyMMdd_HHmmss"))
    Move-Item -LiteralPath $CacheDir -Destination $BackupCache
    Write-Host "Ancien cache conservé dans : $BackupCache"
}
```

Relancer ensuite la simulation. SSM reconstruira son cache.

### 12.8 Le programme est bloqué par Windows

Ne pas désactiver Windows Defender. Vérifier l'origine et la somme SHA-256 du fichier, puis exécuter :

```powershell
Unblock-File -LiteralPath "$env:LOCALAPPDATA\Programs\SSM\ssm.exe"
```

Si le PC est administré par une organisation, demander au service informatique d'autoriser l'exécutable.

### 12.9 Le répertoire est synchronisé par OneDrive

Une synchronisation pendant la simulation peut verrouiller ou dupliquer des fichiers. Le chemin local recommandé sous `%USERPROFILE%\projects` évite ce problème. Si les données doivent ensuite être partagées par OneDrive, copier uniquement le dossier de résultats après la fin du calcul.

## 13. Mettre SSM à jour

Pour une version autonome, la mise à jour consiste à remplacer un seul fichier :

1. fermer toute simulation SSM ;
2. sauvegarder l'ancien `ssm.exe` en le renommant `ssm_previous.exe` ;
3. copier le nouveau `ssm.exe` dans `%LOCALAPPDATA%\Programs\SSM` ;
4. vérifier sa somme SHA-256 ;
5. exécuter `ssm --version` et `ssm --help` ;
6. relancer la simulation dans un nouveau dossier de résultats et comparer les sorties avant de supprimer l'ancienne version.

La mise à jour du programme ne nécessite pas de déplacer le classeur ni le dossier `climate`.

## 14. Désinstaller SSM

La désinstallation n'affecte pas les données du projet.

1. Retirer `%LOCALAPPDATA%\Programs\SSM` de la variable utilisateur `Path`, depuis **Paramètres système avancés > Variables d'environnement**, ou avec PowerShell :

```powershell
$SsmInstall = Join-Path $env:LOCALAPPDATA "Programs\SSM"
$CurrentUserPath = [Environment]::GetEnvironmentVariable("Path", "User")
$NewUserPath = (($CurrentUserPath -split ";" | Where-Object { $_ -and $_ -ne $SsmInstall }) -join ";")
[Environment]::SetEnvironmentVariable("Path", $NewUserPath, "User")
```

2. Supprimer manuellement, depuis l'Explorateur, le dossier `%LOCALAPPDATA%\Programs\SSM`.
3. Facultativement, supprimer le cache `%LOCALAPPDATA%\ssm\imports` après avoir vérifié qu'aucune donnée utile ne doit être conservée.

Ne pas supprimer `%USERPROFILE%\projects\EU_Legume_Futures\SSM` si les données et résultats doivent être conservés.

## Annexe A — Construire l'exécutable Windows à partir des sources

Cette partie s'adresse au responsable technique, pas à l'utilisateur final. Elle n'est nécessaire que si aucun exécutable autonome récent n'est disponible.

### A.1 Prérequis

Installer :

- Git for Windows depuis <https://git-scm.com/install/windows> ;
- le SDK .NET 9 pour Windows depuis <https://dotnet.microsoft.com/download/dotnet/9.0>.

Le projet cible actuellement `net9.0`. .NET 9 étant arrivé en fin de support, cette installation ne doit servir qu'à reconstruire la version actuelle. Une migration du projet vers une version .NET encore supportée devra être planifiée. L'utilisateur final n'a pas besoin de ce SDK lorsqu'il reçoit une publication autonome.

Après les installations, ouvrir une nouvelle fenêtre PowerShell et vérifier :

```powershell
git --version
dotnet --version
```

### A.2 Récupérer les sources

```powershell
$Projects = Join-Path $env:USERPROFILE "projects"
New-Item -ItemType Directory -Path $Projects -Force | Out-Null
Set-Location -LiteralPath $Projects
git clone https://github.com/cyrillemidingoyi/SSM.git
Set-Location -LiteralPath (Join-Path $Projects "SSM")
```

Si le dépôt existe déjà :

```powershell
Set-Location -LiteralPath (Join-Path $env:USERPROFILE "projects\SSM")
git pull --ff-only
```

Avant de compiler, vérifier impérativement la présence de l'importateur Excel :

```powershell
Test-Path -LiteralPath ".\SsmCli\ExcelImporter.vb"
Select-String -LiteralPath ".\SsmCli\Program.vb" -Pattern 'ExcelImporter.Import'
```

Le premier test doit afficher `True` et le second doit trouver une ligne. Si ce n'est pas le cas, arrêter : la branche distante ne contient pas encore toutes les modifications nécessaires à l'entrée `.xlsm`.

### A.3 Compiler directement vers le dossier d'installation

```powershell
$SsmInstall = Join-Path $env:LOCALAPPDATA "Programs\SSM"
New-Item -ItemType Directory -Path $SsmInstall -Force | Out-Null
dotnet publish ".\SsmCli\SsmCli.vbproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o $SsmInstall
```

Cette commande publie un exécutable Windows 64 bits autonome dans le dossier d'installation, conformément au mode « single-file self-contained » documenté par Microsoft : <https://learn.microsoft.com/dotnet/core/deploying/single-file/overview>.

La compilation .NET crée automatiquement des répertoires techniques `bin` et `obj` sous `SsmCli`. Ils servent uniquement à la compilation. Aucune simulation ni aucun résultat ne doit être créé dans le dépôt de la plateforme. Si l'exigence est de ne créer absolument aucun dossier supplémentaire dans les sources, utiliser la publication autonome déjà préparée décrite dans les sections 1 à 5.

### A.4 Vérifier la publication

```powershell
& "$env:LOCALAPPDATA\Programs\SSM\ssm.exe" --version
& "$env:LOCALAPPDATA\Programs\SSM\ssm.exe" --help
```

Vérifier que l'aide mentionne `--model`, puis effectuer la simulation de la section 9 dans le répertoire `EU_Legume_Futures\SSM`.

### A.5 Préparer le fichier destiné à un autre utilisateur

Calculer sa somme de contrôle :

```powershell
Get-FileHash -LiteralPath "$env:LOCALAPPDATA\Programs\SSM\ssm.exe" -Algorithm SHA256
```

Transmettre ensemble :

- `ssm.exe` ;
- la somme SHA-256 ;
- le présent guide ;
- le répertoire de travail `EU_Legume_Futures` contenant le classeur et `climate`.

## Annexe B — Contrôle rapide en cinq commandes

Pour un poste déjà installé, les commandes essentielles sont :

```powershell
ssm --version
$WorkDir = Join-Path $env:USERPROFILE "projects\EU_Legume_Futures\SSM"
Set-Location -LiteralPath $WorkDir
ssm run ".\SSM_allcrop_all_legumes_oct26_Chickpea.xlsm" --model SSM_allcrop_fababean_may2020 --table DailyO --set "Location!B11=52.5" --set "Location!D11=Muncheberg2021-2024.xlsx" --out ".\results\chickpea"
Get-Content -LiteralPath ".\results\chickpea\run.json" -TotalCount 40
```

Le résultat est correct si la simulation se termine sans erreur, si `$LASTEXITCODE` vaut `0`, et si `daily.csv`, `summary.csv` et `run.json` sont présents dans `results\chickpea`.
