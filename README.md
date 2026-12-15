# easyOHADA

Application de bureau Windows destinée à préparer une liasse fiscale DGI du
Bénin à partir d'états financiers OHADA au format Excel.

Ce document décrit le fonctionnement observé dans le code du dépôt. Il sert à
la fois de guide de prise en main et de base technique pour présenter le projet
dans un mémoire. Les fonctionnalités opérationnelles, les modules encore
isolés et les limites connues sont distingués afin de ne pas confondre
l'architecture actuelle avec l'architecture cible.

## Sommaire

- [Objectif et périmètre](#objectif-et-périmètre)
- [État actuel du projet](#état-actuel-du-projet)
- [Prérequis](#prérequis)
- [Installation et lancement depuis les sources](#installation-et-lancement-depuis-les-sources)
- [Utilisation de l'application](#utilisation-de-lapplication)
- [Architecture](#architecture)
- [Déroulement d'un import](#déroulement-dun-import)
- [Correspondance des données et règles de traitement](#correspondance-des-données-et-règles-de-traitement)
- [Schéma du classeur DGI](#schéma-du-classeur-dgi)
- [Contrôles](#contrôles)
- [Données locales et confidentialité](#données-locales-et-confidentialité)
- [Tests](#tests)
- [Packaging Windows](#packaging-windows)
- [Limites et travaux restant à valider](#limites-et-travaux-restant-à-valider)
- [Structure du dépôt](#structure-du-dépôt)
- [Éléments réutilisables pour un mémoire](#éléments-réutilisables-pour-un-mémoire)

## Objectif et périmètre

easyOHADA automatise une partie de la préparation d'une déclaration financière
normalisée :

1. lire un classeur contenant les états financiers OHADA d'une entreprise ;
2. rapprocher ses lignes comptables avec celles du modèle DGI ;
3. renseigner les cellules correspondantes du classeur DGI ;
4. enregistrer le résultat dans un nouveau classeur macro-compatible.

Le périmètre visé est le modèle DGI du Bénin, notamment les tableaux BILAN,
RESULTAT, TFT et plusieurs notes annexes. L'outil assiste la saisie et produit
un fichier Excel à vérifier. Il ne remplace ni le jugement du comptable, ni
l'examen du classeur, ni la procédure officielle de transmission DGI.

L'application est un programme de bureau local. Le flux principal ne repose
pas sur un serveur applicatif ou une base de données distante : il lit et écrit
des fichiers sur le poste de travail et pilote Microsoft Excel.

## État actuel du projet

### Application active

Le point d'entrée de l'application réellement reliée au moteur est
[`easyOHADA.py`](easyOHADA.py). Il contient :

- l'interface graphique Tkinter ;
- la gestion des profils et de l'historique ;
- la lecture des classeurs sources ;
- les fonctions de correspondance et de remplissage ;
- la fonction principale `run_import()` qui pilote Excel via COM.

### Interface Flet

[`easyohada_flet.py`](easyohada_flet.py) est un prototype d'interface conservé
dans le dépôt. Sa génération est simulée : elle n'appelle pas
`easyOHADA.run_import()`, et son rapport de vérification utilise des données de
démonstration. Ce fichier ne constitue donc pas l'interface active du produit.

### Architecture modulaire en transition

Des responsabilités ont été extraites progressivement dans `src/easyohada/`,
mais le moteur et l'interface restent largement regroupés dans
`easyOHADA.py`. Le projet n'est pas encore une architecture entièrement
découpée en couches indépendantes. Les modules sous `src/` sont des composants
réutilisables et testables, pas la preuve que tout le flux utilisateur les
utilise déjà.

## Prérequis

Pour lancer l'application depuis les sources :

- Windows 10 ou 11 ;
- Python 3.11 ou version ultérieure ;
- Microsoft Excel installé : l'écriture du modèle `.xlsm` est réalisée par
  automatisation COM ;
- les dépendances Python déclarées dans [`pyproject.toml`](pyproject.toml).

La lecture des classeurs utilise `openpyxl`. `pywin32` fournit l'accès COM à
Excel. Tkinter est l'interface native Python utilisée par l'application
active.

## Installation et lancement depuis les sources

Depuis PowerShell, à la racine du dépôt :

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -e ".[dev]"
python easyOHADA.py
```

Le jeu d'options `.[dev]` installe également les outils de développement
déclarés dans le projet, dont `pytest`, `ruff`, `mypy` et Nuitka. Pour le seul
usage courant, les dépendances d'exécution principales sont `openpyxl` et
`pywin32`.

Si l'activation de l'environnement virtuel est restreinte par la stratégie
PowerShell du poste, il est possible d'appeler directement son interpréteur :

```powershell
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\python.exe easyOHADA.py
```

Le lancement attendu ouvre la fenêtre « easyOHADA — DGI Bénin ». Le point
d'entrée direct recommandé est `python easyOHADA.py` ; le script
[`pyproject.toml`](pyproject.toml) déclare également une commande Poetry, mais
le dépôt ne définit pas la fonction `main` correspondante dans
`easyOHADA.py`. Le lancement direct évite cette ambiguïté.

### Lancer l'interface Streamlit modulaire

L'interface Streamlit est un parcours expérimental séparé de l'application
Tkinter historique. Depuis la racine du dépôt, ses dépendances et son jeu
synthétique peuvent être préparés puis lancés ainsi :

```powershell
python -m pip install -r requirements.txt
python scripts/generate_demo_data.py
python -m streamlit run src/easyohada/web/app.py
```

Le même point d'entrée est configuré pour Streamlit Community Cloud. Le jeu
préchargé est généré uniquement à partir de valeurs fictives ; il ne lit pas
de classeur client.

## Utilisation de l'application

### 1. Préparer les classeurs

- **Source OHADA** : classeur Excel contenant les états financiers de
  l'entreprise, en général `.xlsx` (le sélecteur accepte aussi `.xlsm`).
- **Modèle DGI vierge** : modèle officiel en `.xlsm`, avec ses feuilles,
  formules et macros.
- **Fichier de sortie** : nouveau chemin `.xlsm` dans lequel enregistrer la
  liasse complétée.

Utiliser un modèle DGI correspondant à la version couverte par le schéma fourni
dans `mappings/`. Conserver une copie du modèle original et vérifier le fichier
produit avant tout dépôt.

### 2. Sélectionner les fichiers

Dans l'onglet **Fichiers**, sélectionner le classeur OHADA, le classeur DGI
vierge et le chemin de sortie. Le fichier modèle n'est pas enregistré à la
place de lui-même : le moteur utilise `SaveAs` vers le chemin de sortie.

### 3. Renseigner l'entreprise et l'exercice

Dans l'onglet **Entreprise**, saisir les renseignements et les dates
d'exercice. Les dates attendues sont indiquées au format `JJ/MM/AAAA`.
L'interface permet de créer, charger, modifier et supprimer des profils
d'entreprise.

L'IFU est une donnée critique : si elle est absente, l'interface demande une
confirmation avant de poursuivre. Les autres champs sont écrits lorsqu'ils
sont fournis.

### 4. Générer la liasse

Dans l'onglet **Lancer**, cliquer sur **Générer ma liasse fiscale**. La
sauvegarde de sécurité, le remplissage des informations d'entreprise et le
traitement financier sont activés par l'interface.

Le traitement s'exécute dans un thread séparé de l'interface. Une progression
générale accompagne les étapes suivantes :

1. informations d'entreprise ;
2. données financières ;
3. vérifications ;
4. sauvegarde du fichier de sortie.

Quand l'option de sauvegarde est active, une copie de sécurité du modèle est
créée sous un nom se terminant par `_BACKUP.xlsm`. L'interface affiche ensuite
ussite ou l'erreur rapportée par le moteur.

### 5. Consulter l'historique

L'onglet **Historique** présente les imports enregistrés localement. Un
historique conserve au plus 200 entrées, la plus récente en premier.

## Architecture

### Vue d'ensemble

```text
Utilisateur
    │
    ▼
easyOHADA.py — interface Tkinter et orchestration
    │
    ├── openpyxl : lecture du classeur OHADA
    ├── mappings/dgi_bj_2024.json : schéma DGI lu comme JSON
    ├── src/easyohada/infrastructure : lecture OHADA et modèle du schéma
    ├── src/easyohada/domain : contrôles métier purs, appelables séparément
    └── pywin32 / COM ──► Microsoft Excel : écriture du modèle DGI
                               │
                               ▼
                      Classeur de sortie .xlsm
```

Il n'y a pas de serveur web ni de base SQL dans le chemin principal. Les
profils et l'historique sont stockés sous forme de fichiers JSON sur le poste.

### Modules principaux

| Fichier ou dossier | Responsabilité actuelle |
|---|---|
| [`easyOHADA.py`](easyOHADA.py) | Point d'entrée Tkinter, données de formulaires, profils, historique, orchestration, mappers et interaction COM avec Excel. |
| [`easyohada_flet.py`](easyohada_flet.py) | Prototype Flet non raccordé au moteur ; interface et résultats de démonstration. |
| [`src/easyohada/infrastructure/ohada_reader.py`](src/easyohada/infrastructure/ohada_reader.py) | Transforme des lignes brutes en objets `PosteComptable`, détecte certains en-têtes et construit des index. |
| [`src/easyohada/infrastructure/dgi_schema.py`](src/easyohada/infrastructure/dgi_schema.py) | Charge, représente et interroge le schéma des tableaux et cellules du modèle DGI. |
| [`src/easyohada/domain/controles.py`](src/easyohada/domain/controles.py) | Fonctions de contrôle métier pures et structures de résultats traçables. Plusieurs contrôles ne sont pas encore intégrés à l'import utilisateur. |
| [`mappings/dgi_bj_2024.json`](mappings/dgi_bj_2024.json) | Schéma DGI sérialisé utilisé par le moteur, notamment pour retrouver des coordonnées et borner le parcours de notes. |
| [`tests/unit/`](tests/unit/) | Tests des fonctions de lecture, d'appariement, du schéma, des contrôles et des corrections de bugs. |
| [`tests/integration/test_e2e_perfecto.py`](tests/integration/test_e2e_perfecto.py) | Test d'import réel utilisant Excel via COM et les classeurs d'exemple. |

### Modèle du domaine et infrastructure

`PosteComptable` décrit un poste extrait d'une feuille : nom de la feuille,
ligne source, référence, libellé brut et normalisé, signe et valeurs (par
exemple `N` et `N1`). Cette forme typée permet de tester la lecture et des
contrôles sans démarrer Excel.

`ChampDGI`, `TableauDGI` et `SchemaDGI` représentent les champs du modèle DGI.
Un champ conserve notamment les coordonnées déclarées et résolues, utiles
lorsque le classeur renvoie vers une autre cellule par formule.

La séparation reste partielle : les fonctions de `easyOHADA.py` délèguent
certaines opérations au package `src/`, mais les mappers Excel et l'interface
Tkinter demeurent dans le même module historique.

## Déroulement d'un import

La fonction centrale est `run_import()` dans `easyOHADA.py`.

1. **Vérification des dépendances** : l'import nécessite `pywin32` et
   `openpyxl`.
2. **Sauvegarde optionnelle du modèle** : l'interface active cette option.
3. **Lecture de la source** : `lire_ohada()` charge les feuilles et leurs
   valeurs calculées avec `openpyxl` en mode lecture seule.
4. **Démarrage d'Excel** : une instance isolée est créée avec
   `DispatchEx`. Le classeur `.xlsm` est ouvert via COM ; l'application tente
   de désactiver l'exécution des macros à l'ouverture.
5. **Remplissage des informations** : `remplir_infos_entreprise()` renseigne
   notamment GARDE, Export XML et FICHE R1, R2 et R3.
6. **Remplissage financier** : les mappers traitent BILAN, RESULTAT, TFT,
   NOTE 34, NOTE 2 et les notes présentes dans `NOTES_CONFIG`.
7. **Vérifications existantes** : `verifier_coherence()` et
   `verifier_notes_resultat()` sont appelées. Elles écrivent des messages de
   diagnostic ; les exceptions de ces vérifications sont traitées comme
   non bloquantes.
8. **Enregistrement** : le classeur est sauvegardé avec `SaveAs` et le format
   Excel macro-compatible (`FileFormat=52`).
9. **Nettoyage** : le classeur et l'instance Excel sont fermés, les références
   COM libérées, puis COM est désinitialisé.
10. **Historique** : l'interface enregistre le résultat de l'opération.

Une erreur lors de `SaveAs` fait retourner un résultat d'échec. Certaines
erreurs individuelles d'écriture ou des lignes sans correspondance sont
journalisées sans nécessairement interrompre l'import. Un message global de
succès ne garantit donc pas que chaque cellule attendue a été renseignée :
il faut examiner les diagnostics et contrôler le classeur produit.

## Correspondance des données et règles de traitement

### Lecture et détection de la structure OHADA

`lire_ohada()` transforme le classeur source en dictionnaire :

```text
nom de feuille -> lignes -> cellules
```

Dans le lecteur modulaire `ohada_reader.py`, `detecter_en_tete()` inspecte au
plus les 20 premières lignes d'une feuille et recherche des mots-clés tels
que `REF`, `CODE`, `LIBELLE`, `NET`, `EXERCICE` ou `MONTANT`. Il en déduit
les colonnes de référence, de libellé, d'exercice courant et éventuellement
d'exercice précédent. Une feuille de note sans colonne de référence peut
également être lue.

Les principales feuilles du moteur actif utilisent toutefois aussi des
indices de colonnes et des lignes de départ définis dans le code. L'auto-
détection améliore l'adaptation à certains exports ; elle ne rend pas tous les
formats OHADA automatiquement compatibles.

### Règle d'appariement

Pour relier une ligne du modèle DGI à une ligne OHADA, `chercher_entry()`
applique une cascade :

1. référence SYSCOHADA exacte ;
2. libellé normalisé exact ;
3. similarité floue de libellé (`SequenceMatcher`) avec un seuil par défaut
   de `0.72`.

La normalisation met les libellés en minuscules et réduit les espaces et
caractères de séparation. En mode fuzzy, le score est conservé dans le journal
d'appariement lorsqu'il est demandé.

Une ligne sans correspondance est comptabilisée dans les diagnostics du
mapper. Le traitement ne lève pas systématiquement une erreur bloquante pour
chaque ligne manquante.

### Signes, valeurs vides et formules

- Les montants RESULTAT peuvent utiliser une colonne de signe dédiée dans la
  source OHADA ; ce signe est pris en compte par le mapper.
- Le TFT et certaines notes utilisent des règles de signe liées à leurs
  références ou aux indicateurs du modèle DGI. Les règles ne sont pas
  interchangeables entre feuilles.
- `None`, les chaînes vides et plusieurs marqueurs textuels tels que
  `néant`/`placeholder` ne sont pas écrits.
- Les mappers ignorent également les zéros numériques : `appliquer_signe()`
  convertit un zéro en `None`, et l'écriture standard ignore une valeur
  numérique nulle. Une correction humaine explicite peut toutefois écrire un
  zéro dans le `.xlsm`, sans changer ce comportement pour les mappers.
- `ecrire_cellule()` vérifie `HasFormula` avant d'écrire : les formules
  existantes du modèle ne doivent pas être remplacées par une valeur.
- Les écritures dans le classeur DGI passent par Excel COM et non par
  `openpyxl`, afin de préserver les macros VBA du fichier `.xlsm`.

## Schéma du classeur DGI

`dgi_schema.py` sait lire la structure d'un classeur de configuration DGI
contenant les feuilles `tableaux`, `champs fixes` et `champs variables`. Il
charge le classeur deux fois :

- `data_only=True` pour lire les coordonnées calculées ;
- `data_only=False` pour examiner les formules et résoudre les alias simples
  de cellules.

Le schéma peut être sérialisé en JSON et rechargé avec
`SchemaDGI.to_json()` et `SchemaDGI.depuis_json()`. Le fichier fourni dans le
dépôt, `mappings/dgi_bj_2024.json`, évite de relire le classeur de structure
à chaque import. Il conserve les coordonnées déclarées et les coordonnées
réelles après résolution d'alias.

Le moteur s'appuie sur le schéma pour retrouver des coordonnées et déterminer
la dernière ligne de certaines feuilles de notes, ce qui évite de parcourir
une plage Excel gonflée par un `UsedRange` incohérent. Les mappers principaux
BILAN, RESULTAT et TFT conservent aussi des conventions et indices de cellules
spécifiques au modèle ; le mapping n'est donc pas entièrement piloté par le
JSON.

## Contrôles

Il faut distinguer deux ensembles de contrôles.

### Contrôles appelés pendant l'import actuel

- `verifier_coherence()` compare des totaux du modèle et de la source, puis
  vérifie notamment l'équilibre Actif/Passif.
- `verifier_notes_resultat()` examine le lien entre le compte de résultat et
  les notes référencées ; selon les cas, elle peut renseigner une cellule de
  note vide.

Ces fonctions produisent des diagnostics de journal. Dans `run_import()`, les
erreurs de ces vérifications sont signalées comme non bloquantes.

### Contrôles modulaires du parcours Streamlit expérimental

`src/easyohada/domain/controles.py` contient des fonctions testées isolément
pour :

- l'équilibre du bilan ;
- la cohérence du résultat net entre RESULTAT et BILAN ;
- la variation et la position de trésorerie ;
- la concordance entre une note et la ligne qui la référence ;
- les cases de la FICHE R4 ;
- plusieurs critères de recevabilité DGI (feuilles requises, dates, codes de
  nomenclature, ventilation d'activité et remplissage de tableaux fixes).

Les résultats sont représentés par `ResultatControle`, avec statut,
sévérité, écart, tolérance, message et références des sources. Malgré les
libellés `BLOQUANT`, `ALERTE` et `INFO`, les docstrings précisent que ces
contrôles sont des fonctions de calcul et que leurs niveaux de sévérité ne
sont pas, à eux seuls, un mécanisme d'arrêt.

Le pipeline modulaire `generer_liasse()` appelle les contrôles intégrés au
parcours Streamlit, lancé avec :

```powershell
.\.venv\Scripts\python.exe -m streamlit run src\easyohada\web\app.py
```

Dans cette interface, le tableau principal présente uniquement les contrôles
vérifiables (`Conforme` et `Écart`). L'arbitrage humain porte sur les écarts ;
les contrôles non vérifiables et le détail technique des rapprochements sont
relégués dans **Piste d'audit technique**. Le pack JSON d'audit conserve
l'ensemble des contrôles et le journal complet des rapprochements.

L'enregistrement des arbitrages régénère le `.xlsm` depuis le modèle DGI
original, applique les corrections via `OoxmlPatchWriter` et met à jour le
journal d'arbitrage et son empreinte SHA-256. La validation hiérarchique
régénère une dernière fois le fichier avec le statut de validation final ;
seul ce fichier et son empreinte recalculée sont proposés au téléchargement.

Cette intégration modulaire reste distincte de l'interface Tkinter historique
et du rapport de démonstration de la version Flet.

## Données locales et confidentialité

Les profils et l'historique sont stockés dans :

```text
%APPDATA%\easyOHADA\
    profils.json
    historique.json
```

Sur Windows, `%APPDATA%` correspond au profil itinérant de l'utilisateur.
Les données sont donc conservées localement sous forme de fichiers JSON
lisibles ; elles ne sont pas chiffrées par le code de l'application. Le
programme prévoit aussi une migration ponctuelle depuis d'anciens fichiers
JSON placés dans le dossier utilisateur, sans supprimer les originaux.

Les classeurs choisis et le fichier final restent à l'emplacement sélectionné
par l'utilisateur. Protéger l'accès au poste et aux sauvegardes contenant des
données comptables ou d'identification.

Le classeur préchargé de démonstration
[`samples/demo_ohada_2025.xlsx`](samples/demo_ohada_2025.xlsx) est généré par
[`scripts/generate_demo_data.py`](scripts/generate_demo_data.py). Il utilise
la raison sociale fictive `SOCIETE DEMO BTP SARL`, l'IFU fictif
`0000000000000`, le référentiel SYSCOHADA révisé et des montants synthétiques
dont les totaux Actif/Passif sont équilibrés pour N et N-1. Le script contrôle
ces propriétés après génération.
Dans `samples/`, seuls ce fichier et le modèle DGI vierge sont autorisés au
suivi Git ; les autres classeurs sont ignorés par `.gitignore`.

## Tests

Les tests sont répartis selon les composants :

- `tests/unit/test_ohada_reader.py` : lecture, objets comptables et
  détection d'en-têtes ;
- `tests/unit/test_dgi_schema.py` : extraction, indexation et sérialisation
  du schéma ;
- `tests/unit/test_journal_appariement.py` et
  `tests/unit/test_note_vs_ligne_referente.py` : cascade de correspondance
  et contrôles liés aux notes ;
- `tests/unit/test_controles.py`, `test_fiche_r4.py` et
  `test_recevabilite.py` : contrôles métier purs ;
- `tests/unit/test_bugs_lot4.py` : régressions et cycle de vie Excel COM
  simulé ;
- `tests/unit/test_sprint2_adaptabilite.py` : exemples synthétiques de
  structures Perfecto, Sage et notes ;
- `tests/unit/test_demo_data.py` : génération, identité fictive, équilibre
  des deux exercices et lecture du jeu synthétique ;
- `tests/integration/test_e2e_perfecto.py` : parcours Excel COM nécessitant
  Windows et Microsoft Excel, à partir du jeu synthétique.

Lancer les tests unitaires :

```powershell
python -m pytest -q tests/unit
```

Lancer aussi l'intégration, sur un poste Windows où Excel est installé :

```powershell
python -m pytest -q tests
```

Le test E2E pilote réellement Excel ; il n'est pas équivalent aux tests
unitaires qui simulent les objets COM. Les tests de détection Sage valident des
exemples synthétiques, pas un import E2E complet d'un export Sage réel.

## Packaging Windows

Le projet contient des scripts pour Nuitka et une configuration PyInstaller.
Le guide de build est dans [`BUILD_README.md`](BUILD_README.md), et les
instructions d'installation sont dans [`INSTALL.txt`](INSTALL.txt).

Le build Nuitka est lancé avec :

```powershell
python build_nuitka.py
```

La sortie prévue est `dist/easyOHADA/easyOHADA.exe` avec les fichiers
nécessaires dans le dossier de distribution. Le build demande un compilateur
C compatible avec Nuitka. Le script `build_nuitka.py` supprime les dossiers
`build` et `dist` existants avant de reconstruire : sauvegarder toute sortie
utile avant de le lancer.

L'alternative PyInstaller est décrite par `easyOHADA.spec` :

```powershell
pyinstaller easyOHADA.spec
```

### État de la distribution

Le build d'un exécutable et son lancement ne garantissent pas qu'il sera
accepté sur tous les postes. Le journal de production du dépôt rapporte que
les exécutables non signés ont été bloqués par Windows Defender Application
Control (Device Guard) sur la machine de développement, avec Nuitka comme avec
PyInstaller. La signature de code et un nouveau test sur un poste autorisé
restent à traiter avant une distribution professionnelle.

Les essais consignés ne permettent pas non plus de considérer le test
bout-en-bout du binaire distribué comme validé dans les conditions actuelles
de sécurité de cette machine. Pour le développement et les tests, privilégier
le lancement depuis les sources.

## Limites et travaux restant à valider

1. **Dépendance à Windows et à Excel** : l'écriture `.xlsm` utilise COM ; le
   flux principal ne fonctionne pas de façon équivalente sur un poste sans
   Microsoft Excel.
2. **Compatibilité OHADA à prouver plus largement** : la détection
   d'en-têtes est testée sur des exemples Perfecto/Sage, mais le dépôt ne
   démontre pas à lui seul un import complet sur plusieurs versions réelles
   de Sage et de Perfecto.
3. **Couplage au modèle** : plusieurs colonnes, lignes et règles sont
   spécifiques aux feuilles du template DGI. Une nouvelle version du modèle
   doit être confrontée au schéma et aux mappers.
4. **Écarts non bloquants** : une ligne non appariée ou une erreur d'écriture
   individuelle peut être journalisée sans annuler l'ensemble du processus.
   Une revue de la sortie reste nécessaire.
5. **Contrôles métier** : le module `controles.py` est une base testée, mais
   ses contrôles ne sont pas encore raccordés au parcours Tkinter ni présentés
   à l'utilisateur.
6. **Signe des montants** : le plan de production signale un cas réel de signe
   TFT/NOTE 34 qui n'a pas été isolé ni corrigé. Les règles actuelles sont
   conservées pour ne pas appliquer une correction générale non prouvée.
7. **Zéro et cellule vide** : le code ignore les montants numériques égaux à
   zéro pour protéger certaines formules et certains ratios. Cette convention
   est à valider selon les exigences fonctionnelles et les classeurs utilisés.
8. **Notes et rubriques hors mapping** : toutes les feuilles du classeur ne
   sont pas alimentées automatiquement. Certaines sont des feuilles de
   référence, des formules, des rubriques narratives ou des tableaux qui
   restent hors périmètre.
9. **Packaging et signature** : les tests consignés montrent un blocage de
   sécurité sur les exécutables non signés ; le build ne constitue donc pas
   encore un déploiement prêt pour tous les environnements.
10. **Documentation de projet parfois historique** : `PLAN_PRODUCTION.md`
    contient des états datés et des décisions qui peuvent précéder le code.
    Pour ce README, les comportements décrits ont été confrontés au code
    actuel ; les divergences utiles sont signalées plutôt que présentées
    comme des faits opérationnels.

## Structure du dépôt

```text
.
├── easyOHADA.py                  # application Tkinter et moteur d'import actif
├── easyohada_flet.py             # prototype Flet, génération simulée
├── pyproject.toml                # métadonnées et dépendances Python
├── requirements.txt              # dépendances de l'interface Streamlit
├── .streamlit/config.toml        # thème et configuration Cloud
├── .github/workflows/ci.yml      # tests unitaires sur push et pull request
├── scripts/generate_demo_data.py # générateur déterministe du jeu synthétique
├── mappings/
│   └── dgi_bj_2024.json          # schéma du modèle DGI
├── src/easyohada/
│   ├── domain/
│   │   └── controles.py          # fonctions de contrôles métier
│   └── infrastructure/
│       ├── dgi_schema.py         # représentation/chargement du schéma DGI
│       └── ohada_reader.py       # lecture et structuration des postes OHADA
├── tests/
│   ├── unit/                     # tests unitaires
│   ├── integration/              # test réel pilotant Excel
│   └── fixtures/                 # fixtures de tests
├── samples/                      # jeu synthétique et modèle DGI vierge
├── build_nuitka.py               # build Nuitka
├── easyOHADA.spec                # configuration PyInstaller
├── BUILD_README.md               # guide de build
├── INSTALL.txt                   # instructions d'installation
└── PLAN_PRODUCTION.md             # journal de décisions et de limites
```

Les artefacts `build/`, `dist/` et les classeurs d'exemple ne sont pas des
modules d'exécution Python ; ils servent respectivement aux builds et aux
tests/démonstrations.

## Éléments réutilisables pour un mémoire

### Formulation courte du projet

> easyOHADA est une application de bureau Python pour Windows qui automatise
> le transfert de données comptables d'états financiers OHADA vers le modèle
> Excel macro-compatible de la déclaration financière DGI du Bénin. Elle
> combine lecture de classeurs, rapprochement de références et de libellés,
> écriture par automatisation d'Excel et contrôles de cohérence. L'objectif
> est de réduire les ressaisies, tout en laissant la vérification finale au
> professionnel comptable.

### Axes de présentation possibles

- **Problème traité** : ressaisie manuelle entre logiciels comptables et
  formulaire fiscal normalisé, avec risques d'omission ou d'erreur.
- **Approche** : automatisation locale, schéma DGI externalisé en JSON et
  cascade d'appariement déterministe puis floue.
- **Contrainte technique majeure** : préserver les formules et macros du
  classeur officiel, d'où l'utilisation de COM Excel pour l'écriture plutôt
  que `openpyxl`.
- **Évolution architecturale** : extraction progressive du lecteur OHADA et
  des contrôles vers `src/easyohada/`, tout en maintenant un moteur
  historique monolithique.
- **Évaluation** : tests unitaires des composants, exemples de formats et
  test E2E avec Excel ; distinguer explicitement les preuves synthétiques
  des essais sur classeurs réels.
- **Limites** : dépendance à Excel/Windows, sensibilité à la version du
  template, contrôles modulaires pas encore intégrés et packaging soumis aux
  politiques de signature Windows.

Avant de présenter des résultats chiffrés dans un mémoire, préciser le jeu de
données utilisé, le modèle DGI exact, les critères de réussite, les lignes
non appariées et les vérifications manuelles réalisées. Les fichiers
d'exemple du dépôt ne suffisent pas à démontrer une compatibilité universelle
avec tous les logiciels ou exports OHADA.
