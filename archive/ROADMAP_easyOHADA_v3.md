# easyOHADA — Feuille de route technique v2 → v3

> **Statut** : document de cadrage destiné à être lu par un agent de code (gemini.cli / Claude Code) et par un développeur humain.
> **Projet** : ABOUBAKAR YAROU Salim — mémoire Licence Pro SIL, ESTG — stage HF GROUP.
> **Base de départ** : `easyOHADA.py`, 2 008 lignes, monolithe Tkinter + openpyxl + pywin32.
> **Cible** : application desktop propre, testée, déclarative, auditable, packagée, évolutive vers le web.

---

## 0. Comment utiliser ce document

Ce fichier est le **contrat de travail** entre toi (Salim) et l'agent de code.

Règles pour l'agent :

1. **Ne jamais réécrire toute l'application d'un coup.** Traiter un lot (`LOT-x`) à la fois, dans l'ordre. Chaque lot a des critères d'acceptation ; ne pas passer au suivant tant qu'ils ne sont pas remplis.
2. **Chaque lot se termine par des tests qui passent.** Pas de test = lot non terminé.
3. **Cible Windows.** Chemins, commandes PowerShell, `pathlib.Path`, jamais de `/` codé en dur.
4. **Python 3.11+**, typage annoté partout (`from __future__ import annotations`), `ruff` + `mypy` propres.
5. **Aucune donnée réelle d'entreprise dans le dépôt Git.** Jeux de test anonymisés uniquement.
6. **Ne jamais dégrader la garantie centrale** : ne pas écrire dans une cellule contenant une formule (`HasFormula`), ne pas casser les macros VBA du fichier DGI.

---

## 1. Ce qui marche déjà et qu'il faut préserver

Le prototype v1 a trois acquis qu'il ne faut **pas** perdre lors du refactoring :

| Acquis | Où | Pourquoi c'est vital |
|---|---|---|
| Écriture via COM (`win32com.DispatchEx`) et non openpyxl | `run_import()` | openpyxl détruit les macros VBA et les formules du `.xlsm`. C'est le cœur de la thèse du mémoire. |
| Garde-fou `HasFormula` avant écriture | `ecrire_cellule()` | Empêche l'écrasement des totaux calculés par la DGI. |
| Moteur en cascade REF → libellé exact → fuzzy | `chercher_entry()` | Bon principe. À conserver, mais à **rétrograder au rang de secours** (cf. §3). |
| Sauvegarde horodatée avant écriture | `run_import()` | Filet de sécurité minimal. À renforcer en transaction (LOT-5). |

---

## 2. Diagnostic technique de la v1 — dette à résorber

Liste factuelle des défauts relevés à la lecture du code. Chacun est repris dans un lot.

### 2.1 Correctness (bugs réels)

| # | Défaut | Localisation | Impact |
|---|---|---|---|
| B1 | `last_row = ws.UsedRange.Rows.Count` — `Rows.Count` est un **nombre de lignes**, pas un **index de dernière ligne**. Si `UsedRange` ne démarre pas en ligne 1, les dernières lignes ne sont jamais parcourues. | `copier_feuille_generique`, `mapper_resultat`, `mapper_tft`, `mapper_bilan`, `verifier_notes_resultat` | Postes silencieusement non remplis. **Correctif** : `ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1`. |
| B2 | `mapper_toutes_notes(ohada, wb, log_fn)` est appelé **hors** du bloc `if faire_financier:` | `run_import()` | Les notes sont écrites même quand l'utilisateur a décoché « données financières ». |
| B3 | `except Exception: pass` dans `ecrire_cellule()` | `ecrire_cellule()` | Toute erreur COM est avalée. Une valeur peut ne jamais être écrite sans qu'aucun log ne le signale. **Perte de données silencieuse — c'est le défaut le plus grave du point de vue audit.** |
| B4 | Un montant réellement égal à `0` est traité comme « vide » et jamais écrit (`appliquer_signe` renvoie `None` si `v == 0`, `ecrire_cellule` refuse `0`) | `appliquer_signe()`, `ecrire_cellule()` | Un poste à zéro **déclaré** et un poste **non renseigné** deviennent indiscernables. Comptablement faux dans les tableaux de variation. |
| B5 | Dans `verifier_notes_resultat()`, l'`import` précède la docstring → la chaîne n'est plus une docstring mais une expression morte | `verifier_notes_resultat()` | Cosmétique, mais symptomatique. |
| B6 | `verifier_notes_resultat()` **écrit** dans les notes en devinant la colonne cible (balayage des colonnes 1→15, première cellule numérique non-formule rencontrée) | idem | Une fonction nommée « vérifier » qui modifie le document officiel sur une heuristique aveugle. **À scinder impérativement** : la vérification ne doit jamais écrire. |
| B7 | `xl.Quit()` sans libération explicite des références COM ; pas de `wb.Close()` sur le chemin d'erreur | `run_import()` finally | Processus `EXCEL.EXE` fantômes, fichier verrouillé au run suivant. |
| B8 | Tolérance de contrôle codée en dur (`< 2`) | `verifier_coherence()` | Doit être un paramètre (`TOLERANCE_FCFA`), justifiable devant un auditeur. |

### 2.2 Architecture

- **Monolithe de 2 008 lignes** mélangeant IHM Tkinter, règles métier, accès fichiers et contrôles.
- **Coordonnées magiques disséminées** : `LIGNE_BF_DGI = 17`, `if d_r == 17`, `range(11, ...)`, `NOTE34_MAP` (60 tuples d'index bruts), `checks` de `verifier_coherence` (lignes 39/52/40 en dur). Le professeur et ton propre §3.7.2 identifient ce point comme la limite principale.
- **`NOTES_CONFIG`** documenté comme un tuple de 14 champs mais consommé comme un tuple de 10 → piège de maintenance.
- **Accès COM cellule par cellule** : sur ~3 000 champs, c'est des dizaines de milliers d'allers-retours inter-processus. Lecture par bloc `Range.Value` (tuple 2D) = gain d'un ordre de grandeur.
- **Aucun test**, aucune mesure de F1-score alors que le mémoire annonce un taux > 95 %. Le chiffre n'est aujourd'hui **pas reproductible** : c'est le talon d'Achille en soutenance.
- **Aucun log persistant** (limite déjà reconnue en §3.7.2 du mémoire).

---

## 3. Découverte structurante : le mapping n'a pas à être écrit à la main

**C'est le point le plus important de ce document.**

Le fichier `DGI-Etats-Financiers-SN.xlsm` embarque **son propre référentiel de mapping**, dans quatre feuilles techniques que la v1 ignore complètement :

| Feuille | Contenu | Volume constaté |
|---|---|---|
| `tableaux` | `Code tableau · Titre · Type (Fixe/Variable) · Onglet · Première cellule · Dernière cellule` | **57 tableaux** |
| `champs fixes` | `Code tableau · Code ligne · Libellé ligne · Libellé colonne · Code champ · Position ligne · Position colonne · Cellule · Valeur` | **3 008 champs** |
| `champs variables` | `Code tableau · Libellé colonne · Code champ · Position colonne · Cellule` (colonnes des tableaux à lignes multiples) | **102 colonnes** |
| `Referentiels` | Nomenclatures fermées : formes juridiques, régimes fiscaux, codes activité, nationalités, natures de contrat… | — |

Extraits réels :

```
tableaux        : NO_ACTIF    | Bilan - Actif | Fixe | ACTIF | F11
                  NO_RESULTAT | Résultat      | Fixe | RESULTAT | I11
                  NO_FR1B     | Domiciliations bancaires | Variable | FICHE R1 | J52 | Q62

champs fixes    : NO_ACTIF | NO_ACTIF_AD | IMMOBILISATIONS INCORPORELLES | BRUT   | montant_1 | 1 | 1 | F11
                  NO_ACTIF | NO_ACTIF_AD | IMMOBILISATIONS INCORPORELLES | NET    | montant_3 | 1 | 3 | H11
                  NO_ACTIF | NO_ACTIF_AJ_1 | - dont Placement Net        | NET    | montant_3 | 7 | -2 | C17
```

### Conséquences directes

1. **Le code ligne DGI contient le REF SYSCOHADA.** `NO_ACTIF_AD` → REF `AD`. `NO_RESULTAT_TA` → REF `TA`. `NO_TFT_FA` → REF `FA`. La correspondance côté cible devient **déterministe par simple parsing du suffixe**, sans aucun fuzzy matching.
2. **L'adresse de la cellule est donnée par la DGI elle-même**, ainsi que la colonne sémantique (`BRUT` / `AMORT et DEPREC.` / `NET` / `NET (N-1)`). Plus aucune coordonnée à coder en dur.
3. **Si la DGI publie une nouvelle version du formulaire**, ces feuilles sont régénérées avec. L'application s'adapte **sans recompilation** — c'est exactement la « cartographie dynamique » annoncée en perspective §3.8 du mémoire, obtenue par ingénierie plutôt que par NLP.
4. Le fuzzy matching Ratcliff/Obershelp reste utile, mais **côté source uniquement** (libellés hétérogènes des logiciels comptables : Perfecto, Sage, Odoo…) et **en dernier recours**.

> **Nuance à porter en soutenance.** Ne présente pas cette découverte comme un aveu que le NLP était inutile, mais comme un **résultat de recherche** : l'analyse du domaine a révélé un référentiel exploitable qui rend l'appariement cible déterministe (précision 100 %, pas d'ambiguïté), ce qui permet de **concentrer l'intelligence sémantique là où elle est réellement nécessaire** — l'hétérogénéité des sources comptables et, à terme, la classification des charges déductibles/non déductibles pour l'IS. C'est un argument plus fort, pas plus faible.

---

## 4. Architecture cible

### 4.1 Arborescence

```
easyohada/
├── .gitignore                 # venv, *.log, data/, *.xlsm, profils.json
├── pyproject.toml             # deps, ruff, mypy, pytest
├── README.md
├── ROADMAP_easyOHADA_v3.md    # ce fichier
├── main.py                    # point d'entrée : composition root uniquement
│
├── src/easyohada/
│   ├── domain/                # ── Cœur métier. AUCUN import externe. Pur Python. ──
│   │   ├── models.py          # PosteComptable, LigneLiasse, ResultatMapping, Anomalie
│   │   ├── signes.py          # règles de signe SYSCOHADA (ex-SIGNES_RESULTAT/TFT)
│   │   ├── controles.py       # 30+ points de contrôle (§5) — fonctions pures
│   │   └── exceptions.py
│   │
│   ├── application/           # ── Cas d'usage. Orchestre le domaine. ──
│   │   ├── importer_liasse.py     # use case principal
│   │   ├── verifier_conformite.py # rapport de contrôle, ne modifie rien
│   │   └── ports.py               # Protocols : SourceReader, TargetWriter, Logger
│   │
│   ├── infrastructure/        # ── Adaptateurs techniques. ──
│   │   ├── ohada_reader.py        # openpyxl → dict de PosteComptable
│   │   ├── dgi_schema.py          # ★ lit tableaux/champs fixes/champs variables
│   │   ├── excel_com_writer.py    # pywin32, transactionnel, écriture par blocs
│   │   ├── xlsx_writer.py         # fallback openpyxl (mode dégradé, sans macros)
│   │   ├── profils_repo.py        # persistance profils (chiffrée)
│   │   └── logging_setup.py       # logs JSON horodatés
│   │
│   ├── matching/              # ── Moteur d'appariement. ──
│   │   ├── resolver.py            # cascade : code REF → alias → exact → fuzzy
│   │   ├── aliases.py             # charge mappings/alias_sources.json
│   │   └── metrics.py             # precision / recall / F1 sur jeu annoté
│   │
│   └── ui/                    # ── IHM. Aucune règle métier. ──
│       ├── app.py             # Tkinter (v2) — remplaçable par FastAPI (v3)
│       └── widgets/
│
├── mappings/                  # ── Configuration déclarative, versionnée ──
│   ├── dgi_sn_2024.json       # cache du schéma extrait du .xlsm
│   ├── alias_sources.json     # libellés Perfecto/Sage → REF SYSCOHADA
│   └── controles.yaml         # points de contrôle paramétrables
│
├── tests/
│   ├── fixtures/              # classeurs anonymisés minimaux
│   ├── unit/
│   ├── integration/
│   └── test_f1_score.py       # ★ reproduit le chiffre du mémoire
│
└── docs/
    ├── ARCHITECTURE.md
    └── CONTROLES.md
```

### 4.2 Règle de dépendance (à faire respecter par l'agent)

```
ui ──▶ application ──▶ domain
              │
infrastructure ┘   (implémente les Protocols de application/ports.py)
```

`domain/` n'importe **ni** `openpyxl`, **ni** `win32com`, **ni** `tkinter`. Test de non-régression architectural :

```python
# tests/unit/test_architecture.py
def test_domain_est_pur():
    for f in Path("src/easyohada/domain").rglob("*.py"):
        src = f.read_text(encoding="utf-8")
        for interdit in ("openpyxl", "win32com", "tkinter", "pandas"):
            assert interdit not in src, f"{f} importe {interdit}"
```

---

## 5. Moteur de conformité — les points de contrôle

Aujourd'hui : 4 contrôles codés en dur. Cible : un **catalogue déclaratif** de contrôles, chacun avec un identifiant, une sévérité (`BLOQUANT` / `ALERTE` / `INFO`), une formule et un message d'explication.

### 5.1 Contrôles arithmétiques intra-liasse

| ID | Contrôle | Sévérité |
|---|---|---|
| ARI-01 | Total Actif net = Total Passif (BZ = BX ou équivalent) | BLOQUANT |
| ARI-02 | Actif : Brut − Amort./Déprec. = Net, ligne à ligne | BLOQUANT |
| ARI-03 | Résultat net du compte de résultat = Résultat net du bilan (XI) | BLOQUANT |
| ARI-04 | Résultat net = Résultat AO + Résultat HAO − Participations − Impôts | BLOQUANT |
| ARI-05 | Marge commerciale, VA, EBE, RE : recalcul depuis les postes élémentaires | BLOQUANT |
| ARI-06 | TFT : ZH (variation de trésorerie) = Trésorerie nette N − Trésorerie nette N−1 | BLOQUANT |
| ARI-07 | TFT : Trésorerie nette au 31/12 (ZH+ZA) = Trésorerie actif − Trésorerie passif du bilan | BLOQUANT |
| ARI-08 | CAFG (Note 34) = EBE + produits encaissables − charges décaissables | ALERTE |
| ARI-09 | Fonds de roulement − BFR = Trésorerie nette | ALERTE |
| ARI-10 | Somme des sous-totaux = total, sur chaque note à structure additive | BLOQUANT |

### 5.2 Contrôles de cohérence inter-états (notes ↔ états de synthèse)

| ID | Contrôle | Sévérité |
|---|---|---|
| COH-01 | Note 3A (immobilisations brutes) : total = Actif brut immobilisé | BLOQUANT |
| COH-02 | Note 3C (amortissements) : total = colonne Amort./Déprec. de l'actif | BLOQUANT |
| COH-03 | Note 6 (stocks) : total = poste Stocks du bilan | BLOQUANT |
| COH-04 | Note 7 (clients) : total = poste Clients du bilan | BLOQUANT |
| COH-05 | Note 16 (dettes fournisseurs / fiscales / sociales) : totaux = postes passif | BLOQUANT |
| COH-06 | Note 21 à 27 : totaux = postes correspondants du compte de résultat, **via le numéro de note lu en colonne H de la feuille RESULTAT** | BLOQUANT |
| COH-07 | Note 27A/27B (charges de personnel / effectifs) : masse salariale cohérente avec le poste 66 | ALERTE |
| COH-08 | Note 14/15 (capitaux propres) : capitaux propres N−1 + résultat N − distributions = capitaux propres N | BLOQUANT |
| COH-09 | Note 28 (provisions) : provisions N−1 + dotations − reprises = provisions N | BLOQUANT |
| COH-10 | Colonne N−1 de la liasse = colonne N de la liasse de l'exercice précédent (si profil disponible) | ALERTE |

> **Note sur COH-06** : la v1 exploite déjà la colonne H de la feuille RESULTAT (numéro de note). C'est une bonne intuition — mais elle doit servir à **contrôler**, pas à écrire (cf. B6).

### 5.3 Contrôles de recevabilité DGI

Issus de la **Circulaire n°0478/MEF/DC/SGM/DGI/DCFR** (Nicolas YENOUSSI) fournie en annexe. Ces contrôles sont ce qui provoque le rejet effectif d'un dépôt sur eBilan — les intégrer donne à l'outil sa valeur métier réelle.

| ID | Contrôle | Sévérité |
|---|---|---|
| REC-01 | Choix du référentiel : SN obligatoire si CA ≥ 60 M FCFA (négoce), 40 M (artisanat), 30 M (services). SMT seulement en dessous. | BLOQUANT |
| REC-02 | Liasse SN complète : page de garde + fiches R1, R2, R3, R4 + **39 notes annexes en 49 tableaux** | BLOQUANT |
| REC-03 | Page de garde et fiches R1–R4 : tous les champs requis renseignés (centre des impôts gestionnaire, période d'imposition, dénomination, identité des actionnaires, activité, ventilation du CA par branche, RIB, adresse du dirigeant, nom du comptable/expert-comptable/responsable CGA) | BLOQUANT |
| REC-04 | IFU présent et au bon format ; attestation d'immatriculation IFU jointe | BLOQUANT |
| REC-05 | Visa/attestation de présentation : membre OECCA-Bénin **ou** CGA **ou** attestation CNSS si comptable salarié. Facultatif si CA ≤ 50 M FCFA. | ALERTE |
| REC-06 | Dates : début/fin d'exercice cohérentes, durée en mois cohérente, exercice précédent clos renseigné, date limite de dépôt = 30 avril | ALERTE |
| REC-07 | Codes issus des nomenclatures fermées (forme juridique, régime fiscal, code activité, nationalité) : valeur présente dans la feuille `Referentiels` | BLOQUANT |
| REC-08 | Ventilation du CA par branche : somme des % = 100 %, somme des CA par branche = CA total | BLOQUANT |
| REC-09 | Canal de dépôt : eBilan pour grandes entreprises et moyennes entreprises de l'Alibori/Borgou/Atlantique/Littoral ; papier en 5 exemplaires sinon | INFO |
| REC-10 | Aucune cellule obligatoire laissée vide sur les tableaux de type `Fixe` du schéma DGI | BLOQUANT |

### 5.4 Contrôles de traitement (qualité du mapping)

| ID | Contrôle | Sévérité |
|---|---|---|
| MAP-01 | Tout poste source non apparié est listé nommément dans le rapport | ALERTE |
| MAP-02 | Toute cellule cible `Fixe` non alimentée est listée | ALERTE |
| MAP-03 | Tout appariement obtenu par fuzzy avec score < 0,85 est signalé pour validation humaine | ALERTE |
| MAP-04 | Aucune cellule à formule n'a été écrasée (assertion post-traitement) | BLOQUANT |
| MAP-05 | Aucune écriture COM n'a échoué silencieusement (compteur `writes_tentées == writes_confirmées`) | BLOQUANT |

### 5.5 Format du catalogue

```yaml
# mappings/controles.yaml
- id: ARI-01
  libelle: "Équilibre du bilan"
  severite: BLOQUANT
  categorie: arithmetique
  expression: "abs(actif.BZ - passif.BZ) <= tolerance"
  message_echec: >
    Le bilan n'est pas équilibré : Actif = {actif.BZ:,.0f}, Passif = {passif.BZ:,.0f},
    écart = {ecart:,.0f} FCFA. Vérifier le report du résultat net au passif (poste XI).
  reference: "SYSCOHADA révisé, art. 29 AUDCIF"

- id: REC-01
  libelle: "Adéquation du référentiel au chiffre d'affaires"
  severite: BLOQUANT
  categorie: recevabilite
  reference: "Circulaire 0478/MEF/DC/SGM/DGI/DCFR, §I-A"
```

**Contribution académique** : ce catalogue, adossé à la circulaire et validé par tes contacts experts-comptables, est une **production originale** valorisable dans le mémoire (annexe + section « apports »). Fais-le relire par M. OKPEIFA et par tes amis comptables, et **trace les sources** de chaque contrôle (article de l'AUDCIF, §  de la circulaire, ou « retour d'expérience praticien »).

---

## 6. Lots de travail

### LOT-0 — Socle (½ journée)

- `pyproject.toml`, venv, `ruff`, `mypy`, `pytest`, `pre-commit`.
- `git init`, `.gitignore` strict (**aucun `.xlsm`, aucun `.xlsx` réel, aucun `profils.json` versionné**).
- Squelette de dossiers du §4.1 avec `__init__.py`.
- `logging_setup.py` : logs JSON, rotation, un fichier par exécution (`logs/easyohada_YYYYMMDD_HHMMSS.jsonl`).

**Acceptation** : `ruff check .` et `mypy src/` sortent sans erreur sur le squelette ; un log est bien écrit sur disque.

---

### LOT-1 — Extraction du schéma DGI ★ priorité maximale

Créer `infrastructure/dgi_schema.py`.

```python
@dataclass(frozen=True)
class ChampDGI:
    code_tableau: str        # "NO_ACTIF"
    code_ligne: str          # "NO_ACTIF_AD"
    ref_syscohada: str | None  # "AD"  (suffixe après le dernier '_', si alphanumérique court)
    libelle_ligne: str
    libelle_colonne: str     # "BRUT" | "NET" | "NET (N-1)" | ...
    code_champ: str          # "montant_1"
    onglet: str
    cellule: str             # "F11"

@dataclass(frozen=True)
class TableauDGI:
    code: str
    titre: str
    type_: Literal["Fixe", "Variable"]
    onglet: str
    premiere_cellule: str
    derniere_cellule: str | None
    champs: tuple[ChampDGI, ...]

class SchemaDGI:
    @classmethod
    def depuis_classeur(cls, path: Path) -> SchemaDGI: ...
    def to_json(self, path: Path) -> None: ...
    @classmethod
    def depuis_json(cls, path: Path) -> SchemaDGI: ...
    def par_ref(self, ref: str, colonne: str) -> ChampDGI | None: ...
    def cellules_a_formule(self) -> set[tuple[str, str]]: ...  # (onglet, cellule)
```

Points d'attention :
- Lecture en `read_only=True, data_only=True` via openpyxl (pas besoin de COM ici).
- Repérer dynamiquement la **ligne d'en-tête** (`Code tableau | Code ligne | ...`) plutôt que de coder `min_row=29`.
- Le suffixe REF n'est fiable que si `code_ligne.startswith(code_tableau + "_")` et que le reste fait 1 à 4 caractères alphanumériques ; les variantes (`NO_ACTIF_AJ_1` = « dont Placement Net ») doivent être marquées `ref_syscohada=None` et traitées comme champs annexes.
- Persister en JSON versionné (`mappings/dgi_sn_2024.json`) avec un **hash SHA-256 du classeur source** pour détecter un changement de version DGI.

**Acceptation** : `SchemaDGI.depuis_classeur()` extrait ≥ 3 000 champs et 57 tableaux ; un test vérifie que `par_ref("AD", "NET")` renvoie bien `ACTIF!H11` ; le JSON produit est rechargeable à l'identique.

---

### LOT-2 — Lecture de la source OHADA découplée

`infrastructure/ohada_reader.py` : produire une liste de `PosteComptable(ref, libelle, colonnes: dict[str, float | None], feuille, ligne)`.

- Détection **automatique** de la ligne d'en-tête et des colonnes (REF / LIBELLE / SIGNE / BRUT / AMORT / NET N / NET N−1) par reconnaissance des en-têtes, au lieu des index en dur (`o_row_debut=11`, `col=4`…).
- Le fichier `OHADAr_HF_2025.xlsx` (57 feuilles) sert de fixture de référence, **anonymisé** (montants remplacés par des valeurs synthétiques équilibrées).
- Conserver `normaliser()` en le durcissant : suppression des accents (`unicodedata.normalize("NFKD")`), ponctuation, articles, espaces insécables.

**Acceptation** : le reader relit correctement BILAN, RESULTAT, TFT et les 40+ notes sans aucune constante de ligne/colonne codée en dur pour ces trois feuilles principales.

---

### LOT-3 — Moteur d'appariement en cascade v2

`matching/resolver.py`. Ordre strict, chaque niveau journalisé avec son score :

| Niveau | Méthode | Confiance |
|---|---|---|
| 1 | **REF SYSCOHADA source == REF extrait du code ligne DGI** | 1.00 |
| 2 | Alias explicite (`mappings/alias_sources.json`) | 0.99 |
| 3 | Libellé normalisé identique | 0.95 |
| 4 | Fuzzy Ratcliff/Obershelp ≥ 0,85 | score |
| 5 | Fuzzy 0,72 ≤ score < 0,85 → **proposé, non appliqué**, soumis à validation humaine | score |
| 6 | Aucun → listé dans le rapport | 0 |

Chaque `ResultatMapping` porte : `source`, `cible`, `methode`, `score`, `valeur_brute`, `valeur_ecrite`, `regle_signe_appliquee`. C'est cet objet qui alimente à la fois l'écriture, le log d'audit et le calcul de F1.

`mappings/alias_sources.json` — format ouvert, éditable sans toucher au code :

```json
{
  "version": "1.0",
  "aliases": {
    "AD": ["immobilisations incorporelles", "immo incorp", "immobilisations incorporelles nettes"],
    "TA": ["ventes de marchandises", "vente marchandises", "ca marchandises"]
  }
}
```

**Acceptation** : sur la fixture HF GROUP, ≥ 95 % des postes du bilan/résultat/TFT sont appariés au **niveau 1** (REF exact), et 0 poste au niveau 4-5 sur ces trois états.

---

### LOT-4 — Écriture COM sécurisée et transactionnelle

`infrastructure/excel_com_writer.py`.

1. **Contexte manager** garantissant la fermeture d'Excel :
```python
with ExcelCOMSession(visible=False) as xl, xl.open(path_dgi) as wb:
    ...
```
Le `__exit__` fait `wb.Close(SaveChanges=False)` puis `xl.Quit()` puis `del`/`gc.collect()` puis `CoUninitialize()`, y compris sur exception. Vérifier l'absence de `EXCEL.EXE` résiduel.

2. **Transaction** (répond à la limite §3.7.2 du mémoire) :
   - Travailler sur une **copie temporaire** (`%TEMP%\easyohada_<uuid>.xlsm`), jamais sur l'original.
   - À la fin : contrôles §5 → si aucun BLOQUANT, `SaveAs` vers la destination (commit). Sinon, suppression de la copie (rollback) et rapport d'anomalies.
   - Journal `.jsonl` de chaque écriture (onglet, cellule, ancienne valeur, nouvelle valeur, horodatage, méthode d'appariement) — c'est la **piste d'audit immuable** promise.

3. **Correction de B1** : `derniere_ligne = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1`.

4. **Correction de B3** : `ecrire_cellule` ne masque plus les exceptions. Elle renvoie un `EcritureResultat` et lève/collecte les échecs. Compteur `tentées == confirmées` vérifié en fin de traitement (MAP-05).

5. **Correction de B4** : distinguer `None` (non renseigné → ne rien écrire) de `0.0` (zéro déclaré → écrire 0 si le champ DGI l'attend). Ajouter un paramètre `ecrire_zeros: bool` par tableau dans le schéma.

6. **Performance** : pré-charger en un appel les formules et valeurs de chaque onglet
```python
formules = ws.UsedRange.Formula   # tuple 2D, un seul aller-retour COM
```
puis écrire par blocs contigus quand c'est possible. Objectif : < 20 s pour une liasse complète.

7. **Fallback openpyxl** (`xlsx_writer.py`) pour tests CI/Linux, en mode dégradé explicitement signalé (macros perdues → sortie de test uniquement, jamais de dépôt).

**Acceptation** : 3 tests d'intégration — (a) aucune formule écrasée, (b) rollback effectif sur BLOQUANT simulé, (c) aucun processus Excel résiduel après 10 exécutions consécutives.

---

### LOT-5 — Moteur de contrôles

`domain/controles.py` + `mappings/controles.yaml` + `application/verifier_conformite.py`.

- Fonctions **pures** : `(liasse: dict[str, float]) -> list[Anomalie]`. Aucune écriture.
- **Supprimer la logique d'écriture de `verifier_notes_resultat()`** (B6) : elle devient un contrôle COH-06 en lecture seule.
- Rapport de conformité exportable en **PDF et HTML**, structuré : synthèse (n bloquants / n alertes), détail par catégorie, liste des postes non appariés, liste des appariements à faible confiance.
- Implémenter d'abord les 10 contrôles ARI (les plus faciles à tester), puis COH, puis REC.

**Acceptation** : jeu de fixtures « liasse volontairement déséquilibrée » → chaque contrôle bloquant se déclenche et un seul.

---

### LOT-6 — Tests, métriques et reproductibilité du F1-score

C'est le lot qui **sécurise ta soutenance**.

```
tests/
├── fixtures/
│   ├── ohada_minimal.xlsx        # 3 feuilles, 30 postes, équilibré
│   ├── ohada_complet_anonyme.xlsx
│   ├── dgi_sn_vierge.xlsm
│   └── verite_terrain.json       # {poste_source: cellule_cible_attendue}
├── unit/         # signes, normalisation, contrôles, parsing schéma
├── integration/  # pipeline complet sur fixtures
└── test_f1_score.py
```

`matching/metrics.py` calcule, contre `verite_terrain.json` :
- **Précision** = appariements corrects / appariements produits
- **Rappel** = appariements corrects / appariements attendus
- **F1** = moyenne harmonique
- ventilation **par niveau de cascade** (le résultat intéressant : le niveau 1 doit être à 1,00)

`pytest --cov` ≥ 70 % sur `domain/` et `matching/`.

**Acceptation** : `pytest tests/test_f1_score.py -v` imprime un tableau de métriques reproductible, à citer tel quel dans le chapitre 3 du mémoire. Le rapport devient une **figure** du mémoire, pas une affirmation.

---

### LOT-7 — Sécurité et confidentialité

Le professeur demande explicitement ce point (« Sécurité et Confidentialité », chapitres 4-5). Trois volets distincts qu'il ne faut pas confondre.

#### 7.1 Confidentialité des données traitées

- **Chiffrement au repos des profils** : `profils.json` contient IFU, RCCM, RIB, identité des dirigeants — données personnelles et financières sensibles. Chiffrer via `cryptography.fernet`, clé dérivée d'un mot de passe utilisateur (`PBKDF2HMAC`, ≥ 200 000 itérations, sel aléatoire stocké à côté).
- **Aucune télémétrie, aucun appel réseau** dans la version desktop. À écrire noir sur blanc dans le README et le mémoire : argument commercial fort auprès des cabinets.
- **Purge des fichiers temporaires** : suppression sécurisée de `%TEMP%\easyohada_*` en sortie, y compris sur crash (`atexit` + nettoyage au démarrage).
- **Logs** : ne jamais journaliser un RIB, un numéro de compte bancaire ou un identifiant complet. Masquer (`BJ66 **** **** 1234`).
- **Rétention** : purge automatique des logs > 90 jours, paramétrable.
- **Anonymisation** des jeux de test — procédure documentée dans `docs/`, à mentionner dans le mémoire (éthique de la recherche : données réelles de HF GROUP utilisées avec autorisation, publiées anonymisées).

#### 7.2 Intégrité du traitement

- Hash SHA-256 du fichier DGI vierge en entrée, consigné dans le log ; alerte si le hash ne correspond à aucune version connue → « fichier DGI non reconnu, mapping possiblement obsolète ».
- Hash du fichier produit, consigné également : permet de prouver a posteriori qu'un fichier déposé est bien celui généré et contrôlé.
- Log d'audit en append-only ; option de signature HMAC de chaque ligne avec une clé d'installation, pour détecter une altération du journal.

#### 7.3 Protection contre la copie — cadrage honnête

> **À comprendre avant de coder quoi que ce soit** : aucune protection côté client n'est incassable. Un binaire Python, même compilé avec Nuitka ou PyArmor, s'exécute sur une machine que l'attaquant contrôle entièrement ; un adversaire déterminé et compétent finira toujours par contourner. **L'objectif réaliste n'est pas l'inviolabilité, c'est de rendre le contournement plus coûteux que l'achat d'une licence**, et de garder une trace en cas de litige. Ne promets pas autre chose dans ton mémoire — un jury technique le relèvera, et la formulation lucide est plus valorisante.

Défense en profondeur, par ordre de rapport efficacité/effort :

1. **Licence signée cryptographiquement** (le plus efficace) : fichier de licence contenant `{client, machine_id, date_expiration, modules}` signé Ed25519. L'application embarque uniquement la **clé publique** et vérifie la signature. Sans la clé privée, impossible de forger une licence valide — même en lisant tout le code source.
2. **Liaison machine** : `machine_id` = hash de (numéro de série carte mère + UUID système), obtenu via WMI. Empêche la copie simple du dossier d'un poste à l'autre.
3. **Activation en ligne optionnelle** (v3) : première activation contre un serveur, avec compteur de postes. À rendre **facultative** — beaucoup de cabinets travaillent hors ligne.
4. **Compilation Nuitka** (`--onefile --windows-console-mode=disable`) : élève la barre par rapport à un `.py` lisible. Éviter PyInstaller seul (extraction triviale). Ne pas surestimer : c'est un ralentisseur, pas un verrou.
5. **Vérifications redondantes et non centralisées** : ne pas avoir un unique `if not licence_valide(): sys.exit()` — un seul patch le neutralise. Disséminer plusieurs vérifications à des moments variés, dont certaines à effet différé (dégradation silencieuse plutôt que crash immédiat).
6. **Watermarking** : identifiant de licence inscrit discrètement dans les métadonnées des fichiers produits → traçabilité de la source d'une copie diffusée.
7. **Ce qui compte le plus, en réalité** : les mises à jour. Le fichier DGI et la réglementation changent ; une copie piratée devient obsolète en une saison fiscale. Fais du **flux de mises à jour du schéma et du catalogue de contrôles** ta vraie valeur récurrente. C'est la protection la plus solide et la plus honnête.

**Acceptation** : licence Ed25519 fonctionnelle, tests de validation/expiration/mauvaise machine, chiffrement des profils opérationnel, aucun secret en clair dans le dépôt (vérifié par `gitleaks` en pre-commit).

---

### LOT-8 — IHM v2 et boucle humain-dans-la-boucle

Le professeur insiste sur l'approche *human-in-the-loop*. À implémenter concrètement :

- Onglet **« Contrôles »** : tableau des anomalies, triable par sévérité, avec navigation vers la cellule concernée.
- Onglet **« Arbitrages »** : liste des appariements de niveau 4-5 (fuzzy < 0,85) et des postes non appariés, avec pour chacun un menu déroulant des cibles candidates. **La validation de l'utilisateur enrichit `alias_sources.json`** → l'outil apprend des corrections, sans machine learning. C'est de l'apprentissage par renforcement au sens pragmatique, et c'est défendable en soutenance.
- Séparation stricte : l'IHM appelle `application/`, ne contient aucune règle.
- Barre de progression réelle (basée sur le nombre de champs du schéma), pas indéterminée.
- Bouton « Ouvrir le rapport de conformité » (PDF/HTML).

**Acceptation** : une correction d'arbitrage effectuée dans l'IHM est persistée et réutilisée automatiquement à l'exécution suivante — démontrable en 30 secondes devant le jury.

---

### LOT-9 — Packaging et distribution

- `nuitka --standalone --onefile --enable-plugin=tk-inter --windows-icon-from-ico=...`
- Installeur **Inno Setup** : raccourci, désinstallation, dossier `%APPDATA%\easyOHADA\` pour logs et profils.
- Numérotation sémantique + `CHANGELOG.md`.
- Mécanisme de mise à jour du seul `mappings/` (fichiers JSON/YAML signés) sans réinstaller l'application.
- Guide utilisateur PDF, 10 pages, captures d'écran.

---

### LOT-10 — Ouverture v3 (post-mémoire)

Aligné sur ton §3.8 et sur le cadrage du professeur :

- **API FastAPI** encapsulant `application/` (le découpage du LOT-0 rend cette étape quasi gratuite).
- **Multi-acteurs** : Collaborateur / Superviseur DAF / Auditeur, avec rôles et piste d'audit centralisée.
- **Génération XML e-impôts** directe, sans passer par la macro VBA (le schéma des feuilles `Export XML` et `export` du classeur DGI documente déjà le format attendu — à explorer, c'est probablement une seconde découverte du même type que le §3).
- **Module IS** (c'est ici, et seulement ici, que le NLP a une vraie valeur ajoutée) : classification des libellés du Grand-Livre en charges déductibles / non déductibles pour automatiser réintégrations et déductions. Jeu de données à constituer avec M. OKPEIFA. Approche : TF-IDF + régression logistique en baseline (interprétable, rapide, défendable), embeddings `sentence-transformers` multilingue en comparaison.
- **Import FEC / balance** comme source alternative, et module de contrôle balance ↔ états financiers (soldes classes 6 et 7 ↔ résultat net).

---

## 7. Backlog priorisé

| Priorité | Lot | Effort | Gain |
|---|---|---|---|
| P0 | LOT-1 (schéma DGI) | 2 j | **Élimine le mapping en dur — l'objectif n°1** |
| P0 | LOT-4 corrections B1/B3/B4/B7 | 1 j | Corrige des pertes de données silencieuses |
| P0 | LOT-6 (tests + F1) | 3 j | Rend les chiffres du mémoire reproductibles |
| P1 | LOT-5 (contrôles) | 4 j | Valeur métier réelle : moins de rejets DGI |
| P1 | LOT-0 + LOT-2 + LOT-3 (clean archi) | 4 j | Maintenabilité, exigence du professeur |
| P1 | LOT-4 transaction/rollback | 2 j | Répond à une limite explicite du mémoire |
| P2 | LOT-7 (sécurité) | 3 j | Exigence du professeur + prérequis commercial |
| P2 | LOT-8 (IHM + arbitrages) | 3 j | Argument de démonstration en soutenance |
| P3 | LOT-9, LOT-10 | — | Après le mémoire |

---

## 8. Prompts prêts à l'emploi pour gemini.cli

Un thread par lot. Ne jamais demander plusieurs lots à la fois.

**LOT-1**
```
Contexte : lis ROADMAP_easyOHADA_v3.md, sections 3 et 6/LOT-1.
Tâche : implémente src/easyohada/infrastructure/dgi_schema.py.
Contraintes : openpyxl read_only, aucune constante de ligne/colonne en dur
(détecte les en-têtes), dataclasses frozen, typage complet, Windows/pathlib.
Livrables : le module + tests/unit/test_dgi_schema.py couvrant :
 (1) extraction >= 3000 champs et 57 tableaux
 (2) par_ref("AD","NET") == ("ACTIF","H11")
 (3) NO_ACTIF_AJ_1 a ref_syscohada is None
 (4) aller-retour to_json/depuis_json idempotent
N'écris aucun autre fichier. Montre-moi le code avant de l'exécuter.
```

**LOT-4 (correction des bugs)**
```
Contexte : ROADMAP_easyOHADA_v3.md, section 2.1 (B1, B3, B4, B7) et 6/LOT-4.
Tâche : écris excel_com_writer.py corrigeant ces quatre bugs, avec un context
manager ExcelCOMSession garantissant la libération COM même sur exception,
et le mode transactionnel copie temporaire → commit/rollback.
Écris d'abord les tests, puis l'implémentation (TDD).
```

**LOT-5 (contrôles)**
```
Contexte : ROADMAP_easyOHADA_v3.md, section 5.
Tâche : implémente les 10 contrôles ARI-01..ARI-10 comme fonctions pures dans
domain/controles.py, pilotées par mappings/controles.yaml. Aucune écriture,
aucun import externe dans domain/. Crée une fixture "liasse déséquilibrée"
et vérifie que chaque contrôle se déclenche isolément.
```

**Instructions système du projet** (à mettre dans les settings gemini.cli / Claude Projects) :
```
Tu es ingénieur logiciel senior Python et consultant SYSCOHADA révisé /
fiscalité béninoise (DGI). Projet : easyOHADA v3.
Règles : Clean Architecture stricte (domain pur, sans dépendance externe) ;
cible Windows ; typage complet ; TDD ; jamais plus d'un module par thread ;
configuration déclarative (JSON/YAML) plutôt que constantes en dur ;
ne jamais écrire dans une cellule Excel contenant une formule ;
ne jamais inclure de données d'entreprise réelles dans le code ou les tests.
Si une instruction de ma part contredit ces règles, signale-le avant de coder.
```

---

## 9. Impact sur le mémoire

Trois sections à retoucher, sans réécrire le document :

1. **§3.7.2 (limites)** — les limites que tu listes (coordonnées fixes, absence de rollback, absence de log persistant) deviennent des **problèmes résolus** dès les LOT-1/4/5. Reformule au passé : « la version initiale présentait… ; la version 2 y répond par… ». Un mémoire qui documente une itération d'amélioration vaut mieux qu'un mémoire qui documente un prototype figé.
2. **§3.8 (perspectives)** — la « cartographie dynamique par NLP » est atteinte par une voie différente (référentiel embarqué). Documente ce **résultat d'analyse du domaine** ; c'est une contribution, pas un renoncement. Redirige le NLP vers le module IS, ce qui rejoint exactement la note de cadrage du professeur.
3. **Chapitre 3, résultats** — remplace « taux > 95 % » par un tableau de métriques Precision/Recall/F1 ventilé par niveau de cascade, issu de `test_f1_score.py`. C'est ce que le professeur demande explicitement (« Métriques d'évaluation ») et c'est le point le plus attaquable en l'état actuel.

Ajoute une section **« Conformité et contrôle interne »** adossée à la circulaire 0478 : c'est un ancrage réglementaire local que peu de mémoires en informatique possèdent, et qui justifie la valeur métier de l'outil.

---

## 10. Ce qu'il faut faire valider par tes contacts comptables

Prépare-leur ces questions précises plutôt qu'une demande générale :

1. Le catalogue §5.1 à §5.3 est-il complet ? Quels contrôles manquent parmi ceux qui provoquent effectivement un **rejet eBilan** ?
2. Quels sont les **messages d'erreur réels** renvoyés par la plateforme e-impôts lors d'un rejet ? (Les reproduire à l'identique dans le rapport de conformité rendrait l'outil immédiatement actionnable.)
3. Quels postes font le plus souvent l'objet d'un **arbitrage manuel** en cabinet ? Ce sont les candidats prioritaires pour `alias_sources.json`.
4. Note 8A : la v1 la laisse volontairement vide « pour conformité DGI ». Cette règle est-elle documentée quelque part, ou est-ce un contournement empirique ? À tracer.
5. Le traitement des **zéros déclarés vs cases vides** (bug B4) : dans quels tableaux la DGI exige-t-elle un `0` explicite ?
