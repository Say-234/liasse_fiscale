"""
=============================================================================
easyOHADA — Application desktop pour l'automatisation de la liasse fiscale DGI
==============================================================================
 Version        : 1.0.0
 Auteur         : ABOUBAKAR YAROU Salim
 Date           : Mai 2026
 Licence        : Usage professionnel (cabinet comptable, entreprises)
 Description    :
   Remplit automatiquement le support normalisé DGI (fichier .xlsm) à partir
   des états financiers OHADA (.xlsx) générés par un logiciel comptable.

   Moteur de correspondance sémantique en cascade :
       REF exact → libellé normalisé exact → fuzzy matching (Ratcliff/Obershelp)

   Gère les signes comptables (+, -, -/+, inv, as_is) et préserve les formules
   Excel (HasFormula). Interface graphique Tkinter avec gestion multi‑profils.

 Prérequis :
   - Windows (10 ou 11) avec Microsoft Excel 2016 ou ultérieur
   - Python 3.11+ et les bibliothèques : pywin32, openpyxl
   - Installation : pip install pywin32 openpyxl

 Fichier de sortie : .xlsm (macro‑activé) prêt à générer le XML DGI.
=============================================================================
"""

import sys, os, shutil, json, re, threading, hashlib
import datetime as dt
from pathlib import Path
from difflib import SequenceMatcher, get_close_matches

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

try:
    import win32com.client
    import pythoncom
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    from openpyxl import load_workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ─────────────────────────────────────────────────────────────────────────────
# UTILITAIRES
# ─────────────────────────────────────────────────────────────────────────────

def col_num(lettre: str) -> int:
    lettre = lettre.upper().strip()
    n = 0
    for c in lettre:
        n = n * 26 + (ord(c) - ord('A') + 1)
    return n

def normaliser(texte) -> str:
    if texte is None:
        return ""
    s = str(texte).lower().strip()
    for ch in ['\n', '\r', '\xa0', '\t']:
        s = s.replace(ch, ' ')
    while '  ' in s:
        s = s.replace('  ', ' ')
    return s.strip()

def lire_signe_libelle_dgi(libelle: str) -> str:
    """
    Détecte le signe attendu depuis le libellé DGI.
    '- Frais financiers'  → '-'
    '+ Revenus financiers' → '+'
    'RESULTAT NET'        → ''  (neutre)
    """
    if not libelle:
        return ''
    s = str(libelle).strip()
    if s.startswith('- ') or s.startswith('-  '):
        return '-'
    if s.startswith('+ ') or s.startswith('+  '):
        return '+'
    return ''

def appliquer_signe(valeur, signe_ohada: str, signe_dgi_col: str, signe_dgi_lbl: str):
    """
    Calcule la valeur finale à écrire dans le DGI.

    CORRECTIF du 2026-08-25/26 (trois temps successifs, chacun invalidé
    puis affiné par une vérification indépendante — cf. PLAN_PRODUCTION.md
    pour le détail complet et ne pas répéter cette histoire sans la lire) :

    1er temps : '+'/'-' ne coerçaient plus jamais nulle part, sous
    prétexte que le signe DGI n'est qu'indicatif (notes (1)/(2) du
    template DGI officiel, feuille RESULTAT). Invalidé pour RESULTAT :
    sa source OHADA stocke les montants TOUJOURS non signés (magnitude),
    le signe réel vivant dans une colonne dédiée séparée — lue par
    mapper_resultat() dans `entry['signe']` et transmise ici via
    `signe_ohada`, mais jamais utilisée jusque-là. Résultat Net gonflé
    x75 sur données réelles (détecté en vérifiant la cascade RESULTAT
    ligne à ligne contre le total indépendant déjà calculé par NOTE 34
    source).

    2e temps : "jamais coercer" limité à TFT (RESULTAT corrigé via
    `signe_ohada`, NOTE 34 revenue à l'origine). Invalidé à son tour pour
    TFT, sur la seule base d'avoir vérifié FD/FE (déjà non coercées
    d'origine, via 'inv'/'as_is') et extrapolé au reste de la table sans
    vérifier chaque ligne. Preuve indépendante contraire (NOTE 34 source,
    ligne "CONTRÔLE TRESORERIE NETTE", calculée depuis Trésorerie-Actif/
    Trésorerie-Passif hors de tout code TFT) : correspond exactement au
    ZH d'origine (coercitif), pas au ZH "jamais coercé". Cause : au moins
    FG/FM/FQ stockent aussi un montant non signé dans la source TFT, sans
    colonne signe dédiée pour le signer (contrairement à RESULTAT) — seul
    le signe DGI (`SIGNES_TFT`) permet de les signer correctement, et
    l'auteur d'origine l'avait déjà bien fait à l'exception near FD/FE.

    3e temps (retenu) : distinction par STRUCTURE DE STOCKAGE réellement
    vérifiée ligne par ligne, pas supposée par nature comptable :
    - RESULTAT : montant non signé + colonne signe dédiée → `signe_ohada`
      fait autorité (vérifié deux fois : résultat identique au total
      indépendant NOTE 34 source).
    - TFT : comportement d'ORIGINE restauré intégralement (coercition via
      `SIGNES_TFT`, `'inv'`/`'as_is'` déjà correctement isolés pour
      FD/FE) — vérifié correct via NOTE 34 source. Le bug réel signalé
      par Salim sur données d'un autre client reste RÉEL mais NON résolu
      ici : aucune preuve dans ce fichier ne permet de l'isoler sans
      risquer de casser les lignes qui, elles, ont besoin de la
      coercition — dette technique explicite (PLAN_PRODUCTION.md).
    - NOTE 34 : hétérogène (mélange des deux structures selon la ligne),
      non résolu — `mapper_note34()` garde sa coercition d'origine.
      Même dette technique que TFT : audit ligne par ligne nécessaire
      avant tout changement.
    """
    if valeur is None:
        return None
    try:
        v = float(valeur)
    except (TypeError, ValueError):
        # Si ce n'est pas un nombre (ex: 'Néant'), on renvoie tel quel
        # ecrire_cellule s'occupera de filtrer les 'néant'
        return valeur

    # Si la valeur numérique est 0, on renvoie None pour laisser la cellule vide
    if v == 0:
        return None

    # 1. Signe propre à la source (colonne signe dédiée OHADA, quand elle
    #    existe — ex RESULTAT) : le montant y est non signé, ce signe est
    #    la seule façon de le signer correctement. Fait autorité.
    if signe_ohada == '-':
        return -abs(v)
    if signe_ohada == '+':
        return abs(v)

    # 2. Pas de signe source dédié (TFT, NOTE 34 — aucune colonne signe
    #    séparée n'est lue pour ces feuilles) : repli sur le signe DGI,
    #    comportement d'ORIGINE conservé tel quel (vérifié correct pour
    #    TFT via NOTE 34 source — voir ci-dessus).
    signe_dgi = signe_dgi_col or signe_dgi_lbl
    if signe_dgi == '-':
        return -abs(v)
    if signe_dgi == '+':
        return abs(v)
    if signe_dgi == 'inv':
        return -v
    # '-/+', 'as_is', ou pas de règle -> la valeur porte déjà son signe réel
    return v

def parse_date_utilisateur(s: str):
    """
    Convertit '31/12/2025' ou '01/01/2025' en objet datetime Python.
    Le fichier DGI attend un datetime (affiché 2024-12-31 00:00:00).
    Retourne None si la chaîne est vide ou invalide.
    """
    s = str(s).strip()
    if not s or s.lower() in ('', 'none', 'neant', 'néant'):
        return None
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y'):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None

def _dossier_application() -> Path:
    """Dossier de base de l'application — celui où se trouvent
    mappings/dgi_bj_2024.json et src/, en exécution normale (python
    easyOHADA.py) comme une fois empaqueté par PyInstaller (--onedir) ou
    par Nuitka (--standalone).

    __file__ n'est pas fiable une fois gelé. PyInstaller pose
    sys.frozen = True et sys._MEIPASS pointe toujours vers l'endroit réel
    où les fichiers ajoutés via --add-data ont été placés (à côté de
    l'exécutable ou dans _internal/ depuis PyInstaller 6.x, peu importe :
    _MEIPASS abstrait ce détail). Nuitka ne pose PAS sys.frozen — il
    injecte '__compiled__' dans le module principal à la place (façon
    standard de détecter Nuitka, cf. sa documentation) ; en mode
    --standalone, sys.executable pointe vers l'exécutable généré, donc
    son dossier parent est le bon (vérifié empiriquement le 2026-08-29 :
    __file__ aurait, par coïncidence, donné la même réponse dans ce cas
    précis, mais sys.executable est la méthode correcte et documentée,
    pas un hasard d'implémentation)."""
    if getattr(sys, 'frozen', False):  # PyInstaller
        return Path(getattr(sys, '_MEIPASS', Path(sys.executable).resolve().parent))
    if '__compiled__' in globals():  # Nuitka
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def charger_schema_dgi(log_fn=print):
    """
    Charge le schéma DGI depuis le fichier JSON dgi_bj_2024.json.
    """
    try:
        import sys
        script_dir = _dossier_application()
        src_dir = script_dir / "src"
        if str(src_dir) not in sys.path:
            sys.path.insert(0, str(src_dir))
            
        from easyohada.infrastructure.dgi_schema import SchemaDGI
        
        json_path = script_dir / "mappings" / "dgi_bj_2024.json"
        if not json_path.exists():
            log_fn(f"  ⚠️  Fichier de schéma introuvable à : {json_path}")
            return None
            
        return SchemaDGI.depuis_json(json_path)
    except Exception as e:
        log_fn(f"  ⚠️  Impossible de charger le schéma DGI : {e}")
        return None

def obtenir_max_row_onglet(schema, nom_onglet: str) -> int | None:
    """
    Détermine de manière déterministe la ligne maximale à scanner 
    pour un onglet donné, en se basant sur le schéma de ses tableaux.
    """
    if not schema:
        return None
    
    import re
    max_row = 0
    nom_n = nom_onglet.strip().upper()
    
    for t in schema.tableaux:
        if t.onglet and t.onglet.strip().upper() == nom_n:
            t_row = 0
            
            # Étape A : Essai via derniere_cellule
            if t.derniere_cellule:
                match = re.search(r'\d+', t.derniere_cellule)
                if match:
                    t_row = int(match.group())
                    
            # Étape B : Fallback via le maximum des champs du tableau
            if t_row <= 0:
                for c in t.champs:
                    cel = c.cellule_reelle or c.cellule_declare
                    if cel:
                        match = re.search(r'\d+', cel)
                        if match:
                            t_row = max(t_row, int(match.group()))
                            
            max_row = max(max_row, t_row)
            
    return max_row if max_row > 0 else None


def lire_cases_fiche_r4(chemin: str) -> tuple[dict, set]:
    """
    Lit la feuille FICHE R4 d'un classeur DGI déjà généré (Sprint 3 Phase
    4a — contrôle FICHE R4, src/easyohada/domain/controles.py).

    Retourne (cases, feuilles_disponibles) :
    - cases : {nom_note: (case_A_cochee, case_N_A_cochee)}, lu colonnes
      9 ("A") / 10 ("N/A"), lignes 9 à 56 (vérifié sur le vrai template
      DGI le 2026-08-24). "Coché" = valeur non vide après strip() —
      heuristique permissive, aucun exemple réel de case cochée observé
      à ce stade ; à ajuster si un fichier réel montre un autre format.
    - feuilles_disponibles : wb.sheetnames, pour que le contrôle détecte
      dynamiquement les notes listées en FICHE R4 sans onglet
      correspondant (ex NOTE 8B/8C dans le template DGI actuel), sans
      liste codée en dur.

    Lecture openpyxl autonome (pas de session Excel COM requise) — usage
    ponctuel/audit d'un fichier déjà généré. Pas encore appelée depuis
    run_import() : voir PLAN_PRODUCTION.md pour la piste de câblage
    future (lecture COM sur le classeur encore ouvert, juste après
    l'étape "Données financières", sans attendre la sauvegarde disque).
    """
    wb = load_workbook(chemin, read_only=True, data_only=True)
    try:
        feuilles_disponibles = set(wb.sheetnames)
        nom_feuille_r4 = next(
            (n for n in wb.sheetnames if n.strip().upper() == "FICHE R4"), None
        )
        if nom_feuille_r4 is None:
            return {}, feuilles_disponibles

        ws = wb[nom_feuille_r4]
        cases = {}
        for r in range(9, 57):
            nom_note = ws.cell(row=r, column=1).value
            if not nom_note:
                continue
            nom_note = str(nom_note).strip()
            if not nom_note:
                continue
            case_a = bool(str(ws.cell(row=r, column=9).value or '').strip())
            case_na = bool(str(ws.cell(row=r, column=10).value or '').strip())
            cases[nom_note] = (case_a, case_na)
        return cases, feuilles_disponibles
    finally:
        wb.close()


def lire_referentiels(chemin: str):
    """
    Lit la feuille "Referentiels" d'un classeur DGI (Sprint 3 Phase 4b —
    contrôle REC-07, src/easyohada/domain/controles.py) : ligne 1 =
    TABLEAU (source), ligne 2 = CHAMP, lignes 3+ = valeurs autorisées, une
    colonne par champ (structure vérifiée le 2026-08-25 sur
    samples/DGI-Etats-Financiers-BJ.xlsm, 457 lignes).

    Normalise chaque code et chaque nom de champ (normaliser_code /
    normaliser_nom_champ, controles.py) pour neutraliser le mélange de
    types str/int constaté dans les colonnes réelles (ex champ ZX :
    '00'..'09' en chaînes avec zéro initial, 10..19 en entiers) et les
    retours à la ligne dans certains noms de champ.
    """
    _assurer_src_sur_path()
    from easyohada.domain.controles import (
        ReferentielsDGI,
        normaliser_code,
        normaliser_nom_champ,
    )

    wb = load_workbook(chemin, read_only=True, data_only=True)
    try:
        if "Referentiels" not in wb.sheetnames:
            return ReferentielsDGI(codes_par_champ={})

        ws = wb["Referentiels"]
        codes_par_champ = {}
        for col in range(1, ws.max_column + 1):
            champ_brut = ws.cell(row=2, column=col).value
            if not champ_brut or str(champ_brut).strip().upper() == "CHAMP":
                continue
            champ = normaliser_nom_champ(champ_brut)
            valeurs = set()
            for r in range(3, ws.max_row + 1):
                v = ws.cell(row=r, column=col).value
                if v is not None and str(v).strip() != "":
                    valeurs.add(normaliser_code(v))
            if valeurs:
                codes_par_champ[champ] = frozenset(valeurs)
        return ReferentielsDGI(codes_par_champ=codes_par_champ)
    finally:
        wb.close()


def lire_champs_par_libelle(chemin: str, schema, code_tableau: str, cles: dict) -> dict:
    """
    Lit des champs précis d'un tableau Fixe du schéma DGI (identifié par
    `code_tableau`, ex "NO_FR1A") sur un classeur déjà généré, en
    sélectionnant chaque champ par une sous-chaîne (insensible à la
    casse) de son `libelle_ligne` — réutilise les coordonnées déjà
    extraites dans SchemaDGI (LOT-1) plutôt que de recopier des
    références de cellule en dur (Sprint 3 Phase 4b, contrôles REC-06/07).

    `cles` : {nom_court: sous_chaine_a_chercher_dans_libelle_ligne} — la
    sous-chaîne doit être choisie SANS accent (comparaison faite en
    majuscules) pour rester fiable indépendamment de l'encodage.

    Retourne {nom_court: valeur_cellule}. Une clé sans champ correspondant
    dans le schéma, ou dont la feuille n'existe pas dans le classeur, est
    absente du résultat (pas d'exception) — à l'appelant de vérifier avec
    .get().
    """
    tableau = next((t for t in schema.tableaux if t.code == code_tableau), None)
    if tableau is None:
        return {}

    wb = load_workbook(chemin, read_only=True, data_only=True)
    try:
        if tableau.onglet not in wb.sheetnames:
            return {}
        ws = wb[tableau.onglet]

        resultat = {}
        for nom_court, sous_chaine in cles.items():
            champ = next(
                (c for c in tableau.champs
                 if c.cellule_reelle and sous_chaine.upper() in (c.libelle_ligne or "").upper()),
                None,
            )
            if champ is not None:
                resultat[nom_court] = ws[champ.cellule_reelle].value
        return resultat
    finally:
        wb.close()


def lire_taux_remplissage_champs_fixes(chemin: str, schema) -> dict:
    """
    Sprint 3 Phase 4b — contrôle REC-10 : pour chaque tableau Fixe du
    schéma DGI, combien de ses champs ont une valeur non vide dans le
    classeur généré. {code_tableau: (nb_champs_remplis, nb_champs_total)}.

    Lecture openpyxl directe des `cellule_reelle` du schéma — mêmes
    coordonnées que celles utilisées pour écrire (LOT-1), jamais de
    coordonnée en dur ici.
    """
    wb = load_workbook(chemin, read_only=True, data_only=True)
    try:
        resultat = {}
        for t in schema.tableaux:
            if t.type_ != "Fixe" or t.onglet not in wb.sheetnames:
                continue
            ws = wb[t.onglet]
            nb_remplis = nb_total = 0
            for c in t.champs:
                if not c.cellule_reelle:
                    continue
                nb_total += 1
                v = ws[c.cellule_reelle].value
                if v is not None and str(v).strip() != "":
                    nb_remplis += 1
            if nb_total:
                resultat[t.code] = (nb_remplis, nb_total)
        return resultat
    finally:
        wb.close()


def lire_pourcentage_total_activite(chemin: str, schema) -> float | None:
    """
    Sprint 3 Phase 4b — contrôle REC-08 : lit le pourcentage de la ligne
    TOTAL du tableau de ventilation d'activité, FICHE R2 (tableau
    NO_FR2B, de type Variable — la ligne TOTAL suit immédiatement la
    dernière ligne variable déclarée par le schéma, ex derniere_cellule
    "AH29" -> TOTAL en ligne 30 ; vérifié le 2026-08-25 sur
    samples/DGI-Etats-Financiers-HF 2025_VALIDER.xlsm, fixture locale non
    committée : TOTAL en AH30 = 1.0).
    """
    t = next((t for t in schema.tableaux if t.code == "NO_FR2B"), None)
    if t is None or not t.derniere_cellule:
        return None

    match = re.search(r'([A-Z]+)(\d+)', t.derniere_cellule)
    if not match:
        return None

    col_pct = None
    for c in t.champs:
        if c.cellule_reelle and "%" in (c.libelle_ligne or ""):
            m = re.match(r'([A-Z]+)', c.cellule_reelle)
            if m:
                col_pct = m.group(1)
            break
    if col_pct is None:
        return None

    ligne_total = int(match.group(2)) + 1

    wb = load_workbook(chemin, read_only=True, data_only=True)
    try:
        if t.onglet not in wb.sheetnames:
            return None
        return wb[t.onglet][f"{col_pct}{ligne_total}"].value
    finally:
        wb.close()


def ecrire_cellule(ws_com, row: int, col: int, valeur, log_fn=print):
    """
    Écrit une valeur dans une cellule COM Excel de la manière la plus neutre possible.
    - Protège les formules (HasFormula).
    - N'écrit pas None ou ''.
    - N'écrit pas 0 (évite les erreurs #VALEUR! dans les ratios).
    - Ignore les textes types 'néant' ou 'placeholder' qui font planter le VBA.
    """
    if valeur is None:
        return

    # Nettoyage si c'est une chaîne
    if isinstance(valeur, str):
        v_clean = valeur.strip()
        if not v_clean or v_clean.lower() in ('none', 'neant', 'néant', '.', '-', 'placeholder'):
            return
        valeur = v_clean

    # Ne pas écrire 0 numérique
    if isinstance(valeur, (int, float)) and valeur == 0:
        return

    try:
        cell = ws_com.Cells(row, col)
        if cell.HasFormula:
            return

        # On laisse Excel gérer le type dynamiquement (approche "saisie manuelle")
        cell.Value = valeur
    except Exception as e:
        log_fn(f"Erreur d'écriture cellule (Ligne: {row}, Colonne: {col}) : {e}")

def get_sheet(wb_com, nom: str):
    nom_n = nom.strip().upper()
    for s in wb_com.Sheets:
        if s.Name.strip().upper() == nom_n:
            return s
    return None

# ─────────────────────────────────────────────────────────────────────────────
# LECTURE OHADA (openpyxl — lecture seule, formules déjà calculées)
# ─────────────────────────────────────────────────────────────────────────────

def lire_ohada(path: str) -> dict:
    """Retourne {nom_feuille: [[valeurs ligne par ligne]]}."""
    wb = load_workbook(path, read_only=True, data_only=True)
    data = {}
    for name in wb.sheetnames:
        ws = wb[name]
        data[name] = [list(row) for row in ws.iter_rows(values_only=True)]
    wb.close()
    return data

def val(rows, row_i, col_i, default=None):
    """Lecture sécurisée (indices 0-based)."""
    try:
        v = rows[row_i][col_i]
        return v if v is not None else default
    except (IndexError, TypeError):
        return default

def num(rows, row_i, col_i, default=None):
    v = val(rows, row_i, col_i)
    if v is None:
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default

def _assurer_src_sur_path():
    """Ajoute src/ à sys.path si besoin (cf. charger_schema_dgi) pour que
    le package easyohada soit importable même hors installation éditable
    (ex. exécutable packagé). Sans effet une fois gelé par PyInstaller :
    le package easyohada est alors déjà importable via son propre
    mécanisme d'import (analysé statiquement, inclus dans le bundle),
    aucun dossier src/ réel n'existe à côté de l'exécutable."""
    script_dir = _dossier_application()
    src_dir = script_dir / "src"
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))


def detecter_en_tete_ohada(rows_ohada: list, max_scan_rows: int = 20) -> dict:
    """
    Analyse les premières lignes d'une feuille OHADA pour détecter automatiquement :
    - row_debut : l'index de la ligne à partir de laquelle lire les données (0-based)
    - col_ref   : l'index de la colonne Référence/Code (ou None)
    - col_lbl   : l'index de la colonne Libellé/Intitulé
    - col_N     : l'index de la colonne Exercice N
    - col_N1    : l'index de la colonne Exercice N-1 (ou None)

    Compatible avec les exports Perfecto, Sage, Excel sur mesure.

    Wrapper autour de easyohada.infrastructure.ohada_reader.detecter_en_tete()
    (Sprint 3) : reconvertit l'EnTeteDetectee typée en dict pour préserver
    la signature/le comportement historiques de cette fonction.
    """
    _assurer_src_sur_path()
    from easyohada.infrastructure.ohada_reader import detecter_en_tete

    d = detecter_en_tete(rows_ohada, max_scan_rows)
    return {
        'row_debut': d.row_debut,
        'col_ref': d.col_ref,
        'col_lbl': d.col_lbl,
        'col_N': d.col_N,
        'col_N1': d.col_N1,
    }

def construire_index(rows_ohada, col_ref=None, col_lbl=None, col_signe=None, col_N=None, col_N1=None, row_debut=None, auto_detect=False):
    """
    Construit deux index depuis une feuille OHADA :
    - idx_ref  : {REF_normalisé: entry}
    - idx_lbl  : {libellé_normalisé: entry}

    entry se comporte comme l'ancien dict {'ref', 'lbl', 'signe', 'N', 'N1'}
    (accès entry['N'], entry['lbl']...) mais est désormais un PosteComptable
    (cf. easyohada.infrastructure.ohada_reader) — chercher_entry() et les
    mapper_*() n'ont pas besoin de changer.

    Si auto_detect est True ou si des paramètres essentiels sont None,
    fait appel à detecter_en_tete (repli identique à avant).

    Wrapper autour de easyohada.infrastructure.ohada_reader.lire_postes()
    / indexer_par_ref() / indexer_par_libelle() (Sprint 3).
    """
    _assurer_src_sur_path()
    from easyohada.infrastructure.ohada_reader import (
        indexer_par_libelle,
        indexer_par_ref,
        lire_postes,
    )

    col_valeurs = {}
    if col_N is not None:
        col_valeurs['N'] = col_N
    if col_N1 is not None:
        col_valeurs['N1'] = col_N1

    postes = lire_postes(
        rows_ohada,
        feuille="",
        col_ref=col_ref,
        col_lbl=col_lbl,
        col_signe=col_signe,
        col_valeurs=col_valeurs or None,
        row_debut=row_debut,
        auto_detect=auto_detect,
    )

    return indexer_par_ref(postes), indexer_par_libelle(postes)

def chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl, seuil=0.72):
    """
    Cherche une entrée OHADA pour une ligne DGI.
    Priorité : REF exact > libellé exact > fuzzy libellé.

    Retourne (entry, methode, score). `score` est None sauf si
    methode='fuzzy', auquel cas c'est le ratio SequenceMatcher entre
    lbl_dgi et le libellé retenu — extrait du résultat déjà produit par
    get_close_matches (pas une seconde recherche), pour que les
    contrôles de cohérence (NOTE ↔ ligne référente, Sprint 3) puissent
    distinguer un écart détecté sur un appariement exact/ref (signal
    fort) d'un écart détecté sur un appariement flou proche du seuil
    (signal à traiter avec prudence).
    """
    # 1. REF exact
    if ref_dgi and ref_dgi in idx_ref:
        return idx_ref[ref_dgi], 'ref', None
    # 2. Libellé exact
    if lbl_dgi and lbl_dgi in idx_lbl:
        return idx_lbl[lbl_dgi], 'exact', None
    # 3. Fuzzy libellé
    if lbl_dgi and len(lbl_dgi) > 3:
        matches = get_close_matches(lbl_dgi, idx_lbl.keys(), n=1, cutoff=seuil)
        if matches:
            score = SequenceMatcher(None, lbl_dgi, matches[0]).ratio()
            return idx_lbl[matches[0]], 'fuzzy', score
    return None, None, None


def _normaliser_note_ref(valeur_brute) -> str | None:
    """Normalise la valeur brute de la colonne 'NOTE' du template DGI
    (BILAN/RESULTAT/TFT) en chaîne exploitable. Gère le cas où
    openpyxl/COM renvoie un float entier (ex 21.0) qui casserait sinon
    la correspondance de nom de feuille ('NOTE 21.0' au lieu de
    'NOTE 21')."""
    if valeur_brute is None:
        return None
    if isinstance(valeur_brute, float) and valeur_brute.is_integer():
        valeur_brute = int(valeur_brute)
    s = str(valeur_brute).strip()
    return s or None


def _appariement_depuis_match(feuille_dgi, ligne_dgi, ref_dgi, lbl_dgi, methode, score, entry, note_ref=None):
    """Construit un Appariement (journal d'appariement, Sprint 3) à partir
    du résultat d'un chercher_entry() réussi. Import paresseux (comme
    charger_schema_dgi) pour ne pas alourdir le démarrage si le journal
    n'est jamais utilisé."""
    _assurer_src_sur_path()
    from easyohada.domain.controles import Appariement

    return Appariement(
        feuille_dgi=feuille_dgi,
        ligne_dgi=ligne_dgi,
        ref_dgi=ref_dgi or None,
        libelle_dgi=lbl_dgi,
        methode=methode,
        score=score,
        libelle_source_ohada=entry['lbl'],
        valeur_N=entry['N'],
        valeur_N1=entry['N1'],
        note_ref=_normaliser_note_ref(note_ref),
    )

# ─────────────────────────────────────────────────────────────────────────────
# MOTEUR GENERIQUE DE COPIE (feuilles simples)
# ─────────────────────────────────────────────────────────────────────────────

def copier_feuille_generique(rows_ohada, ws_dgi_com,
                              o_col_ref, o_col_lbl, o_col_signe, o_col_N, o_col_N1, o_row_debut,
                              d_col_ref, d_col_lbl, d_col_signe, d_col_N, d_col_N1, d_row_debut,
                              log_fn, nom_feuille, seuil=0.72, max_row=None,
                              journal_appariement=None):
    """
    Moteur générique : lit les lignes DGI, cherche dans OHADA, écrit les valeurs.
    Gère le signe via colonne dédiée DGI (d_col_signe) ET préfixe libellé DGI.

    max_row : si fourni et > 0, borne la boucle à cette ligne (dérivé du schéma
              LOT-1 pour éviter le bug B1 du UsedRange pollué). Sinon repli sur
              ws_dgi_com.UsedRange.Rows.Count (comportement d'origine préservé).

    journal_appariement : si fourni (liste), chaque ligne appariée avec
    succès y ajoute un Appariement (méthode/score de correspondance) —
    matière pour le futur contrôle NOTE ↔ ligne référente (Sprint 3
    Phase 3). Optionnel, défaut None : comportement strictement
    identique à avant si non fourni.
    """
    idx_ref, idx_lbl = construire_index(
        rows_ohada, o_col_ref, o_col_lbl, o_col_signe, o_col_N, o_col_N1, o_row_debut
    )

    nb_ok = nb_miss = 0
    if max_row and max_row > 0:
        effective_last_row = max_row
    else:
        effective_last_row = ws_dgi_com.UsedRange.Rows.Count

    for d_r in range(d_row_debut + 1, effective_last_row + 1):
        ref_dgi = normaliser(ws_dgi_com.Cells(d_r, d_col_ref + 1).Value) if d_col_ref is not None else ''
        lbl_dgi_raw = ws_dgi_com.Cells(d_r, d_col_lbl + 1).Value
        lbl_dgi = normaliser(lbl_dgi_raw)

        if not ref_dgi and not lbl_dgi:
            continue

        # Signe depuis colonne dédiée DGI
        signe_dgi_col = ''
        if d_col_signe is not None:
            signe_dgi_col = str(ws_dgi_com.Cells(d_r, d_col_signe + 1).Value or '').strip()

        # Signe depuis préfixe libellé DGI
        signe_dgi_lbl = lire_signe_libelle_dgi(str(lbl_dgi_raw or ''))

        entry, methode, score = chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl, seuil)

        if entry:
            if d_col_N is not None:
                v_N = appliquer_signe(entry['N'], entry['signe'], signe_dgi_col, signe_dgi_lbl)
                ecrire_cellule(ws_dgi_com, d_r, d_col_N + 1, v_N, log_fn=log_fn)
            if d_col_N1 is not None:
                v_N1 = appliquer_signe(entry['N1'], entry['signe'], signe_dgi_col, signe_dgi_lbl)
                ecrire_cellule(ws_dgi_com, d_r, d_col_N1 + 1, v_N1, log_fn=log_fn)
            nb_ok += 1
            if journal_appariement is not None:
                journal_appariement.append(_appariement_depuis_match(
                    nom_feuille, d_r, ref_dgi, lbl_dgi, methode, score, entry,
                ))
        else:
            nb_miss += 1

    log_fn(f"    {nom_feuille} : {nb_ok} lignes copiées, {nb_miss} non trouvées")


# ─────────────────────────────────────────────────────────────────────────────
# FEUILLE RESULTAT
# ─────────────────────────────────────────────────────────────────────────────

SIGNES_RESULTAT = {
    "TA":"+","RA":"-","RB":"-/+","TB":"+","TC":"+","TD":"+",
    "TE":"-/+","TF":"+","TG":"+","TH":"+","TI":"+",
    "RC":"-","RD":"-/+","RE":"-","RF":"-/+","RG":"-","RH":"-","RI":"-","RJ":"-",
    "RK":"-","TJ":"+","RL":"-",
    "TK":"+","TL":"+","TM":"+","RM":"-","RN":"-",
    "TN":"+","TO":"+","RO":"-","RP":"-","RQ":"-","RS":"-"
}

def mapper_resultat(ohada: dict, wb_dgi_com, log_fn, journal_appariement=None):
    log_fn("  → RESULTAT")
    rows_o = ohada.get("RESULTAT", [])
    ws_d = get_sheet(wb_dgi_com, "RESULTAT")
    if not rows_o or not ws_d:
        log_fn("    ⚠️  Feuille RESULTAT introuvable")
        return

    # Index OHADA : REF(col0), LBL(col1), SIGNE(col2), N(col4), N1(col5)
    idx_ref, idx_lbl = construire_index(rows_o, 0, 1, 2, 4, 5, 8)

    # DGI : REF(col0), LBL(col1), SIGNE_COL(col6), N(col8), N1(col9) — row_debut=10
    nb_ok = nb_miss = 0
    last_row = ws_d.UsedRange.Rows.Count

    for d_r in range(11, last_row + 1):
        ref_dgi = normaliser(ws_d.Cells(d_r, 1).Value)
        lbl_raw = ws_d.Cells(d_r, 2).Value
        lbl_dgi = normaliser(lbl_raw)

        if not ref_dgi and not lbl_dgi:
            continue
        if ref_dgi in ('ref', '(1):', '(2):'):
            continue

        # Signe depuis colonne 7 du DGI (col G = index 6, 1-based = 7)
        signe_dgi_col = str(ws_d.Cells(d_r, 7).Value or '').strip()

        # Signe depuis le référentiel (plus fiable que colonne car toujours présent)
        signe_ref = SIGNES_RESULTAT.get(ref_dgi.upper(), '')

        entry, methode, score = chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl)

        if entry:
            signe_ohada = entry['signe']
            # Priorité: signe_ref (référentiel) > signe_dgi_col > signe_ohada
            signe_final = signe_ref or signe_dgi_col

            v_N  = appliquer_signe(entry['N'],  signe_ohada, signe_final, '')
            v_N1 = appliquer_signe(entry['N1'], signe_ohada, signe_final, '')

            ecrire_cellule(ws_d, d_r, 9, v_N, log_fn=log_fn)
            ecrire_cellule(ws_d, d_r, 10, v_N1, log_fn=log_fn)
            nb_ok += 1
            if journal_appariement is not None:
                note_ref = ws_d.Cells(d_r, 8).Value  # colonne "NOTE" du template DGI
                journal_appariement.append(_appariement_depuis_match(
                    "RESULTAT", d_r, ref_dgi, lbl_dgi, methode, score, entry,
                    note_ref=note_ref,
                ))
        else:
            nb_miss += 1

    log_fn(f"    ✅ RESULTAT : {nb_ok} lignes, {nb_miss} non trouvées")


# ─────────────────────────────────────────────────────────────────────────────
# FEUILLE TFT
# ─────────────────────────────────────────────────────────────────────────────

SIGNES_TFT = {
    # FA (CAFG) : coercition '+' retirée (2026-08-27) — même principe que
    # NOTE 34 Capitaux propres/flux de trésorerie : c'est un résultat net
    # calculé, qui peut légitimement être négatif, pas une transaction à
    # sens unique. FB-FQ restent coercés à raison : décaissements/
    # encaissements structurellement toujours positifs par nature.
    "FA":"","FB":"-","FC":"-","FD":"inv","FE":"as_is",
    "FF":"-","FG":"-","FH":"-","FI":"+","FJ":"+",
    "FK":"+","FL":"+","FM":"-","FN":"-",
    "FO":"+","FP":"+","FQ":"-"
}

# Totaux TFT (REF avec lettre simple) : leurs lignes portent des formules dans DGI
TOTAUX_TFT = {"ZA","ZB","ZC","ZD","ZE","ZF","ZG","ZH"}
LIGNE_BF_DGI = 17  # formule FB+FC+FD+FE — ne pas écraser

def mapper_tft(ohada: dict, wb_dgi_com, log_fn, journal_appariement=None):
    log_fn("  → TFT")
    rows_o = ohada.get("TFT", [])
    ws_d = get_sheet(wb_dgi_com, "TFT")
    if not rows_o or not ws_d:
        log_fn("    ⚠️  Feuille TFT introuvable")
        return

    # OHADA TFT : REF=col1, LBL=col2, N=col7, N1=col8 — row_debut=9
    idx_ref, idx_lbl = construire_index(rows_o, 1, 2, None, 7, 8, 9)

    # DGI TFT : REF=col0, LBL=col1, SIGNE=col6, N=col8, N1=col9 — row_debut=8
    nb_ok = nb_miss = 0
    last_row = ws_d.UsedRange.Rows.Count

    for d_r in range(9, last_row + 1):
        ref_dgi = normaliser(ws_d.Cells(d_r, 1).Value)
        lbl_raw = ws_d.Cells(d_r, 2).Value
        lbl_dgi = normaliser(lbl_raw)

        if not ref_dgi and not lbl_dgi:
            continue
        if ref_dgi in ('ref', '(1)', '(2)', '(3)', '(4)'):
            continue
        if ref_dgi.upper() in TOTAUX_TFT:
            # Ces lignes sont des totaux calculés par formule dans DGI → ne pas écraser
            continue
        # Ligne 17 = "Variation du BF" = formule, ne pas écraser
        if d_r == 17:
            continue

        signe_final = SIGNES_TFT.get(ref_dgi.upper(), '')
        entry, methode, score = chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl)

        if entry:
            v_N  = appliquer_signe(entry['N'],  '', signe_final, '')
            v_N1 = appliquer_signe(entry['N1'], '', signe_final, '')
            ecrire_cellule(ws_d, d_r, 9, v_N, log_fn=log_fn)
            ecrire_cellule(ws_d, d_r, 10, v_N1, log_fn=log_fn)
            if journal_appariement is not None:
                note_ref = ws_d.Cells(d_r, 8).Value  # colonne "NOTE" du template DGI
                journal_appariement.append(_appariement_depuis_match(
                    "TFT", d_r, ref_dgi, lbl_dgi, methode, score, entry,
                    note_ref=note_ref,
                ))
            nb_ok += 1
        else:
            nb_miss += 1

    # ── Trésorerie nette au 1er janvier (ZA — ligne 10 du DGI) ─────────────────
    # OHADA TFT : ZA est en L11 (index 10), REF=col1, val_N=col7, val_N1=col8
    # DGI TFT   : ZA est en L10, col I=9 (N), col J=10 (N-1)
    za_entry = idx_ref.get('za') or idx_lbl.get('trésorerie nette au 1er janvier')
    if za_entry:
        ecrire_cellule(ws_d, 10, 9,  za_entry['N'], log_fn=log_fn)
        ecrire_cellule(ws_d, 10, 10, za_entry['N1'], log_fn=log_fn)
    else:
        # Fallback : lecture directe ligne 11 OHADA (index 10)
        if len(rows_o) > 10:
            za_row = rows_o[10]
            za_n  = za_row[7] if len(za_row) > 7 else None
            za_n1 = za_row[8] if len(za_row) > 8 else None
            ecrire_cellule(ws_d, 10, 9,  za_n, log_fn=log_fn)
            ecrire_cellule(ws_d, 10, 10, za_n1, log_fn=log_fn)

    log_fn(f"    ✅ TFT : {nb_ok} lignes, {nb_miss} non trouvées")


# ─────────────────────────────────────────────────────────────────────────────
# NOTE 34 — mapping ligne par ligne (structure trop spécifique pour le générique)
# ─────────────────────────────────────────────────────────────────────────────

# Mapping précis : (ligne_ohada_0based, ligne_dgi_1based, signe_dgi)
# signe_dgi : '-' = négatif, '+' = positif, '' = conserver valeur OHADA
NOTE34_MAP = [
    # Soldes intermédiaires (OHADA col C=2=N, col D=3=N-1 → DGI col F=5=N, col G=6=N-1)
    (9,  11, ''),  # Chiffre d'affaires
    (10, 12, ''),  # Marge commerciale
    (11, 13, ''),  # Valeur ajoutée
    (12, 14, ''),  # EBE
    (13, 15, ''),  # Résultat d'exploitation
    (14, 16, ''),  # Résultat financier
    (15, 17, ''),  # Résultat activités ordinaires
    (16, 18, ''),  # Résultat HAO
    (17, 19, ''),  # Résultat net
    # Détermination CAFG
    (19, 21, ''),  # EBE (section)
    (20, 22, '+'),  # + Valeurs comptables cessions
    (21, 23, '-'),  # - Produits des cessions
    (22, 24, ''),  # = CAF exploitation (formule DGI, mais on essaie)
    (23, 25, '+'),  # + Revenus financiers
    (24, 26, '+'),  # + Gains de change
    (25, 27, '+'),  # + Transferts charges financières
    (26, 28, '+'),  # + Produits HAO
    (27, 29, '+'),  # + Transferts charges HAO
    (28, 30, '-'),  # - Frais financiers
    (29, 31, '-'),  # - Pertes de change
    (68, 32, '-'),  # - Charges HAO
    (30, 33, '-'),  # - Participations      (OHADA L32 index 31)
    (31, 34, '-'),  # - Impôts sur résultats (OHADA L33 index 32) ← CORRIGÉ
    #(32, 35, ''),  # = CAFG (formule)
    (33, 36, '-'),  # - Distributions dividendes  (OHADA L35 index 34) ← CORRIGÉ
    #(34, 37, ''),  # = Autofinancement (formule)
    # Rentabilité
    (36, 39, ''),  # Rentabilité économique
    (37, 40, ''),  # Rentabilité financière
    # Structure financière
    # Capitaux propres : ligne 42/'+' RETIRÉE (2026-08-27, dette technique
    # levée) — vérifié sur données réelles : source = -3 631 037 (capitaux
    # propres réellement négatifs, perte cumulée > capital), une vraie
    # position nette, pas une magnitude ; la coercition '+' la rendait
    # faussement positive et faussait les totaux suivants (bug remonté par
    # Salim). Dettes financières/Actif immobilisé/Actif-Passif circulant
    # restent coercés : ce sont des soldes de bilan (dette, actif net,
    # créances/dettes d'exploitation) structurellement non négatifs par
    # nature, pas des positions nettes — vérifié sans contre-exemple réel.
    (39, 42, ''),   # Capitaux propres (position nette réelle, jamais coercée)
    (40, 43, '+'),  # + Dettes financières
    (41, 44, ''),  # = Ressources stables
    (42, 45, '-'),  # - Actif immobilisé
    (43, 46, ''),  # = Fonds de roulement
    (44, 47, '+'),  # Actif circulant exploitation
    (45, 48, '-'),  # - Passif circulant exploitation
    (46, 49, ''),  # = BFR exploitation
    (47, 50, '+'),  # Actif circulant HAO
    (48, 51, '-'),  # - Passif circulant HAO
    (49, 52, ''),  # = BFR HAO
    (50, 53, ''),  # BFR total
    (52, 54, ''),  # Trésorerie nette
    (53, 55, ''),  # Contrôle tresorerie nette (formule)
    # Flux trésorerie — les 3 lignes '+'/'-' RETIRÉES (2026-08-27) : ce
    # sont des flux réels (mêmes valeurs que TFT ZB/ZC/ZF, déjà vérifiées
    # correctes), pas des magnitudes — un flux de trésorerie peut
    # légitimement être négatif une année donnée. Vérifié sur données
    # réelles : exploitation = -63 356 272 (= TFT ZB exact), investissement
    # = -204 202 (= TFT ZC exact), financement N-1 = -41 874 243 — les
    # trois confirment le même défaut que Capitaux propres ci-dessus.
    (55, 57, ''),  # Flux exploitation (= TFT ZB, jamais coercé)
    (56, 58, ''),  # Flux investissement (= TFT ZC, jamais coercé)
    (57, 59, ''),  # Flux financement (= TFT ZF, jamais coercé)
    (58, 60, ''),  # = Variation trésorerie
    # Endettement
    (60, 62, '+'),  # Endettement financier brut
    (61, 63, '-'),  # - Trésorerie active
    (62, 64, ''),  # = Endettement net
]

def mapper_note34(ohada: dict, wb_dgi_com, log_fn):
    log_fn("  → NOTE 34")
    rows_o = ohada.get("NOTE 34", [])
    ws_d = get_sheet(wb_dgi_com, "NOTE 34")
    if not rows_o or not ws_d:
        log_fn("    ⚠️  NOTE 34 introuvable")
        return

    nb_ok = nb_skip = 0
    for (o_row_0, d_row_1, signe_dgi) in NOTE34_MAP:
        # OHADA : col C = index 2 = N, col D = index 3 = N-1
        v_N  = val(rows_o, o_row_0, 2)
        v_N1 = val(rows_o, o_row_0, 3)

        if v_N is None and v_N1 is None:
            nb_skip += 1
            continue

        # NOTE 34 : source hétérogène (vérifié le 2026-08-26 — certaines
        # lignes stockent un montant non signé comme RESULTAT, d'autres
        # une valeur déjà signée comme TFT, sans colonne signe dédiée
        # pour trancher automatiquement). Coercition d'ORIGINE conservée
        # volontairement ici (pas de passage par appliquer_signe()) en
        # attendant l'audit ligne par ligne de NOTE34_MAP — cf. dette
        # technique explicite, PLAN_PRODUCTION.md.
        if signe_dgi == '-':
            vd_N  = -abs(float(v_N))  if v_N  is not None else None
            vd_N1 = -abs(float(v_N1)) if v_N1 is not None else None
        elif signe_dgi == '+':
            vd_N  = abs(float(v_N))  if v_N  is not None else None
            vd_N1 = abs(float(v_N1)) if v_N1 is not None else None
        else:
            vd_N  = float(v_N)  if v_N  is not None else None
            vd_N1 = float(v_N1) if v_N1 is not None else None

        # DGI : col F = 6 (1-based), col G = 7 (1-based)
        ecrire_cellule(ws_d, d_row_1, 6, vd_N, log_fn=log_fn)
        ecrire_cellule(ws_d, d_row_1, 7, vd_N1, log_fn=log_fn)
        nb_ok += 1

    log_fn(f"    ✅ NOTE 34 : {nb_ok} lignes copiées, {nb_skip} vides ignorées")


# ─────────────────────────────────────────────────────────────────────────────
# BILAN
# ─────────────────────────────────────────────────────────────────────────────

def mapper_bilan(ohada: dict, wb_dgi_com, log_fn, journal_appariement=None):
    log_fn("  → BILAN")
    rows_o = ohada.get("BILAN", [])
    ws_d = get_sheet(wb_dgi_com, "BILAN")
    if not rows_o or not ws_d:
        log_fn("    ⚠️  BILAN introuvable")
        return

    # ACTIF OHADA : REF=col0, LBL=col1, BRUT=col3, AMORT=col4, N=col5, N1=col6
    # ACTIF DGI   : REF=col0, LBL=col1, BRUT=col5, AMORT=col6, N=col7, N1=col8
    idx_ref_a, idx_lbl_a = construire_index(rows_o, 0, 1, None, 5, 6, 9)

    # PASSIF OHADA : REF=col7, LBL=col8, N=col10, N1=col11
    # PASSIF DGI   : REF=col9, LBL=col10, N=col12, N1=col13
    idx_ref_p, idx_lbl_p = construire_index(rows_o, 7, 8, None, 10, 11, 9)

    nb_ok = 0
    last_row = ws_d.UsedRange.Rows.Count

    for d_r in range(11, last_row + 1):
        # --- ACTIF ---
        ref_a = normaliser(ws_d.Cells(d_r, 1).Value)
        lbl_a = normaliser(ws_d.Cells(d_r, 2).Value)
        entry_a, methode_a, score_a = chercher_entry(ref_a, lbl_a, idx_ref_a, idx_lbl_a)
        if entry_a:
            # BRUT et AMORT depuis l'index actif OHADA (cols 3 et 4)
            o_r = next((i for i, r in enumerate(rows_o)
                        if normaliser(val(rows_o, i, 0)) == ref_a), None)
            if o_r is not None:
                brut  = val(rows_o, o_r, 3)
                amort = val(rows_o, o_r, 4)
                ecrire_cellule(ws_d, d_r, 6, brut, log_fn=log_fn)
                ecrire_cellule(ws_d, d_r, 7, amort, log_fn=log_fn)
            ecrire_cellule(ws_d, d_r, 8, entry_a['N'], log_fn=log_fn)
            ecrire_cellule(ws_d, d_r, 9, entry_a['N1'], log_fn=log_fn)
            nb_ok += 1
            if journal_appariement is not None:
                note_a = ws_d.Cells(d_r, 5).Value  # colonne "NOTE" actif du template DGI
                journal_appariement.append(_appariement_depuis_match(
                    "BILAN", d_r, ref_a, lbl_a, methode_a, score_a, entry_a,
                    note_ref=note_a,
                ))

        # --- PASSIF ---
        ref_p = normaliser(ws_d.Cells(d_r, 10).Value)
        lbl_p = normaliser(ws_d.Cells(d_r, 11).Value)
        entry_p, methode_p, score_p = chercher_entry(ref_p, lbl_p, idx_ref_p, idx_lbl_p)
        if entry_p:
            ecrire_cellule(ws_d, d_r, 13, entry_p['N'], log_fn=log_fn)
            ecrire_cellule(ws_d, d_r, 14, entry_p['N1'], log_fn=log_fn)
            nb_ok += 1
            if journal_appariement is not None:
                note_p = ws_d.Cells(d_r, 12).Value  # colonne "NOTE" passif du template DGI
                journal_appariement.append(_appariement_depuis_match(
                    "BILAN", d_r, ref_p, lbl_p, methode_p, score_p, entry_p,
                    note_ref=note_p,
                ))

    log_fn(f"    ✅ BILAN : {nb_ok} entrées copiées")


# ─────────────────────────────────────────────────────────────────────────────
# NOTES GÉNÉRIQUES (mapping configurable)
# ─────────────────────────────────────────────────────────────────────────────

# Configuration : (nom_ohada, nom_dgi, o_col_ref, o_col_lbl, o_col_signe,
#                  o_col_N, o_col_N1, o_row_debut,
#                  d_col_ref, d_col_lbl, d_col_signe, d_col_N, d_col_N1, d_row_debut)
NOTES_CONFIG = [
    # (nom_ohada, nom_dgi, o_col_lbl, o_col_N, o_col_N1, o_row_debut,
    #  d_col_lbl, d_col_N, d_col_N1, d_row_debut)
    # NOTE 1  : dettes garanties — OHADA lbl=col0, montant=col2 → DGI lbl=col0, montant=col5
    ("NOTE 1","NOTE 1",           0,2,None,11,  0,5,None,9),
    # NOTE 2  : texte fixe standard SYSCOHADA — écrit automatiquement
    ("NOTE 3A","NOTE 3A",       0,1,2,11,   0,3,4,10),  # OHADA dès L11 (ok)
    ("NOTE 3B","NOTE 3B",       0,1,2,9,    0,4,5,10),  # OHADA dès L10 (ok)
    ("NOTE 3C","NOTE 3C",       0,1,2,14,    0,3,4,10),  # OHADA dès L10 (ok)
    # NOTE 3D : Plus-values de cession d'immobilisations 
    # NOTE 3E : Information sur les réévaluations
    ("NOTE 4","NOTE 4",         0,1,2,12,  0,5,6,8),
    ("NOTE 5","NOTE 5",         0,2,3,13,  0,4,6,7),
    ("NOTE 6","NOTE 6",         0,1,2,11,  0,4,6,8),
    ("NOTE 7","NOTE 7",         0,1,2,11,  0,4,5,8),
    ("NOTE 8","NOTE 8",         0,1,2,13,  0,4,5,8),
    # NOTE 8A laissée vide intentionnellement (conformité DGI)
    ("NOTE 9","NOTE 9",         0,1,2,9,   0,4,6,8),
    ("NOTE 10","NOTE 10",       0,1,2,9,   0,4,6,8),
    ("NOTE 11","NOTE 11",       1,2,3,11,  0,4,6,8),
    # NOTE 12 : Ecart de convertion
    # NOTE 13 : tableau actionnaires — pas de colonnes numériques standard
    ("NOTE 14","NOTE 14",       1,2,3,9,   0,5,6,8),
    ("NOTE 15A","NOTE 15A",     0,2,3,9,   0,4,5,8),
    ("NOTES 15B","NOTE 15B",    0,2,3,9,   0,6,7,8),
    ("NOTE 16A","NOTE 16A",     0,1,2,9,   0,4,5,8),
    ("NOTE 16B","NOTE 16B",     0,1,2,10,   0,7,8,8),
    ("NOTE 16B bis","NOTE 16B BIS",0,1,2,11, 0,7,8,8),
    ("NOTE 16C","NOTE 16C",     0,1,2,12,   0,6,7,8),
    ("NOTE 17","NOTE 17",       0,1,2,9,   0,5,6,8),
    ("NOTE 18","NOTE 18",       0,1,2,9,   0,4,5,8),
    ("NOTE 19","NOTE 19",       0,1,2,8,   0,4,5,8),
    ("NOTE 20","NOTE 20",       0,1,2,10,   0,5,6,8),
    ("NOTE 21","NOTE 21",       0,1,2,12,  0,5,6,8),
    ("NOTE 22","NOTE 22",       0,1,2,10,  0,5,6,8), 
    ("NOTE 23","NOTE 23",       0,1,2,9,   0,5,6,8),
    ("NOTE 24","NOTE 24",       0,1,2,9,   0,5,6,8),  
    ("NOTE 25","NOTE 25",       0,1,2,10,  0,6,7,8), 
    ("NOTE 26","NOTE 26",       0,1,2,9,   0,5,6,8),
    ("NOTE 27A","NOTE 27A",     0,1,2,10,  0,5,6,8),
    # NOTE 27B : effectifs — OHADA lbl=col1, M=col2, F=col3 → DGI lbl=col1, M=col4, F=col5
    # NOTE 28 : provisions — OHADA lbl=col0, N=col1, N1=col5 → DGI lbl=col0, N=col4, N1=col8
    ("NOTE 28","NOTE 28",       0,1,5,11,  0,4,8,10),
    ("NOTE 29","NOTE 29",       0,1,2,9,   0,5,6,8),
    ("NOTE 30","NOTE 30",       0,1,2,9,   0,5,6,8),
    ("NOTE 31","NOTE 31",       0,1,2,9,   0,6,7,8),
    # NOTE 32 : Production de l'exercice
    # NOTE 33 : Achat destiné à la production
]


def mapper_note2(wb_dgi_com, log_fn):
    """NOTE 2 : texte fixe réglementaire SYSCOHADA — identique pour toutes les entreprises."""
    ws = get_sheet(wb_dgi_com, "NOTE 2")
    if not ws:
        log_fn("  ⚠️  NOTE 2 absente")
        return
    textes = {
        9:  "Les états financiers sont établis en conformité avec le Système comptable OHADA et l'Acte uniforme relatif au droit comptable et à l'information financière",
        11: "Les états financiers ont été confectionnés dans le respect des postulats, des conventions et des règles d'évaluation édictées par le SYSCOHADA et l'Acte Uniforme.",
        13: "Respect de tous les postulats et conventions comptables sans aucune dérogation.",
        15: "Pas d'informations complémentaires relatives aux autres états financiers.",
    }
    for ligne, texte in textes.items():
        ecrire_cellule(ws, ligne, 1, texte, log_fn=log_fn)
    log_fn("  → NOTE 2 : texte fixe SYSCOHADA écrit")


def mapper_note8a_vide(wb_dgi_com, log_fn):
    """NOTE 8A : ne pas toucher — laisser vide pour éviter erreur DGI."""
    log_fn("  → NOTE 8A : ignorée (laissée vide pour conformité DGI)")


def mapper_toutes_notes(ohada: dict, wb_dgi_com, log_fn, journal_appariement=None):
    """
    Parcourt NOTES_CONFIG.
    Format de chaque tuple (10 valeurs) :
      (nom_ohada, nom_dgi,
       o_col_lbl, o_col_N, o_col_N1, o_row_debut,
       d_col_lbl, d_col_N, d_col_N1, d_row_debut)
    Les colonnes REF et SIGNE sont fixées à None (pas de REF dans les notes,
    signe déduit du préfixe libellé DGI).

    B1 FIX : charge le schéma DGI une fois et dérive max_row par onglet.
    """
    schema = charger_schema_dgi(log_fn)

    for cfg in NOTES_CONFIG:
        (nom_o, nom_d,
         o_col_lbl, o_col_N, o_col_N1, o_row_debut,
         d_col_lbl, d_col_N, d_col_N1, d_row_debut) = cfg

        rows_o = ohada.get(nom_o, [])
        ws_d = get_sheet(wb_dgi_com, nom_d)

        if not rows_o:
            log_fn(f"  ⚠️  {nom_o} : absent dans OHADA")
            continue
        if not ws_d:
            log_fn(f"  ⚠️  {nom_d} : absent dans DGI")
            continue

        max_row = obtenir_max_row_onglet(schema, nom_d)

        log_fn(f"  → {nom_o}" + (f" → {nom_d}" if nom_o != nom_d else ""))
        copier_feuille_generique(
            rows_o, ws_d,
            # source : pas de REF, pas de signe dédié dans les notes
            o_col_ref=None, o_col_lbl=o_col_lbl, o_col_signe=None,
            o_col_N=o_col_N, o_col_N1=o_col_N1, o_row_debut=o_row_debut,
            # destination : idem, signe lu depuis préfixe libellé DGI
            d_col_ref=None, d_col_lbl=d_col_lbl, d_col_signe=None,
            d_col_N=d_col_N, d_col_N1=d_col_N1, d_row_debut=d_row_debut,
            log_fn=log_fn, nom_feuille=nom_d, max_row=max_row,
            journal_appariement=journal_appariement,
        )


# ─────────────────────────────────────────────────────────────────────────────
# INFOS ENTREPRISE
# ─────────────────────────────────────────────────────────────────────────────

def formater_date_dgi(v):
    """
    Assure que la date est renvoyée comme une chaîne au format DD/MM/YYYY.
    L'utilisateur préfère ce format texte aux objets datetime pour Excel.
    """
    if v is None or v == "":
        return None
    
    dt_obj = None
    if isinstance(v, dt.datetime):
        dt_obj = v
    else:
        # Tenter de convertir si c'est une chaîne
        s = str(v).strip()
        if not s or s.lower() in ("néant", "neant", "none"):
            return None
        for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y'):
            try:
                dt_obj = dt.datetime.strptime(s, fmt)
                break
            except ValueError:
                continue
    
    if dt_obj:
        return dt_obj.strftime('%d/%m/%Y')
    return None

def remplir_infos_entreprise(wb_dgi_com, infos: dict, log_fn):
    """
    Remplit les cellules d'identification dans Export XML, GARDE, FICHE R1, R2, R3.
    Respecte strictement les types (Texte, Nombre, Date) pour éviter l'erreur 13.
    """
    log_fn("  → Infos entreprise")

    # Helper pour le format TEXTE
    def t(key): 
        val = str(infos.get(key, '')).strip()
        return val if val else None

    # Helper pour les NOMBRES (pour éviter erreur 13 sur calculs VBA)
    def n(key, default=None):
        val = str(infos.get(key, '')).strip()
        if not val or val.lower() in ('néant', 'neant', 'none'): return default
        try: 
            clean_val = val.replace(' ','').replace('\xa0','')
            return float(clean_val)
        except: 
            return default

    ifu = infos.get('ifu', '').strip()
    ifu_txt = ifu if ifu else None
    
    # Objets Dates réels (Excel/VBA préfèrent souvent les objets Date pour les macros)
    date_sig     = formater_date_dgi(infos.get('date_signature'))
    date_ex_clos = formater_date_dgi(infos.get('date_ex_clos'))
    date_ex_du   = formater_date_dgi(infos.get('date_ex_du'))
    date_ex_au   = formater_date_dgi(infos.get('date_ex_au'))
    date_arrete  = formater_date_dgi(infos.get('date_arrete'))

    # Année pour Export XML (extraction du JJ/MM/AAAA)
    annee_val = None
    if date_ex_au and len(date_ex_au) == 10: 
        annee_val = date_ex_au.split('/')[-1]
    elif date_ex_clos and len(date_ex_clos) == 10: 
        annee_val = date_ex_clos.split('/')[-1]

    # ── Export XML ────────────────────────────────────────────────────────────
    ws_xml = get_sheet(wb_dgi_com, "Export XML")
    if ws_xml:
        ecrire_cellule(ws_xml, 11, 7, ifu_txt, log_fn=log_fn)
        if annee_val: ecrire_cellule(ws_xml, 12, 7, str(annee_val), log_fn=log_fn)

    # ── GARDE ────────────────────────────────────────────────────────────────
    ws_g = get_sheet(wb_dgi_com, "GARDE")
    if ws_g:
        ecrire_cellule(ws_g,  9, 4, t('centre_depot'), log_fn=log_fn)
        ecrire_cellule(ws_g, 17, 5, date_ex_clos, log_fn=log_fn)
        ecrire_cellule(ws_g, 22, 4, t('denomination'), log_fn=log_fn)
        ecrire_cellule(ws_g, 26, 3, t('sigle'), log_fn=log_fn)
        ecrire_cellule(ws_g, 28, 3, t('adresse'), log_fn=log_fn)
        ecrire_cellule(ws_g, 30, 4, ifu_txt, log_fn=log_fn)

    # ── FICHE R1 ─────────────────────────────────────────────────────────────
    ws_r1 = get_sheet(wb_dgi_com, "FICHE R1")
    if ws_r1:
        # En-tête
        ecrire_cellule(ws_r1,  5, 21, int(n('duree_mois', 12)), log_fn=log_fn)
        # ZA - Exercice
        ecrire_cellule(ws_r1,  8, 14, date_ex_du, log_fn=log_fn)
        ecrire_cellule(ws_r1,  8, 19, date_ex_au, log_fn=log_fn)
        # ZB - Arrêté
        ecrire_cellule(ws_r1, 10,  8, date_arrete, log_fn=log_fn)
        # ZC - Précédent
        ecrire_cellule(ws_r1, 12,  8, t('exercice_prec_clos'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 12, 21, int(n('duree_prec', 12)), log_fn=log_fn)
        # ZE - Juridique
        ecrire_cellule(ws_r1, 14,  3, t('greffe'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 14,  4, t('num_rc'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 14, 11, t('num_repertoire'), log_fn=log_fn)
        # ZF - IFU (Important)
        ecrire_cellule(ws_r1, 14, 19, ifu_txt, log_fn=log_fn)
        # ZG/ZH/ZI
        ecrire_cellule(ws_r1, 17,  3, t('num_caisse'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 17,  6, t('num_importateur'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 17, 17, t('code_activite'), log_fn=log_fn)
        # ZJ
        ecrire_cellule(ws_r1, 20,  3, t('denomination'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 20, 17, t('sigle'), log_fn=log_fn)
        # ZK
        ecrire_cellule(ws_r1, 23,  3, t('telephone'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 23,  5, t('email'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 23, 11, t('code_postal'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 23, 14, t('bp'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 23, 17, t('ville'), log_fn=log_fn)
        # ZL/ZM/ZN
        ecrire_cellule(ws_r1, 26,  3, t('adresse'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 29,  3, t('activite_desc'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 29, 16, n('ca_capacite_prod'), log_fn=log_fn) # Nombre
        # ZO - Contact
        ecrire_cellule(ws_r1, 32,  3, t('contact_nom'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 32,  5, t('contact_adr'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 32,  9, t('contact_tel'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 32, 11, t('contact_email'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 32, 19, t('contact_qualite'), log_fn=log_fn)
        # ZP - Comptable
        ecrire_cellule(ws_r1, 35,  3, t('comptable_nom'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 35,  5, t('comptable_adr'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 35, 11, t('comptable_tel'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 35, 15, t('comptable_email'), log_fn=log_fn)
        # ZS/ZT/ZU/ZV
        ecrire_cellule(ws_r1, 47, 17, t('approbation_ag'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 50,  3, t('signataire'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 53,  3, t('qualite_sign'), log_fn=log_fn)
        ecrire_cellule(ws_r1, 56,  3, date_sig, log_fn=log_fn)
        # ZW - Banques
        for i in range(1, 4):
            b_nom = infos.get(f'banque{i}_nom', '').strip()
            b_cpt = infos.get(f'banque{i}_cpt', '').strip()
            if b_nom or b_cpt:
                ecrire_cellule(ws_r1, 51 + i, 10, t(f'banque{i}_nom'), log_fn=log_fn)
                ecrire_cellule(ws_r1, 51 + i, 17, t(f'banque{i}_cpt'), log_fn=log_fn)

    # ── FICHE R2 ─────────────────────────────────────────────────────────────
    ws_r2 = get_sheet(wb_dgi_com, "FICHE R2")
    if ws_r2:
        fj_code   = FORMES_JURIDIQUES_CODES.get(infos.get('forme_jur_code'), infos.get('forme_jur_code'))
        rf_code   = REGIMES_FISCAUX_CODES.get(infos.get('regime_code'), infos.get('regime_code'))
        pays_code = PAYS_CODES.get(infos.get('pays_siege_code'), infos.get('pays_siege_code'))
        act_code  = CODES_ACTIVITE_MAP.get(infos.get('code_activite_r2'), infos.get('code_activite_r2'))
        
        # Formatage avec zéro initial si c'est un chiffre seul (ex: '1' -> '01')
        # Règle : Seuls la Forme Juridique et le Pays du Siège
        # doivent avoir un format à 2 chiffres avec un 0 initial forcé par "'"
        def fmt_strict_code2(v):
            if v is None: return None
            s = str(v).strip()
            if not s: return None
            # Si c'est numérique et < 10, on renvoie "'01", "'02", etc.
            if s.isdigit() and len(s) == 1:
                return "'0" + s
            # Si c'est déjà un code à 2 chiffres commençant par 0, on force l'apostrophe
            if len(s) == 2 and s.startswith('0'):
                return "'" + s
            return s

        ecrire_cellule(ws_r2,  9, 17, fmt_strict_code2(fj_code), log_fn=log_fn)
        # Régime Fiscal : Pas de 0 initial (ex: "1", "2")
        ecrire_cellule(ws_r2, 11, 17, rf_code, log_fn=log_fn)
        ecrire_cellule(ws_r2, 11, 23, t('type_controle'), log_fn=log_fn)
        ecrire_cellule(ws_r2, 13, 17, fmt_strict_code2(pays_code), log_fn=log_fn)
        
        ecrire_cellule(ws_r2, 15, 17, int(n('nb_etablissements', 0)), log_fn=log_fn)
        ecrire_cellule(ws_r2, 17, 17, int(n('nb_etab_compta', 0)), log_fn=log_fn)
        ecrire_cellule(ws_r2, 20, 17, int(n('premiere_annee', 0)), log_fn=log_fn)
        
        ecrire_cellule(ws_r2, 28,  1, t('activite_desc_r2') or t('activite_desc'), log_fn=log_fn)
        ecrire_cellule(ws_r2, 28, 16, str(act_code) if act_code else None, log_fn=log_fn)
        ecrire_cellule(ws_r2, 28, 25, n('ca_activite'), log_fn=log_fn)

    # ── FICHE R3 ─────────────────────────────────────────────────────────────
    ws_r3 = get_sheet(wb_dgi_com, "FICHE R3")
    if ws_r3:
        # Dirigeant
        ecrire_cellule(ws_r3, 11, 1, t('dir_nom'), log_fn=log_fn)
        ecrire_cellule(ws_r3, 11, 3, t('dir_nat'), log_fn=log_fn)
        ecrire_cellule(ws_r3, 11, 5, t('dir_qual'), log_fn=log_fn)
        ecrire_cellule(ws_r3, 11, 6, str(infos.get('dir_ifu', '')).strip() if infos.get('dir_ifu') else None, log_fn=log_fn)
        ecrire_cellule(ws_r3, 11, 8, t('dir_adr'), log_fn=log_fn)
        # Conseil d'Administration
        ecrire_cellule(ws_r3, 17, 1, t('ca1_nom'), log_fn=log_fn)
        ecrire_cellule(ws_r3, 17, 5, t('ca1_qual'), log_fn=log_fn)
        ecrire_cellule(ws_r3, 17, 6, t('ca1_str'), log_fn=log_fn)
        ecrire_cellule(ws_r3, 17, 7, t('ca1_adr'), log_fn=log_fn)

    log_fn("    ✅ Infos entreprise remplies")


# ─────────────────────────────────────────────────────────────────────────────
# CONTRÔLE PRÉVENTIF — DOSSIER D'ENREGISTREMENT EXCEL PAR DÉFAUT
# ─────────────────────────────────────────────────────────────────────────────
# Fonction autonome, PAS appelée depuis run_import() ni depuis l'IHM pour
# l'instant (même prudence que les contrôles Sprint 3 avant leur branchement :
# écrite et testable isolément d'abord). Diagnostiquée le 2026-08-29 : le
# bouton "Générer XML" du template DGI (macro VBA fournie par la DGI, hors de
# notre code) enregistre le XML dans Application.DefaultFilePath — un réglage
# Excel global à l'application, indépendant du classeur ouvert. Si ce dossier
# n'existe plus sur la machine, la macro plante avec une erreur technique
# (-2147024893 / chemin d'accès introuvable) que l'utilisateur voit dans
# Excel, après la fermeture de notre application — donc invisible pour nous.
# Détail complet du diagnostic : PLAN_PRODUCTION.md.

def controler_dossier_enregistrement_excel() -> dict:
    """
    Vérifie qu'Application.DefaultFilePath (le dossier d'enregistrement par
    défaut d'Excel) existe réellement sur la machine.

    Retourne {'ok': bool, 'dossier': str, 'message': str}. 'message' est un
    texte prêt à afficher à l'utilisateur final si 'ok' est False — sans
    jargon technique (pas de code d'erreur, pas de nom de macro).
    """
    if not HAS_WIN32:
        return {'ok': True, 'dossier': '', 'message': ''}

    pythoncom.CoInitialize()
    xl = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        dossier = xl.DefaultFilePath
    finally:
        if xl is not None:
            xl.Quit()

    if os.path.isdir(dossier):
        return {'ok': True, 'dossier': dossier, 'message': ''}

    return {
        'ok': False,
        'dossier': dossier,
        'message': (
            "Avant de générer le XML dans Excel, vérifiez que votre "
            "dossier d'enregistrement par défaut existe : dans Excel, "
            "allez dans Fichier > Options > Enregistrement, et assurez-"
            "vous que le champ « Emplacement de fichier local par défaut » "
            "pointe vers un dossier qui existe bien sur votre ordinateur "
            "(par exemple votre dossier Documents)."
        ),
    }


# ─────────────────────────────────────────────────────────────────────────────
# VÉRIFICATION DE COHÉRENCE
# ─────────────────────────────────────────────────────────────────────────────

def verifier_coherence(ohada: dict, wb_dgi_com, log_fn):
    log_fn("\n── Vérifications de cohérence ──────────────────────────")
    rows_res = ohada.get("RESULTAT", [])
    rows_tft = ohada.get("TFT", [])
    rows_bil = ohada.get("BILAN", [])

    def cell_dgi(feuille, row, col):
        ws = get_sheet(wb_dgi_com, feuille)
        if ws:
            v = ws.Cells(row, col).Value
            return float(v) if v is not None else 0.0
        return 0.0

    checks = [
        # (description, valeur_dgi_feuille, row, col, valeur_ohada_rows, row_0, col_0)
        ("Bilan — Total Actif Net DGI = OHADA",
         "BILAN", 39, 8, "BILAN", 38, 5),
        ("Résultat Net DGI = OHADA",
         "RESULTAT", 52, 9, "RESULTAT", 49, 4),
        ("TFT — ZH DGI = OHADA",
         "TFT", 40, 9, "TFT", 40, 7),
    ]

    for desc, feuille_d, row_d, col_d, cle_o, row_o, col_o in checks:
        v_dgi  = cell_dgi(feuille_d, row_d, col_d)
        v_ohada = num(ohada.get(cle_o, []), row_o, col_o)
        ok = abs(abs(v_dgi) - abs(v_ohada)) < 2
        icon = "✅" if ok else "❌"
        log_fn(f"  {icon}  {desc}")
        log_fn(f"       DGI={v_dgi:,.0f}  OHADA={v_ohada:,.0f}")

    # Bilan équilibré (Actif = Passif)
    actif  = cell_dgi("BILAN", 39, 8)
    passif = cell_dgi("BILAN", 39, 13)
    ok = abs(actif - passif) < 2
    icon = "✅" if ok else "❌"
    log_fn(f"  {icon}  Bilan équilibré  Actif={actif:,.0f}  Passif={passif:,.0f}")


def verifier_notes_resultat(ohada: dict, wb_dgi_com, log_fn):
    from difflib import get_close_matches, SequenceMatcher
    """
    Vérification croisée RESULTAT col H ↔ Notes DGI.

    La colonne H du RESULTAT indique le numéro de note pour chaque ligne.
    Ex: ligne TA (Ventes marchandises) → H=21 → NOTE 21.

    Pour chaque correspondance trouvée :
    1. Chercher dans la NOTE DGI le libellé qui ressemble au libellé OHADA.
    2. Si la cellule N ou N-1 de cette ligne est vide et non-formule → écrire.
    3. Logger le résultat.
    """
    log_fn("\n── Vérification croisée RESULTAT ↔ Notes ───────────────")

    ws_res = get_sheet(wb_dgi_com, "RESULTAT")
    if not ws_res:
        log_fn("  ⚠️  Feuille RESULTAT introuvable")
        return

    rows_res_ohada = ohada.get("RESULTAT", [])
    # Construire index OHADA RESULTAT : libellé normalisé → (val_N, val_N1)
    idx_ohada_res = {}
    for row in rows_res_ohada[8:]:
        lbl = normaliser(row[1] if len(row) > 1 else None)
        n   = row[4] if len(row) > 4 else None
        n1  = row[5] if len(row) > 5 else None
        if lbl and len(lbl) > 3:
            idx_ohada_res[lbl] = (n, n1)

    nb_ok = nb_miss = nb_ecrit = 0
    last_row = ws_res.UsedRange.Rows.Count

    for d_r in range(11, last_row + 1):
        # Lire le numéro de note en colonne H (=8)
        note_val = ws_res.Cells(d_r, 8).Value
        if note_val is None:
            continue

        # Convertir en entier (peut être float comme 21.0)
        try:
            note_num = int(float(note_val))
        except (ValueError, TypeError):
            continue
        if note_num <= 0:
            continue

        # Lire le libellé DGI RESULTAT pour cette ligne (col B=2)
        lbl_res_dgi_raw = ws_res.Cells(d_r, 2).Value
        lbl_res_dgi = normaliser(lbl_res_dgi_raw)
        if not lbl_res_dgi:
            continue

        # Valeurs actuelles dans le DGI (col I=9 et J=10)
        val_n_dgi  = ws_res.Cells(d_r, 9).Value
        val_n1_dgi = ws_res.Cells(d_r, 10).Value

        # Chercher la note DGI correspondante
        note_name = f"NOTE {note_num}"
        ws_note = get_sheet(wb_dgi_com, note_name)
        if not ws_note:
            nb_miss += 1
            continue

        nb_ok += 1
        # Vérifier si les valeurs sont déjà correctes
        # en cherchant dans la note le total correspondant

        # Chercher dans la note DGI le libellé proche de lbl_res_dgi
        # et du libellé OHADA correspondant
        note_last_row = ws_note.UsedRange.Rows.Count
        best_row_note = None
        best_score = 0.0

        for n_r in range(1, note_last_row + 1):
            lbl_note_raw = ws_note.Cells(n_r, 1).Value  # libellé en col A
            lbl_note = normaliser(lbl_note_raw)
            if not lbl_note or len(lbl_note) < 3:
                continue
            # Calculer similarité avec le libellé RESULTAT
            score = SequenceMatcher(None, lbl_res_dgi, lbl_note).ratio()
            if score > best_score and score >= 0.55:
                best_score = score
                best_row_note = n_r

        if best_row_note is None:
            # Essayer aussi avec les libellés de l'index OHADA
            matches_o = get_close_matches(lbl_res_dgi, idx_ohada_res.keys(), n=1, cutoff=0.60)
            if matches_o:
                ohada_val_n, ohada_val_n1 = idx_ohada_res[matches_o[0]]
                # Chercher dans la note le libellé proche du libellé OHADA
                for n_r in range(1, note_last_row + 1):
                    lbl_note = normaliser(ws_note.Cells(n_r, 1).Value)
                    if not lbl_note: continue
                    score = SequenceMatcher(None, matches_o[0], lbl_note).ratio()
                    if score > best_score and score >= 0.55:
                        best_score = score
                        best_row_note = n_r

        if best_row_note is None:
            log_fn(f"  ⚠️  {note_name} : libellé '{lbl_res_dgi[:30]}' non trouvé dans la note")
            continue

        # Chercher la colonne N et N-1 dans la note (pas formule, pas vide)
        # On cherche dans les 15 premières colonnes
        col_n_note  = None
        col_n1_note = None
        for c in range(1, 16):
            try:
                if ws_note.Cells(best_row_note, c).HasFormula:
                    continue
                v = ws_note.Cells(best_row_note, c).Value
                if isinstance(v, (int, float)) and v != 0:
                    if col_n_note is None:
                        col_n_note = c
                    elif col_n1_note is None:
                        col_n1_note = c
                        break
            except Exception:
                continue

        # Valeur OHADA correspondante
        ohada_match = get_close_matches(lbl_res_dgi, idx_ohada_res.keys(), n=1, cutoff=0.55)
        if not ohada_match:
            continue

        ohada_val_n, ohada_val_n1 = idx_ohada_res[ohada_match[0]]

        # Vérifier si le DGI est déjà correct
        if val_n_dgi is not None and abs(float(val_n_dgi or 0) - abs(float(ohada_val_n or 0))) < 2:
            log_fn(f"  ✅ {note_name} L{d_r} '{lbl_res_dgi[:25]}' → déjà correct")
            continue

        # Écrire dans la note si la cellule est vide / pas formule
        if col_n_note:
            try:
                cell_n = ws_note.Cells(best_row_note, col_n_note)
                if not cell_n.HasFormula:
                    old_v = cell_n.Value
                    if old_v is None or old_v == 0:
                        cell_n.Value = ohada_val_n
                        nb_ecrit += 1
                        log_fn(f"  ✏️  {note_name} L{best_row_note} col{col_n_note} ← {ohada_val_n:,.0f}")
            except Exception:
                pass
        if col_n1_note and ohada_val_n1 is not None:
            try:
                cell_n1 = ws_note.Cells(best_row_note, col_n1_note)
                if not cell_n1.HasFormula and (cell_n1.Value is None or cell_n1.Value == 0):
                    cell_n1.Value = ohada_val_n1
            except Exception:
                pass

    log_fn(f"  → {nb_ok} notes vérifiées, {nb_ecrit} valeurs écrites, {nb_miss} notes introuvables")


# ─────────────────────────────────────────────────────────────────────────────
# MOTEUR PRINCIPAL
# ─────────────────────────────────────────────────────────────────────────────

def run_import(path_ohada: str, path_dgi: str, path_out: str,
               infos: dict, faire_backup: bool,
               faire_entreprise: bool, faire_financier: bool,
               log_fn=print, progress_fn=None):

    def _progress(etape: int, libelle: str):
        if progress_fn:
            try:
                progress_fn(etape, libelle)
            except Exception:
                pass

    resultat = {'succes': True, 'message': None}

    if not HAS_WIN32 or not HAS_OPENPYXL:
        raise RuntimeError("Installez : pip install pywin32 openpyxl")

    # 1. Backup — une seule version, écrasée à chaque import (décidé le
    # 2026-08-25 : un nom horodaté par lancement accumulait un fichier par
    # import, ce qui encombrait le dossier ; d'autant plus vrai maintenant
    # que la sauvegarde est toujours active, sans case à décocher.
    if faire_backup:
        bak = path_dgi.replace('.xlsm', '_BACKUP.xlsm')
        shutil.copy2(path_dgi, bak)
        log_fn(f"✅ Sauvegarde : {os.path.basename(bak)}")

    # 2. Lecture OHADA (openpyxl, rapide)
    log_fn("\nLecture OHADA…")
    ohada = lire_ohada(path_ohada)
    log_fn(f"  {len(ohada)} feuilles lues")

    # 3. Ouverture DGI via Excel COM
    log_fn("Ouverture Excel…")
    pythoncom.CoInitialize()
    xl = None
    wb = None
    excel_pid = None
    try:
        # Utiliser DispatchEx pour forcer une nouvelle instance isolée d'Excel
        # Cela évite les conflits avec d'autres fenêtres Excel ouvertes.
        import win32com.client
        xl = win32com.client.DispatchEx("Excel.Application")

        # Sécurité : force la désactivation de toute macro à l'ouverture
        # programmatique du classeur DGI (msoAutomationSecurityForceDisable = 3,
        # MsoAutomationSecurity enum — learn.microsoft.com/office/vba/api/office.msoautomationsecurity)
        try:
            xl.AutomationSecurity = 3
        except Exception as e:
            log_fn(f"  ⚠️  [SECURITE] Impossible de forcer la désactivation des macros : {e}")

        # Récupération du PID d'Excel pour terminaison de secours si nécessaire
        try:
            hwnd = getattr(xl, "Hwnd", None)
            if hwnd:
                import win32process
                _, excel_pid = win32process.GetWindowThreadProcessId(int(hwnd))
        except Exception:
            excel_pid = None

        try:
            xl.Visible = False
            xl.DisplayAlerts = False
            xl.ScreenUpdating = False
        except Exception:
            pass
            
        wb = xl.Workbooks.Open(os.path.abspath(path_dgi))
        log_fn("  ✅ Fichiers ouverts")

        # 4. Infos entreprise
        _progress(1, "Infos entreprise")
        if faire_entreprise:
            log_fn("\n── Informations entreprise ──")
            remplir_infos_entreprise(wb, infos, log_fn)

        # 5. Données financières
        _progress(2, "Données financières")
        # Journal d'appariement (Sprint 3 Phase 2) : matière pour le futur
        # contrôle NOTE ↔ ligne référente (controles.py). Local à cet
        # appel pour l'instant — pas encore retourné ni consommé, le
        # branchement jusqu'au rapport d'audit est une étape ultérieure.
        journal_appariement = []
        if faire_financier:
            log_fn("\n── Données financières ──────")
            mapper_bilan(ohada, wb, log_fn, journal_appariement=journal_appariement)
            mapper_resultat(ohada, wb, log_fn, journal_appariement=journal_appariement)
            mapper_tft(ohada, wb, log_fn, journal_appariement=journal_appariement)
            mapper_note34(ohada, wb, log_fn)
            mapper_note2(wb, log_fn)
            mapper_toutes_notes(ohada, wb, log_fn, journal_appariement=journal_appariement)

        # 6. Vérifications — résultats toujours informatifs (log), jamais bloquants
        _progress(3, "Vérifications")
        try:
            verifier_coherence(ohada, wb, log_fn)
        except Exception as e:
            log_fn(f"  ⚠️  Vérification de cohérence interrompue (non bloquant) : {e}")
        try:
            verifier_notes_resultat(ohada, wb, log_fn)
        except Exception as e:
            log_fn(f"  ⚠️  Vérification croisée notes interrompue (non bloquant) : {e}")

        # 7. Sauvegarde
        _progress(4, "Sauvegarde")
        log_fn(f"\nSauvegarde → {os.path.basename(path_out)}")
        try:
            wb.SaveAs(os.path.abspath(path_out), FileFormat=52)
            log_fn(f"✅ Fichier généré : {path_out}")
        except Exception as e:
            log_fn(f"  ❌ ÉCHEC DE LA SAUVEGARDE : Impossible d'enregistrer le fichier sous '{path_out}' ({e}).")
            log_fn("  ⚠️  Le fichier de sortie n'a PAS été créé. Le fichier modèle source est conservé intact.")
            resultat = {'succes': False, 'message': f"Écriture impossible : {e}"}
        wb.Close(False)

    finally:
        import gc
        # Libérer le proxy COM du classeur AVANT xl.Quit() (bonne hygiène
        # COM : ne jamais garder de référence à un sous-objet après avoir
        # demandé la fermeture de son parent). gc.collect() force la
        # finalisation immédiate même si une future modification introduit
        # un cycle de références.
        #
        # NOTE (investigation 2026-08-20) : ceci NE supprime PAS le
        # "Windows fatal exception: code 0x80010108/0x800706ba" qui peut
        # apparaître dans stderr sur del xl / CoUninitialize() après un
        # import réussi. Diagnostic exhaustif (repro isolés, pywin32 312 /
        # Python 3.14.6) : le fault se reproduit même en confirmant via
        # l'OS (tasklist) que le process Excel est bel et bien terminé
        # (Quit() normal ou terminaison forcée) AVANT de relâcher le
        # dernier proxy Python — donc pas un problème d'ordre de
        # libération ni de timing côté application, mais très probablement
        # une incompatibilité bas niveau pythoncom/pywin32 avec cette
        # version de Python lors du teardown de l'apartment COM. Ce n'est
        # jamais une exception Python catchable (le try/except ci-dessous
        # ne l'attrape pas), et ça n'affecte jamais le résultat : run_import()
        # retourne toujours succes=True, le fichier de sortie est correct,
        # aucun process Excel ne survit. Ne pas essayer de le supprimer par
        # de l'attente (WaitForSingleObject) ou de la terminaison forcée
        # préventive : testé, inefficace, et ça ajoute de la latence pour
        # rien. Confirmé invisible en usage réel : lancé hors pytest, sans
        # faulthandler.enable() (conditions de la GUI, dont le callback de
        # log écrit dans un widget Tk, jamais sur la console), stderr est
        # vide et l'import se termine normalement pour l'utilisateur.
        # Bug pywin32 connu de longue date, cause racine jamais identifiée :
        # https://github.com/mhammond/pywin32/issues/1761
        # Voir PLAN_PRODUCTION.md pour le détail du diagnostic.
        if wb is not None:
            try:
                del wb
            except Exception:
                pass
            gc.collect()
        if xl:
            try:
                xl.ScreenUpdating = True
            except Exception:
                pass
            try:
                xl.DisplayAlerts = True
            except Exception:
                pass
            try:
                xl.Quit()
            except Exception as e:
                log_fn(f"  ⚠️  [B7] Échec xl.Quit() : {e}")
                # Tentative de terminaison forcée du processus Excel via son PID
                if excel_pid:
                    log_fn(f"  ⚠️  [B7] Tentative de terminaison forcée du processus Excel (PID {excel_pid})…")
                    forced_ok = False
                    try:
                        import win32api, win32con
                        handle = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, int(excel_pid))
                        if handle:
                            win32api.TerminateProcess(handle, -1)
                            win32api.CloseHandle(handle)
                            forced_ok = True
                    except Exception:
                        try:
                            import ctypes
                            PROCESS_TERMINATE = 0x0001
                            handle = ctypes.windll.kernel32.OpenProcess(PROCESS_TERMINATE, False, int(excel_pid))
                            if handle:
                                res = ctypes.windll.kernel32.TerminateProcess(handle, 1)
                                ctypes.windll.kernel32.CloseHandle(handle)
                                if res != 0:
                                    forced_ok = True
                        except Exception:
                            forced_ok = False

                    if forced_ok:
                        log_fn(f"  ✅ [B7] Processus Excel (PID {excel_pid}) terminé de force avec succès.")
                    else:
                        log_fn(f"  ❌ [B7] Échec de la terminaison forcée du processus Excel (PID {excel_pid}).")
                        log_fn("  ⚠️  Veuillez fermer le processus Excel manuellement via le Gestionnaire des tâches.")
                else:
                    log_fn("  ⚠️  [B7] PID Excel non disponible pour la terminaison forcée. Veuillez fermer Excel manuellement si nécessaire.")
            try:
                del xl
            except Exception:
                pass
        gc.collect()
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    return resultat


# ─────────────────────────────────────────────────────────────────────────────
# INTERFACE GRAPHIQUE
# ─────────────────────────────────────────────────────────────────────────────

CENTRES_DEPOT = [
    "CIME ATLANTIQUE","CIPE 1 ABOMEY-CALAVI","CIPE 2 ABOMEY-CALAVI",
    "CIPE 3 ABOMEY-CALAVI","CIPE ALLADA","CIPE OUIDAH","CIPE 1 AKPAKPA",
    "CIPE 2 CHAMPS DE FOIRE","CIPE 3 St MICHEL","CIPE 2 AGLA","CIPE POBÈ",
    "CIPE SÈMÈ-PODJI","CIPE 1 PORTO-NOVO","CIPE 2 PORTO-NOVO","CIME OUÉMÉ-PLATEAU",
    "CIPE AZOVÈ","CIPE COMÈ","CIPE LOKOSSA","CIPE COVÈ","CIPE ABOMEY","CIPE BOHICON",
    "CIME ZOU-COLLINES","CIPE SAVÈ","CIPE SAVALOU","CIPE DASSA-ZOUNMÈ","CIPE MALANVILLE",
    "CIPE BANIKOARA","CIPE KANDI","CIPE N'DALI","CIPE NIKKI","CIPE BEMBÈRÈKÈ","CIPE 1 PARAKOU",
    "CIPE 2 PARAKOU","CIPE NATITINGOU","CIPE TANGUIÉTA","CIPE DJOUGOU","CIME GORGOU-ALIBORI"
]
# ── Listes déroulantes FICHE R2 (codes NOTE 36) ──────────────────────────────
FORMES_JURIDIQUES_LABELS = [
    "SA à participation publique (00)",
    "Société Anonyme SA (01)",
    "Société par Actions Simplifiée SAS (02)",
    "SARL (03)",
    "Société en Commandite Simple SCS (04)",
    "Société en Nom Collectif SNC (05)",
    "Société en Participation SP (06)",
    "GIE (07)",
    "Association (08)",
    "Autre forme juridique (09)",
]
FORMES_JURIDIQUES_CODES = {
    "SA à participation publique (00)": "00",
    "Société Anonyme SA (01)":          "01",
    "Société par Actions Simplifiée SAS (02)": "02",
    "SARL (03)":                        "03",
    "Société en Commandite Simple SCS (04)": "04",
    "Société en Nom Collectif SNC (05)":"05",
    "Société en Participation SP (06)": "06",
    "GIE (07)":                         "07",
    "Association (08)":                 "08",
    "Autre forme juridique (09)":       "09",
}

REGIMES_FISCAUX_LABELS = [
    "Réel normal (1)",
    "Réel simplifié (2)",
    "Synthétique / TPS (3)",
    "Forfait (4)",
]
REGIMES_FISCAUX_CODES = {
    "Réel normal (1)":       "1",
    "Réel simplifié (2)":    "2",
    "Synthétique / TPS (3)": "3",
    "Forfait (4)":           "4",
}

PAYS_LABELS = [
    "Bénin (01)", "Burkina Faso (02)", "Côte d'Ivoire (03)", "Guinée Bissau (04)",
    "Mali (05)", "Niger (06)", "Sénégal (07)", "Togo (08)",
    "Cameroun (09)", "Centrafrique (10)", "Congo (11)", "Gabon (12)",
    "Guinée Équatoriale (13)", "Tchad (14)", "Comores (15)", "Guinée Conakry (16)",
    "Congo RDC (17)", "Afrique du Sud (20)", "Autres pays africains (21)",
    "Suisse (22)", "France (23)", "Autres pays UE (39)",
    "U.S.A. (40)", "Canada (41)", "Brésil (43)", "Autres pays américains (49)",
    "Chine (50)", "Inde (52)", "Liban (53)", "Autres pays asiatiques (59)",
    "Russie (60)", "Autres pays (99)",
]
PAYS_CODES = {label: label.split("(")[1].rstrip(")") for label in PAYS_LABELS}

TYPE_CONTROLE_LABELS = [
    "Entité sous contrôle public",
    "Entité sous contrôle privé national",
    "Entité sous contrôle privé étranger",
]

CODES_ACTIVITE = [
    ("001 001","Culture Céréalière"),("001 002","Culture de tubercules et plantains"),
    ("001 003","Culture de légumes"),("001 004","Culture de condiments"),
    ("001 005","Culture de fruits"),("001 006","Autres produits agriculture vivrière"),
    ("002 001","Culture de canne à sucre"),("002 002","Culture d'arachide d'huilerie"),
    ("002 003","Culture d'arachide de bouche"),("002 004","Culture de tabac"),
    ("002 005","Culture de coton"),("002 006","Culture de blé"),
    ("002 007","Culture de cacao"),("002 008","Culture de café"),
    ("002 009","Culture de banane d'exportation"),("002 010","Culture d'ananas d'exportation"),
    ("002 011","Autres cultures industrielles"),
    ("003 001","Elevage bovin"),("003 002","Elevage ovin, caprin, équin"),
    ("003 003","Elevage de volaille"),("003 004","Autres élevages"),("003 005","Chasse"),
    ("004 001","Sylviculture"),("004 002","Exploitation forestière"),
    ("005 001","Pêche de poisson"),("005 002","Autres pêches et aquaculture"),
    ("006 001","Extraction d'hydrocarbure"),("006 002","Extraction d'autres produits"),
    ("007 001","Production de viandes"),("007 002","Production de poisson"),
    ("008 000","Travail de grains et produits amylacés"),
    ("009 001","Transformation du café"),("009 002","Transformation du cacao"),
    ("010 001","Huiles brutes et tourteaux"),("010 002","Autres corps gras"),
    ("011 001","Fabrication de pains, biscuits et pâtisseries"),
    ("011 002","Fabrication de pâtes alimentaires"),("012 000","Industrie laitière"),
    ("013 001","Fabrication de sucre"),("013 002","Produits à base de fruits et légumes"),
    ("013 003","Autres produits alimentaires"),
    ("014 001","Brasseries et malteries"),("014 002","Autres boissons alcoolisées"),
    ("014 003","Boissons non alcoolisées et eaux minérales"),
    ("015 000","Industrie de Tabac"),("016 001","Industrie textiles"),
    ("016 002","Industrie de l'habillement"),
    ("017 001","Cuir et articles en cuir"),("017 002","Fabrication de chaussures"),
    ("018 001","Sciage, rabotage et imprégnation du bois"),
    ("018 002","Fabrication de panneaux en bois"),("018 003","Articles en bois assemblés"),
    ("019 001","Industrie du papier et cartons"),("019 002","Edition, imprimerie, reproduction"),
    ("020 000","Raffinage du pétrole"),("021 001","Industrie chimique"),
    ("021 002","Savons, détergents et produits d'entretien"),
    ("021 003","Produits agro-chimiques"),("021 004","Industries pharmaceutiques"),
    ("021 005","Autres produits chimiques"),
    ("022 001","Caoutchouc naturel"),("022 002","Industries de caoutchouc"),
    ("022 003","Matières plastiques"),("023 001","Industrie du verre"),
    ("023 002","Produits minéraux pour la construction"),
    ("023 003","Autres produits minéraux non métalliques"),
    ("024 001","Métallurgie"),("024 002","Travail des métaux"),
    ("025 001","Fabrication de machines et équipement"),
    ("025 002","Machines de bureaux"),("025 003","Appareils électriques"),
    ("026 001","Equipements audiovisuels et communication"),
    ("026 002","Instruments médicaux, optique et horlogerie"),
    ("027 001","Fabrication de véhicule routier"),
    ("027 002","Autres matériels de transport"),
    ("028 001","Fabrication de meubles"),("028 002","Industries diverses"),
    ("029 001","Production et distribution d'électricité"),
    ("029 002","Captage et distribution d'eau"),("029 003","Production de gaz"),
    ("030 001","Construction bâtiments et génie civil"),
    ("030 002","Travaux d'installation et de finition"),
    ("031 001","Commerce véhicules, accessoires et carburant"),
    ("031 002","Commerce produits agricoles bruts"),("031 003","Autres commerces"),
    ("032 001","Réparation véhicules automobile"),
    ("032 002","Réparation biens personnels et domestiques"),
    ("033 001","Hôtels"),("033 002","Bars et restaurants"),
    ("034 001","Transport ferroviaire"),("034 002","Transport routier"),
    ("034 003","Transport par eau"),("034 004","Transport aérien"),
    ("034 005","Services annexes de transport"),
    ("035 001","Postes"),("035 002","Télécommunication"),
    ("036 001","Intermédiation financière"),("036 002","Assurances"),
    ("036 003","Auxiliaires financiers et assurances"),
    ("037 001","Locations de biens immobiliers"),("037 002","Autres services immobiliers"),
    ("038 001","Locations sans opérateurs"),("038 002","Activités informatiques"),
    ("038 003","Services aux entités"),
    ("039 001","Administration générale"),("039 002","Services de prérogatives publiques"),
    ("039 003","Sécurité sociale obligatoire"),("040 000","Education"),
    ("041 001","Santé des hommes"),("041 002","Activités vétérinaires"),
    ("041 003","Action sociale"),
    ("042 001","Assainissement et gestion des déchets"),("042 002","Activités associatives"),
    ("042 003","Activités récréatives, culturelles et sportives"),
    ("042 004","Services personnels"),("042 005","Services domestiques"),
    ("043 000","Intermédiation financière indirectement mesurée"),
    ("044 000","Correction territoriale"),
]
CODES_ACTIVITE_LABELS = [f"{c} — {a}" for c,a in CODES_ACTIVITE]
CODES_ACTIVITE_MAP    = {f"{c} — {a}": c for c,a in CODES_ACTIVITE}

# Anciens (gardés pour compatibilité si besoin)
FORMES_JURIDIQUES = [l for l in FORMES_JURIDIQUES_LABELS]
REGIMES_FISCAUX   = [l for l in REGIMES_FISCAUX_LABELS]

# Dictionnaires inverses (code → label)
CODE_TO_FORME = {v: k for k, v in FORMES_JURIDIQUES_CODES.items()}
CODE_TO_REGIME = {v: k for k, v in REGIMES_FISCAUX_CODES.items()}
CODE_TO_PAYS = {v: k for k, v in PAYS_CODES.items()}
CODE_TO_ACTIVITE = {v: k for k, v in CODES_ACTIVITE_MAP.items()}

# Emplacement standard Windows pour les données d'une app installée
# (accessible en écriture sans droits admin, séparé du dossier
# d'installation) — déplacé le 2026-08-27 depuis la racine du profil
# utilisateur (~/.liasse_ohada_*.json), qui n'est pas la convention
# Windows et laissait des fichiers "cachés" par convention Unix (préfixe
# ".") mais bien visibles à la racine du dossier personnel sous Windows.
DOSSIER_DONNEES = Path(os.getenv('APPDATA') or os.path.expanduser("~")) / "easyOHADA"
PROFIL_FILE = DOSSIER_DONNEES / "profils.json"
HISTORIQUE_FILE = DOSSIER_DONNEES / "historique.json"
HISTORIQUE_MAX = 200

# Anciens emplacements, conservés uniquement pour la migration automatique
# une fois vers le nouvel emplacement — jamais supprimés ni réécrits.
_ANCIEN_PROFIL_FILE = Path(os.path.expanduser("~")) / ".liasse_ohada_db.json"
_ANCIEN_HISTORIQUE_FILE = Path(os.path.expanduser("~")) / ".liasse_ohada_historique.json"


def _migrer_donnees_appdata() -> bool:
    """Copie les anciens fichiers (racine du profil) vers %APPDATA%\\easyOHADA\\
    si les nouveaux n'existent pas encore. Ne supprime jamais les anciens
    fichiers (aucune perte possible même si la migration échoue à mi-chemin).
    Retourne True si au moins un fichier a été migré (pour un message
    ponctuel à l'utilisateur, cf. LiasseApp.__init__)."""
    try:
        DOSSIER_DONNEES.mkdir(parents=True, exist_ok=True)
    except Exception:
        return False
    migre = False
    for ancien, nouveau in ((_ANCIEN_PROFIL_FILE, PROFIL_FILE),
                             (_ANCIEN_HISTORIQUE_FILE, HISTORIQUE_FILE)):
        if ancien.exists() and not nouveau.exists():
            try:
                shutil.copy2(ancien, nouveau)
                migre = True
            except Exception:
                pass
    return migre


def charger_profils() -> dict:
    """Charge la base de données des entreprises {ifu: data}."""
    if PROFIL_FILE.exists():
        try:
            with open(PROFIL_FILE, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def sauvegarder_profils(db: dict):
    """Sauvegarde la base de données complète."""
    DOSSIER_DONNEES.mkdir(parents=True, exist_ok=True)
    with open(PROFIL_FILE, 'w', encoding='utf-8') as f:
        json.dump(db, f, ensure_ascii=False, indent=2)

def charger_historique() -> list:
    """Charge l'historique des imports (le plus récent en premier)."""
    if HISTORIQUE_FILE.exists():
        try:
            with open(HISTORIQUE_FILE, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return []

def ajouter_historique(entree: dict):
    """Insère une entrée en tête de l'historique et purge au-delà de HISTORIQUE_MAX."""
    hist = charger_historique()
    hist.insert(0, entree)
    hist = hist[:HISTORIQUE_MAX]
    DOSSIER_DONNEES.mkdir(parents=True, exist_ok=True)
    with open(HISTORIQUE_FILE, 'w', encoding='utf-8') as f:
        json.dump(hist, f, ensure_ascii=False, indent=2)

def hash_fichier(chemin: str):
    """SHA-256 du fichier, ou None s'il est illisible/inexistant."""
    try:
        h = hashlib.sha256()
        with open(chemin, 'rb') as f:
            for bloc in iter(lambda: f.read(65536), b''):
                h.update(bloc)
        return h.hexdigest()
    except Exception:
        return None


class LiasseApp(tk.Tk):

    # Palette sombre d'origine restaurée (2026-08-27) — la palette claire
    # "L'Excellence OHADA" avait été validée sur maquette, mais le rendu
    # réel de l'app a fait préférer l'ancien fond marine foncé à Salim.
    C = {
        'bg':      '#0F172A', 'surface': '#1E293B', 'border': '#334155',
        'text':    '#F1F5F9', 'muted':   '#94A3B8', 'accent': '#38BDF8',
        'green':   '#16A34A', 'red':     '#DC2626', 'orange': '#EA580C',
        'blue':    '#2563EB', 'input':   '#2D3748',
    }

    # Champs propres à l'onglet Entreprise (identité, exercice, dirigeants...)
    # — distinct des StringVars de l'onglet Fichiers ('ohada', 'dgi_vierge',
    # 'dgi_sortie', 'dgi_ancien'), qui partagent le même dict self._vars mais
    # ne doivent jamais être effacées en chargeant/vidant un profil entreprise.
    CHAMPS_ENTREPRISE = [
        'denomination','sigle','adresse','ifu','centre_depot',
        'telephone','email','ville','bp','code_postal',
        'greffe','num_rc','num_repertoire','num_importateur',
        'num_caisse','code_activite','activite_desc',
        'contact_nom','contact_adr','contact_tel','contact_email','contact_qualite',
        'comptable_nom','comptable_adr','comptable_tel','comptable_email',
        'approbation_ag', 'signataire','qualite_sign',
        'date_ex_du','date_ex_au','date_ex_clos','date_arrete','date_signature',
        'exercice_prec_clos','duree_prec','duree_mois',
        'forme_jur_code','regime_code','pays_siege_code',
        'nb_etablissements','nb_etab_compta','premiere_annee',
        'code_activite_r2','ca_activite','type_controle',
        'activite_desc_r2',
        'banque1_nom', 'banque1_cpt',
        'banque2_nom', 'banque2_cpt',
        'banque3_nom', 'banque3_cpt',
        'dir_nom', 'dir_nat', 'dir_qual', 'dir_ifu', 'dir_adr',
        'ca1_nom','ca1_str', 'ca1_qual', 'ca1_adr',
    ]

    def __init__(self):
        super().__init__()
        if _migrer_donnees_appdata():
            messagebox.showinfo(
                "Mise à jour",
                "Vos profils entreprise et votre historique ont été déplacés "
                "vers un nouvel emplacement standard :\n\n"
                f"{DOSSIER_DONNEES}\n\n"
                "Rien n'a été perdu.")
        self.db_profils = charger_profils()
        self.title("easyOHADA — DGI Bénin")
        self.geometry("960x820")
        self.configure(bg=self.C['bg'])
        self.resizable(True, True)
        self._vars = {}
        self._placeholders = {}  # Pour stocker les textes par défaut
        self._construire_ui()

    # ... (rest of UI methods)

    # ── Construction UI ───────────────────────────────────────────────────────
    def _construire_ui(self):
        style = ttk.Style(self)
        style.theme_use('clam')
        style.configure('TNotebook',     background=self.C['bg'],  borderwidth=0)
        style.configure('TNotebook.Tab', background=self.C['surface'], foreground=self.C['muted'],
                        padding=[14,8],  font=('Segoe UI',10))
        style.map('TNotebook.Tab',
                  background=[('selected', self.C['blue'])],
                  foreground=[('selected', self.C['text'])])
        style.configure('TFrame', background=self.C['surface'])
        style.configure('TLabel', background=self.C['surface'], foreground=self.C['text'],
                        font=('Segoe UI',9))
        style.configure('TCombobox', fieldbackground=self.C['input'], foreground=self.C['text'],
                        font=('Segoe UI',9))
        style.map('TCombobox', fieldbackground=[('readonly', self.C['input'])],
                  foreground=[('readonly', self.C['text'])])

        # En-tête — bandeau plein bleu, restauré à l'identique de la version
        # d'origine (2026-08-27).
        hdr = tk.Frame(self, bg=self.C['blue'], height=58)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="⚖  easyOHADA",
                 bg=self.C['blue'], fg='white',
                 font=('Segoe UI',15,'bold')).pack(side='left', padx=20, pady=12)
        tk.Label(hdr, text="Support Normalisé DGI · Bénin",
                 bg=self.C['blue'], fg='#93C5FD',
                 font=('Segoe UI',9)).pack(side='left')

        nb = ttk.Notebook(self)
        nb.pack(fill='both', expand=True, padx=10, pady=10)
        self.notebook = nb

        self._tab_fichiers(nb)
        self._tab_entreprise(nb)
        self._tab_lancer(nb)
        self._tab_historique(nb)

    def _scrollable(self, nb, titre):
        frame = ttk.Frame(nb)
        nb.add(frame, text=titre)
        canvas = tk.Canvas(frame, bg=self.C['bg'], highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient='vertical', command=canvas.yview)
        inner = tk.Frame(canvas, bg=self.C['bg'])
        inner.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0,0), window=inner, anchor='nw')
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        canvas.bind_all('<MouseWheel>',
                        lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        return inner

    def _card(self, parent, titre, pady_top=14):
        tk.Label(parent, text=titre, bg=self.C['bg'], fg=self.C['accent'],
                 font=('Segoe UI',10,'bold')).pack(anchor='w', padx=18, pady=(pady_top,3))
        outer = tk.Frame(parent, bg=self.C['surface'],
                         highlightbackground=self.C['border'], highlightthickness=1)
        outer.pack(fill='x', padx=18, pady=(0,10))
        inner = tk.Frame(outer, bg=self.C['surface'])
        inner.pack(fill='x', padx=14, pady=10)
        return inner

    def _champ(self, parent, label, key, row, ph='', width=45, required=False):
        txt = label + (' *' if required else '')
        tk.Label(parent, text=txt, bg=self.C['surface'], fg=self.C['muted'],
                 font=('Segoe UI',9), width=32, anchor='w').grid(
                 row=row, column=0, sticky='w', pady=2, padx=(0,8))
        self._vars[key] = tk.StringVar()
        if ph:
            self._placeholders[key] = ph
        
        e = tk.Entry(parent, textvariable=self._vars[key], width=width,
                     bg=self.C['input'], fg=self.C['text'],
                     insertbackground=self.C['text'], relief='flat', bd=0,
                     font=('Segoe UI',9),
                     highlightbackground=self.C['border'], highlightthickness=1)
        e.grid(row=row, column=1, sticky='ew', pady=2)
        
        if ph:
            e.insert(0, ph)
            e.config(fg=self.C['muted'])
            def _in(ev, en=e, p=ph):
                if en.get() == p: 
                    en.delete(0,'end')
                    en.config(fg=self.C['text'])
            def _out(ev, en=e, p=ph):
                if not en.get(): 
                    en.insert(0,p)
                    en.config(fg=self.C['muted'])
            e.bind('<FocusIn>', _in)
            e.bind('<FocusOut>', _out)
        
        parent.columnconfigure(1, weight=1)
        return e

    def _combo(self, parent, label, key, values, row, width=38, ph=''):
        tk.Label(parent, text=label, bg=self.C['surface'], fg=self.C['muted'],
                 font=('Segoe UI',9), width=32, anchor='w').grid(
                 row=row, column=0, sticky='w', pady=2)
        self._vars[key] = tk.StringVar()
        if ph:
            self._placeholders[key] = ph
            self._vars[key].set(ph)
            
        cb = ttk.Combobox(parent, textvariable=self._vars[key],
                          values=values, width=width, state='readonly')
        cb.grid(row=row, column=1, sticky='ew', pady=2)
        parent.columnconfigure(1, weight=1)
        return cb

    def _browse_entry(self, parent, key, ftypes, row, label, save=False):
        tk.Label(parent, text=label, bg=self.C['surface'], fg=self.C['muted'],
                 font=('Segoe UI',9)).grid(row=row, column=0, sticky='w', pady=3)
        self._vars[key] = tk.StringVar()
        e = tk.Entry(parent, textvariable=self._vars[key], width=60,
                     bg=self.C['input'], fg=self.C['text'],
                     relief='flat', font=('Segoe UI',9),
                     highlightbackground=self.C['border'], highlightthickness=1)
        e.grid(row=row, column=1, sticky='ew', padx=(0,6), pady=3)
        def browse():
            if save:
                f = filedialog.asksaveasfilename(defaultextension='.xlsm',
                                                  filetypes=ftypes)
            else:
                f = filedialog.askopenfilename(filetypes=ftypes)
            if f:
                self._vars[key].set(f)
        tk.Button(parent, text='…', command=browse,
                  bg=self.C['border'], fg=self.C['text'],
                  font=('Segoe UI',9), relief='flat', padx=6).grid(row=row, column=2)
        parent.columnconfigure(1, weight=1)

    # ── Onglets ───────────────────────────────────────────────────────────────
    # ── Gestion des Profils (CRUD) ──────────────────────────────────────────
    def _maj_liste_profils(self):
        """Met à jour la liste des entreprises dans la combobox."""
        self.db_profils = charger_profils()
        noms = []
        for ifu, data in self.db_profils.items():
            nom = f"{data.get('denomination', 'Sans nom')} (IFU: {ifu})"
            noms.append(nom)
        self._cb_profils['values'] = sorted(noms)

    def _charger_entreprise_selectionnee(self):
        """Charge les données de l'entreprise choisie dans la liste."""
        sel = self._var_search_profil.get()
        if not sel or "(IFU: " not in sel:
            messagebox.showwarning("Charger", "Veuillez sélectionner un profil dans la liste.")
            return
        
        ifu = sel.split("(IFU: ")[1].rstrip(")")
        data = self.db_profils.get(ifu)
        if data:
            self._remplir_champs_ui(data)
            messagebox.showinfo("Charger", f"✅ Profil de '{data.get('denomination')}' chargé.")

    def _vider_champs_entreprise(self):
        """Vide les champs ENTREPRISE et remet les placeholders.

        Corrigé le 2026-08-27 : bouclait avant sur self._vars.items() en
        entier, donc effaçait aussi 'ohada'/'dgi_vierge'/'dgi_sortie'
        (mêmes StringVars partagées que l'onglet Fichiers) — charger un
        profil enregistré réinitialisait silencieusement les fichiers déjà
        sélectionnés. Scope maintenant limité à CHAMPS_ENTREPRISE."""
        for k in self.CHAMPS_ENTREPRISE:
            if k not in self._vars:
                continue
            ph = self._placeholders.get(k, "")
            self._vars[k].set(ph)

    def _sauvegarder_entreprise(self):
        """Enregistre ou modifie l'entreprise actuelle dans la base JSON."""
        infos = self._lire_infos_filtrees()
        ifu = infos.get('ifu')
        if not ifu:
            messagebox.showerror("Erreur", "L'IFU est obligatoire pour enregistrer un profil.")
            return

        if ifu in self.db_profils:
            if not messagebox.askyesno("Modification", 
                f"L'entreprise avec l'IFU {ifu} existe déjà.\n\nVoulez-vous mettre à jour ses informations ?"):
                return
        
        self.db_profils[ifu] = infos
        sauvegarder_profils(self.db_profils)
        self._maj_liste_profils()
        messagebox.showinfo("Succès", f"✅ Profil de '{infos.get('denomination')}' enregistré.")

    def _supprimer_entreprise(self):
        """Supprime le profil sélectionné."""
        sel = self._var_search_profil.get()
        if not sel or "(IFU: " not in sel:
            messagebox.showwarning("Supprimer", "Sélectionnez un profil à supprimer.")
            return
        
        ifu = sel.split("(IFU: ")[1].rstrip(")")
        nom = self.db_profils[ifu].get('denomination')
        
        if messagebox.askyesno("Supprimer", f"Voulez-vous vraiment supprimer le profil de '{nom}' ?"):
            del self.db_profils[ifu]
            sauvegarder_profils(self.db_profils)
            self._maj_liste_profils()
            self._var_search_profil.set("")
            messagebox.showinfo("Supprimer", "✅ Profil supprimé.")

    def _remplir_champs_ui(self, data: dict):
        """Remplit l'interface avec un dictionnaire de données."""
        self._vider_champs_entreprise()
        for k, v in data.items():
            if k in self._vars and v:
                if k == 'forme_jur_code' and v in CODE_TO_FORME:
                    self._vars[k].set(CODE_TO_FORME[v])
                elif k == 'regime_code' and v in CODE_TO_REGIME:
                    self._vars[k].set(CODE_TO_REGIME[v])
                elif k == 'pays_siege_code' and v in CODE_TO_PAYS:
                    self._vars[k].set(CODE_TO_PAYS[v])
                elif k == 'code_activite_r2' and v in CODE_TO_ACTIVITE:
                    self._vars[k].set(CODE_TO_ACTIVITE[v])
                else:
                    self._vars[k].set(str(v))

    def _lire_infos_filtrees(self) -> dict:
        """Lit les infos de l'UI en ignorant les placeholders."""
        res = {}
        for k in self.CHAMPS_ENTREPRISE:
            if k not in self._vars: continue
            v = self._vars[k].get().strip()
            ph = self._placeholders.get(k)
            if not v or v == ph: continue
            res[k] = v
        
        if 'forme_jur_code' in res:
            res['forme_jur_code'] = FORMES_JURIDIQUES_CODES.get(res['forme_jur_code'], res['forme_jur_code'])
        if 'regime_code' in res:
            res['regime_code'] = REGIMES_FISCAUX_CODES.get(res['regime_code'], res['regime_code'])
        if 'pays_siege_code' in res:
            res['pays_siege_code'] = PAYS_CODES.get(res['pays_siege_code'], res['pays_siege_code'])
        if 'code_activite_r2' in res:
            res['code_activite_r2'] = CODES_ACTIVITE_MAP.get(res['code_activite_r2'], res['code_activite_r2'])
        return res

    def _tab_fichiers(self, nb):
        p = self._scrollable(nb, "  📂 Fichiers  ")
        xl = [("Excel","*.xlsx *.xlsm"),("Tous","*.*")]
        xlm= [("Excel Macro","*.xlsm"),("Tous","*.*")]

        c1 = self._card(p, "Fichier OHADAr — source (.xlsx)", pady_top=18)
        self._browse_entry(c1, 'ohada', xl, 0, "Fichier OHADAr :")

        c2 = self._card(p, "Fichier DGI vierge — destination (.xlsm)")
        self._browse_entry(c2, 'dgi_vierge', xlm, 0, "Fichier DGI vierge :")

        c3 = self._card(p, "Fichier de sortie (.xlsm)")
        self._browse_entry(c3, 'dgi_sortie', xlm, 0, "Enregistrer sous :", save=True)

        # Carte compacte, un seul bouton (clic → sélection + import direct) —
        # repris de la présentation Stitch que Salim a préférée, 2026-08-27.
        c4 = self._card(p, "💡  Astuce")
        tk.Label(c4, text="Vous avez déjà rempli une déclaration l'an dernier ?",
                 bg=self.C['surface'], fg=self.C['muted'],
                 font=('Segoe UI',9), wraplength=700).grid(row=0, column=0, sticky='w', pady=(0,8))
        tk.Button(c4, text="Importer les informations →", command=self._importer_ancien,
                  bg=self.C['blue'], fg='white', font=('Segoe UI',9,'bold'),
                  relief='flat', padx=10, pady=6).grid(row=1, column=0, sticky='w')

    def _tab_entreprise(self, nb):
        p = self._scrollable(nb, "  🏢 Entreprise  ")

        # --- GESTION DES PROFILS (CRUD) ---
        c_mgr = self._card(p, "🗃 Gestion des profils entreprises", pady_top=18)
        tk.Label(c_mgr, text="Sélectionnez un profil enregistré :", 
                 bg=self.C['surface'], fg=self.C['muted']).grid(row=0, column=0, sticky='w')
        
        self._var_search_profil = tk.StringVar()
        self._cb_profils = ttk.Combobox(c_mgr, textvariable=self._var_search_profil, width=40, state='readonly')
        self._cb_profils.grid(row=0, column=1, padx=10, sticky='ew')
        self._maj_liste_profils()

        btn_grid = tk.Frame(c_mgr, bg=self.C['surface'])
        btn_grid.grid(row=1, column=0, columnspan=2, pady=10, sticky='w')
        
        for txt, cmd, bg in [
            ("📥 Charger", self._charger_entreprise_selectionnee, self.C['blue']),
            ("➕ Nouveau / Vider", self._vider_champs_entreprise, self.C['border']),
            ("💾 Enregistrer / Modifier", self._sauvegarder_entreprise, self.C['green']),
            ("🗑 Supprimer", self._supprimer_entreprise, self.C['red']),
        ]:
            tk.Button(btn_grid, text=txt, command=cmd, bg=bg, fg='white',
                      font=('Segoe UI',9,'bold'), relief='flat', padx=10, pady=4).pack(side='left', padx=5)

        # --- EXERCICE FISCAL (fusionné depuis l'ancien onglet Exercice) ---
        annee = str(dt.datetime.now().year)
        prec  = str(dt.datetime.now().year - 1)
        c_ex = self._card(p, "Exercice fiscal — FICHE R1")
        self._champ(c_ex, "Date début exercice *", 'date_ex_du',  0,
                    f"EX: 01/01/{annee}", required=True)
        self._champ(c_ex, "Date fin exercice *",   'date_ex_au',  1,
                    f"EX: 31/12/{annee}", required=True)
        self._champ(c_ex, "Date exercice clos (GARDE)", 'date_ex_clos', 2,
                    f"EX: 31/12/{annee}")
        self._champ(c_ex, "Date arrêté des comptes", 'date_arrete', 3,
                    f"EX: 31/12/{annee}")
        self._champ(c_ex, "Durée exercice courant (mois)",           'duree_mois',  4, "EX: 12")
        self._champ(c_ex, "Exercice précédent clos le (ou NEANT)", 'exercice_prec_clos', 5,
                    f"EX: 31/12/{prec}")
        self._champ(c_ex, "Durée exercice précédent (mois)",       'duree_prec', 6, "EX: 12")
        tk.Label(c_ex, text="Format des dates : JJ/MM/AAAA (EX: 31/12/2025).",
                 bg=self.C['surface'], fg=self.C['muted'],
                 font=('Segoe UI',8,'italic')).grid(row=7, column=0, columnspan=2, sticky='w', pady=(6,0))

        # --- CHAMPS ---
        c = self._card(p, "Identification — GARDE")
        self._champ(c, "Dénomination sociale *", 'denomination', 0, required=True)
        self._champ(c, "Sigle usuel",             'sigle',        1)
        self._champ(c, "Adresse complète *",       'adresse',      2, width=55, required=True)
        self._champ(c, "IFU *",                    'ifu',          3, required=True)
        self._combo(c, "Centre de dépôt",          'centre_depot', CENTRES_DEPOT, 4)

        c2 = self._card(p, "Contact & Coordonnées — FICHE R1")
        self._champ(c2, "Téléphone",               'telephone',    0)
        self._champ(c2, "Email",                   'email',        1)
        self._champ(c2, "Ville",                   'ville',        2)
        self._champ(c2, "Boîte Postale",           'bp',           3)
        self._champ(c2, "Code postal",                'code_postal',   4)

        c3 = self._card(p, "Identification Légale — FICHE R1")
        self._champ(c3, "Greffe",                  'greffe',       0)
        self._champ(c3, "N° Registre du Commerce", 'num_rc',       1)
        self._champ(c3, "N° Caisse Sociale",       'num_caisse',   2)
        self._champ(c3, "Code Activité",           'code_activite',3)
        self._champ(c3, "Description de l'activité",'activite_desc',4, width=55)
        self._champ(c3, "N° Répertoire des entités",   'num_repertoire', 5)
        self._champ(c3, "N° Code importateur",         'num_importateur',6)

        c4 = self._card(p, "Personne à contacter & Signataire")
        self._champ(c4, "Nom du contact",          'contact_nom',  0)
        self._champ(c4, "Adresse du contact",      'contact_adr',  1)
        self._champ(c4, "Téléphone contact",       'contact_tel',    2)
        self._champ(c4, "Email contact",               'contact_email',  3)
        self._champ(c4, "Qualité contact",             'contact_qualite',4)

        c4c = self._card(p, "Salarié comptable inscrit à l'Ordre")
        self._champ(c4c, "Nom du comptable",           'comptable_nom',  0)
        self._champ(c4c, "Adresse du comptable",       'comptable_adr',  1)
        self._champ(c4c, "Téléphone comptable",        'comptable_tel',  2)
        self._champ(c4c, "Email du comptable",         'comptable_email',3)

        c4b = self._card(p, "Signataire & Approbation")
        self._champ(c4b, "Nom du signataire",            'signataire',     0)
        self._champ(c4b, "Qualité du signataire",        'qualite_sign',   1)
        self._champ(c4b, "Date de signature (JJ/MM/AAAA)",'date_signature', 2)
        self._champ(c4b, "Approbation AG (Oui/Non)",     'approbation_ag', 3, ph="Oui")

        c4d = self._card(p, "Banques & Domiciliations (ZW — FICHE R1)")
        for i in range(1, 4):
            self._champ(c4d, f"Banque {i} (Nom)", f'banque{i}_nom', (i-1)*2)
            self._champ(c4d, f"Compte {i} (N°)",  f'banque{i}_cpt', (i-1)*2 + 1)

        c4e = self._card(p, "Dirigeants & Administrateurs (FICHE R3)")
        tk.Label(c4e, text="Dirigeant principal (Gérant, DG...)", bg=self.C['surface'], fg=self.C['accent'], font=('Segoe UI',9,'bold')).grid(row=0, column=0, columnspan=2, sticky='w', pady=(0,5))
        self._champ(c4e, "Nom et Prénom",     'dir_nom',   1)
        self._champ(c4e, "Nationalité",      'dir_nat',   2, ph="EX: Béninoise")
        self._champ(c4e, "Qualité / Titre",  'dir_qual',  3, ph="EX: Gérant")
        self._champ(c4e, "IFU du dirigeant", 'dir_ifu',   4)
        self._champ(c4e, "Adresse complète", 'dir_adr',   5)
        
        tk.Label(c4e, text="Membre du Conseil d'Administration / Associé", bg=self.C['surface'], fg=self.C['accent'], font=('Segoe UI',9,'bold')).grid(row=6, column=0, columnspan=2, sticky='w', pady=(10,5))
        self._champ(c4e, "Nom et Prénom",  'ca1_nom',   7)
        self._champ(c4e, "Structure",        'ca1_str',   8)
        self._champ(c4e, "Qualité",          'ca1_qual',  9, ph="EX: Administrateur")
        self._champ(c4e, "Adresse",          'ca1_adr',   10)


        c5 = self._card(p, "Statut — FICHE R2 (codes NOTE 36)")
        self._combo(c5, "Forme juridique",         'forme_jur_code',  FORMES_JURIDIQUES_LABELS, 0, width=45)
        self._combo(c5, "Régime fiscal",           'regime_code',     REGIMES_FISCAUX_LABELS,   1, width=45)
        self._combo(c5, "Pays du siège social",    'pays_siege_code', PAYS_LABELS,               2, width=45)
        self._combo(c5, "Type de contrôle",        'type_controle',   TYPE_CONTROLE_LABELS,      3, width=45)
        self._champ(c5, "Première année exercice (AAAA)",  'premiere_annee',    4)
        self._champ(c5, "Nb établissements dans le pays",  'nb_etablissements', 5)
        self._champ(c5, "Nb établissements hors du pays",  'nb_etab_compta',    6)

        c5b = self._card(p, "Activité de l'entité — FICHE R2")
        self._combo(c5b, "Code nomenclature d'activité", 'code_activite_r2', CODES_ACTIVITE_LABELS, 0, width=55)
        self._champ(c5b, "Désignation précise de l'activité", 'activite_desc_r2', 1, width=55)
        self._champ(c5b, "CA HT ou VA (montant)",             'ca_activite',      2)

    def _tab_lancer(self, nb):
        p = self._scrollable(nb, "  ▶ Lancer  ")

        # Sauvegarde, infos entreprise et données financières sont toujours
        # actives — ce n'était jamais un vrai choix pour le comptable, juste
        # une décision technique qu'on lui déléguait sans raison (retiré le
        # 2026-08-26, cf. revue de design). Voir _lancer() : les 3 paramètres
        # sont passés en dur à run_import().
        c = self._card(p, "Prêt à générer votre liasse", pady_top=18)
        tk.Label(c, text="La sauvegarde de sécurité et le remplissage complet "
                          "(informations entreprise + données financières) sont "
                          "automatiques — rien à choisir.",
                 bg=self.C['surface'], fg=self.C['muted'], font=('Segoe UI',9),
                 wraplength=760, justify='left').pack(anchor='w')

        # Bouton
        btn = tk.Button(p, text="▶  Générer ma liasse fiscale",
                        command=self._lancer,
                        bg=self.C['blue'], fg='white', activebackground='#1739A6',
                        font=('Segoe UI',13,'bold'), relief='flat',
                        cursor='hand2', pady=12)
        btn.pack(fill='x', padx=18, pady=(4,10))
        self.btn_run = btn

        # Indicateur de progression — un état calme "en cours", jamais un
        # journal technique en avant-scène (cf. revue de design 2026-08-26 :
        # ce vocabulaire décrédibilise l'outil face au client, qui n'a pas à
        # comprendre ni corriger des limites de notre mapping automatique).
        prog_f = tk.Frame(p, bg=self.C['bg'])
        prog_f.pack(fill='x', padx=18, pady=(0,8))
        self._var_progress_label = tk.StringVar(value="")
        tk.Label(prog_f, textvariable=self._var_progress_label,
                 bg=self.C['bg'], fg=self.C['muted'], font=('Segoe UI',9)).pack(anchor='w')
        style = ttk.Style(self)
        style.configure('Import.Horizontal.TProgressbar',
                        troughcolor=self.C['surface'], background=self.C['blue'])
        self.progress_bar = ttk.Progressbar(prog_f, style='Import.Horizontal.TProgressbar',
                                             orient='horizontal', mode='determinate',
                                             maximum=4, value=0)
        self.progress_bar.pack(fill='x', pady=(2,12))

    def _tab_historique(self, nb):
        p = self._scrollable(nb, "  🕘 Historique  ")

        c = self._card(p, "Historique des imports", pady_top=18)
        tk.Button(c, text="🔄 Actualiser", command=self._maj_historique,
                  bg=self.C['surface'], fg=self.C['accent'],
                  activebackground=self.C['border'], relief='flat',
                  cursor='hand2', font=('Segoe UI',9)).pack(anchor='w', pady=(0,8))

        style = ttk.Style(self)
        style.configure('Historique.Treeview',
                        background=self.C['input'], fieldbackground=self.C['input'],
                        foreground=self.C['text'], rowheight=24)
        style.configure('Historique.Treeview.Heading',
                        background=self.C['surface'], foreground=self.C['accent'])

        # Empreinte SHA-256 retirée de l'affichage (2026-08-27) — reste
        # calculée et stockée dans l'historique JSON pour l'audit interne
        # (infalsifiabilité), simplement plus montrée au comptable.
        cols = ('date','entreprise','ifu','statut','resume')
        self._tv_historique = ttk.Treeview(p, columns=cols, show='headings',
                                            style='Historique.Treeview', height=18)
        for col, txt, w in [
            ('date','Date',150), ('entreprise','Entreprise',200), ('ifu','IFU',120),
            ('statut','Statut',90), ('resume','Résumé',320),
        ]:
            self._tv_historique.heading(col, text=txt)
            self._tv_historique.column(col, width=w, anchor='w')
        self._tv_historique.tag_configure('succes', foreground=self.C['green'])
        self._tv_historique.tag_configure('echec', foreground=self.C['red'])
        self._tv_historique.pack(fill='both', expand=True, padx=18, pady=(0,16))

        self._maj_historique()

    # ── Logique UI ────────────────────────────────────────────────────────────
    def _log(self, msg: str):
        """No-op (2026-08-27, sur demande explicite) : ni affiché dans
        l'interface, ni écrit dans un fichier — aucune trace technique.
        Conservé comme point d'entrée unique car run_import() et les
        mappers appellent log_fn=self._log tout au long de l'import ;
        supprimer la méthode obligerait à modifier tous ces appels pour
        un gain nul. NON_VERIFIABLE/ANOMALIE des contrôles Sprint 3
        restent disponibles autrement si besoin futur (cf. PLAN_PRODUCTION.md),
        juste plus via ce canal."""
        pass

    def _set_progress(self, etape: int, libelle: str = ''):
        self.progress_bar['value'] = etape
        self._var_progress_label.set(f"Étape {etape}/4 — {libelle}" if etape else "")

    def _maj_historique(self):
        if not hasattr(self, '_tv_historique'):
            return
        for item in self._tv_historique.get_children():
            self._tv_historique.delete(item)
        for entree in charger_historique():
            self._tv_historique.insert('', 'end', values=(
                entree.get('date',''), entree.get('entreprise',''),
                entree.get('ifu',''),
                'Succès' if entree.get('statut') == 'succes' else 'Échec',
                entree.get('resume',''),
            ), tags=(entree.get('statut',''),))

    def _enregistrer_historique(self, infos: dict, succes: bool, resume: str, chemin_sortie: str = None):
        entree = {
            # Format JJ/MM/AAAA HH:MM (cohérent avec le reste de l'app) —
            # l'heure est nécessaire pour distinguer plusieurs imports le
            # même jour, maintenant que l'empreinte SHA-256 n'est plus
            # affichée dans l'historique (2026-08-27).
            'date': dt.datetime.now().strftime('%d/%m/%Y %H:%M'),
            'ifu': infos.get('ifu') or '',
            'entreprise': infos.get('denomination') or '',
            'statut': 'succes' if succes else 'echec',
            'resume': resume,
            'hash_sha256': hash_fichier(chemin_sortie) if (succes and chemin_sortie) else None,
        }
        try:
            ajouter_historique(entree)
        except Exception:
            pass
        self.after(0, self._maj_historique)

    def _importer_ancien(self):
        # Un seul bouton : ouvre le sélecteur puis importe directement,
        # au lieu d'un champ de chemin séparé + un bouton (repris de la
        # présentation Stitch que Salim a préférée, 2026-08-27).
        f = filedialog.askopenfilename(
            title="Choisir un ancien fichier DGI rempli",
            filetypes=[("Excel Macro","*.xlsm"),("Tous","*.*")],
        )
        if not f:
            return

        try:
            # On utilise openpyxl (déjà importé) pour lire le fichier sans ouvrir Excel
            # C'est beaucoup plus robuste et rapide.
            wb = load_workbook(f, data_only=True, read_only=True)
            
            def get_ws(wb, name):
                name_n = name.strip().upper()
                for s_name in wb.sheetnames:
                    if s_name.strip().upper() == name_n:
                        return wb[s_name]
                return None

            garde = get_ws(wb, "GARDE")
            if garde:
                self._vars['denomination'].set(str(garde.cell(row=22, column=4).value or '').strip())
                self._vars['sigle'].set(str(garde.cell(row=26, column=3).value or '').strip())
                self._vars['adresse'].set(str(garde.cell(row=28, column=3).value or '').strip())
                self._vars['ifu'].set(str(garde.cell(row=30, column=4).value or '').strip())
            
            r1 = get_ws(wb, "FICHE R1")
            if r1:
                self._vars['greffe'].set(str(r1.cell(row=14, column=3).value or '').strip())
                self._vars['num_rc'].set(str(r1.cell(row=14, column=4).value or '').strip())
                self._vars['num_caisse'].set(str(r1.cell(row=17, column=3).value or '').strip())
                self._vars['email'].set(str(r1.cell(row=23, column=5).value or '').strip())
                self._vars['telephone'].set(str(r1.cell(row=23, column=3).value or '').strip())
                self._vars['contact_nom'].set(str(r1.cell(row=32, column=3).value or '').strip())
                
                # Signataire : lecture en L50 et L53 (et non L51/L54 qui sont les titres)
                self._vars['signataire'].set(str(r1.cell(row=50, column=3).value or '').strip())
                self._vars['qualite_sign'].set(str(r1.cell(row=53, column=3).value or '').strip())
                
                # Date de signature (ZV - L56)
                val_date = r1.cell(row=56, column=3).value
                if val_date:
                    if isinstance(val_date, dt.datetime):
                        self._vars['date_signature'].set(val_date.strftime('%d/%m/%Y'))
                    else:
                        self._vars['date_signature'].set(str(val_date).strip())

                # Banques (ZW - L52 à L62)
                for i in range(1, 4):
                    row_b = 51 + i
                    b_nom = str(r1.cell(row=row_b, column=10).value or '').strip()
                    b_cpt = str(r1.cell(row=row_b, column=17).value or '').strip()
                    if b_nom: self._vars[f'banque{i}_nom'].set(b_nom)
                    if b_cpt: self._vars[f'banque{i}_cpt'].set(b_cpt)

            wb.close()
            messagebox.showinfo("Import", "✅ Informations entreprise importées.\nVérifiez les dates dans l'onglet Entreprise.")
            self.notebook.select(1)

        except Exception as e:
            messagebox.showerror("Erreur de lecture", f"Impossible de lire le fichier Excel avec openpyxl.\n\nDétail : {e}")

    def _lancer(self):
        if not HAS_WIN32 or not HAS_OPENPYXL:
            messagebox.showerror("Dépendances", "pip install pywin32 openpyxl")
            return
        ohada = self._vars.get('ohada', tk.StringVar()).get().strip()
        dgi   = self._vars.get('dgi_vierge', tk.StringVar()).get().strip()
        out   = self._vars.get('dgi_sortie', tk.StringVar()).get().strip()
        if not ohada or not os.path.exists(ohada):
            messagebox.showerror("Fichier", "Sélectionnez le fichier OHADAr."); return
        if not dgi or not os.path.exists(dgi):
            messagebox.showerror("Fichier", "Sélectionnez le fichier DGI vierge."); return
        if not out:
            messagebox.showerror("Fichier", "Indiquez le fichier de sortie."); return

        # Utiliser les infos filtrées (ignore les placeholders)
        infos = self._lire_infos_filtrees()
        
        # Alerte si l'IFU est absent (donnée critique)
        if not infos.get('ifu'):
             if not messagebox.askyesno("Attention", "L'IFU n'est pas renseigné. Voulez-vous continuer quand même ?"):
                 return

        self._set_progress(0, "")
        self.btn_run.config(state='disabled', text="⏳ Génération en cours…")

        def run():
            try:
                resultat = run_import(
                    ohada, dgi, out, infos,
                    # Sauvegarde, infos entreprise et données financières
                    # sont toujours actives — plus de choix exposé à
                    # l'utilisateur (cf. _tab_lancer, revue du 2026-08-26).
                    faire_backup    = True,
                    faire_entreprise= True,
                    faire_financier = True,
                    log_fn          = self._log,
                    progress_fn     = lambda etape, libelle: self.after(0, self._set_progress, etape, libelle),
                )
                if resultat and not resultat.get('succes', True):
                    msg = resultat.get('message') or "Échec de l'écriture du fichier de sortie."
                    self._enregistrer_historique(infos, False, msg[:200])
                    self.after(0, lambda m=msg: messagebox.showerror("Erreur d'écriture", m))
                else:
                    self._enregistrer_historique(infos, True, os.path.basename(out), chemin_sortie=out)
                    self.after(0, lambda: messagebox.showinfo(
                        "Terminé", f"✅ Votre liasse fiscale est prête.\n\n{out}"))
            except Exception as e:
                self._log(f"❌ ERREUR : {e}")
                import traceback; self._log(traceback.format_exc())
                self._enregistrer_historique(infos, False, str(e)[:200])
                self.after(0, lambda: messagebox.showerror("Erreur", str(e)))
            finally:
                self.after(0, lambda: self.btn_run.config(
                    state='normal', text="▶  Générer ma liasse fiscale"))

        threading.Thread(target=run, daemon=True).start()


# ─────────────────────────────────────────────────────────────────────────────
if __name__ == '__main__':
    app = LiasseApp()
    app.mainloop()