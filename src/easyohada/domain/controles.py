"""
Contrôles de cohérence comptable — Sprint 3 (PLAN_PRODUCTION.md).

Fonctions PURES : chacune prend des `PosteComptable` déjà extraits (via
`easyohada.infrastructure.ohada_reader`) et retourne une liste de
`ResultatControle`, jamais d'exception métier, jamais d'écriture.

IMPORTANT — ces contrôles ne sont PAS câblés dans run_import() à ce
stade, et quand ils le seront, ce sera en lecture seule et strictement
informatif : `severite` est un LABEL affiché dans un rapport d'audit
interne consultable séparément (BLOQUANT/ALERTE/INFO, repris du
catalogue archive/ROADMAP_easyOHADA_v3.md §5), jamais un mécanisme qui
interrompt l'import — même philosophie que `verifier_coherence()` déjà
en place dans easyOHADA.py (informatif, jamais bloquant).

Dépendance assumée : ce module importe `PosteComptable` depuis
`infrastructure/ohada_reader.py`. La règle "domain sans aucun import
externe" ne vient que du plan v3 archivé (réécriture complète,
abandonnée) — PLAN_PRODUCTION.md a explicitement choisi l'extraction
progressive, pas cette isolation stricte à ce stade.
"""
from __future__ import annotations

import calendar
import re
import unicodedata
from dataclasses import dataclass

from easyohada.infrastructure.ohada_reader import PosteComptable

TOLERANCE_DEFAUT = 2.0


@dataclass(frozen=True)
class SourceValeur:
    """Traçabilité d'une valeur comparée par un contrôle — d'où elle
    vient, pour que le rapport d'audit puisse pointer vers la ligne
    source exacte."""
    feuille: str
    ligne: int
    ref: str | None
    libelle: str
    valeur: float | None


@dataclass(frozen=True)
class Appariement:
    """Journal d'appariement (Sprint 3 Phase 2) : un enregistrement par
    ligne DGI appariée avec succès pendant l'import (chercher_entry(),
    easyOHADA.py). Produit pendant le mapping, consommé par le futur
    contrôle NOTE ↔ ligne référente (Phase 3) — jamais recalculé
    indépendamment, pour ne pas dupliquer la logique de correspondance
    ni risquer un faux rapprochement (deux libellés différents au-dessus
    du seuil flou par coïncidence).

    `methode` distingue la fiabilité du rapprochement : 'ref' et 'exact'
    sont un signal fort (un écart détecté dessus est presque certainement
    une vraie erreur de saisie) ; 'fuzzy' est à traiter avec prudence,
    d'autant plus que `score` est proche du seuil (0.72)."""
    feuille_dgi: str
    ligne_dgi: int
    ref_dgi: str | None
    libelle_dgi: str
    methode: str                     # 'ref' | 'exact' | 'fuzzy'
    score: float | None              # ratio SequenceMatcher si methode='fuzzy', sinon None
    libelle_source_ohada: str
    valeur_N: float | None
    valeur_N1: float | None
    note_ref: str | None = None      # valeur brute de la colonne "NOTE" du template DGI
                                      # (BILAN/RESULTAT/TFT uniquement), ex "7", "3E", "3C&28".
                                      # None pour les entrées de feuilles NOTE X elles-mêmes
                                      # (pas de colonne NOTE sur ces feuilles).


@dataclass(frozen=True)
class ResultatControle:
    id: str                          # ex "ARI-01"
    libelle: str                     # ex "Équilibre du bilan"
    severite: str                    # "BLOQUANT" | "ALERTE" | "INFO" — label informatif uniquement
    statut: str                      # "OK" | "ANOMALIE" | "NON_VERIFIABLE"
                                      # NON_VERIFIABLE : pas une anomalie constatée, une limite de
                                      # vérifiabilité (note non câblée, aucun total apparié, ou
                                      # référence multi-notes non discriminable — cf. COH-06).
    ecart: float                     # abs(a - b), toujours >= 0
    tolerance: float
    sources: tuple[SourceValeur, ...]
    message: str


def _comparer(a: float | None, b: float | None, tolerance: float) -> tuple[bool, float]:
    """(dans_tolerance, ecart). None est traité comme 0 (case non
    renseignée = valeur nulle en comptabilité OHADA — même convention
    que le reste du projet, cf. B4 "zéro confondu avec vide").

    Comparaison stricte (`<`), pas `<=` : reprend exactement la
    convention déjà en place dans easyOHADA.verifier_coherence()
    (`abs(actif - passif) < 2`) — un écart égal à la tolérance est déjà
    hors tolérance."""
    ecart = abs((a or 0) - (b or 0))
    return ecart < tolerance, ecart


def _source(poste: PosteComptable, colonne: str) -> SourceValeur:
    return SourceValeur(
        feuille=poste.feuille,
        ligne=poste.ligne,
        ref=poste.ref,
        libelle=poste.libelle_brut or poste.libelle,
        valeur=poste.valeurs.get(colonne),
    )


def controler_equilibre_bilan(
    actif_total: PosteComptable,
    passif_total: PosteComptable,
    *,
    colonne: str = "N",
    tolerance: float = TOLERANCE_DEFAUT,
) -> list[ResultatControle]:
    """ARI-01 — Actif total net == Passif total net (BILAN, réf 'bz'/'dz')."""
    a = actif_total.valeurs.get(colonne)
    p = passif_total.valeurs.get(colonne)
    ok, ecart = _comparer(a, p, tolerance)

    message = (
        f"Bilan équilibré : Actif net = {a or 0:,.0f}, Passif net = {p or 0:,.0f}."
        if ok else
        f"Bilan déséquilibré : Actif net = {a or 0:,.0f}, Passif net = {p or 0:,.0f}, "
        f"écart = {ecart:,.0f}."
    )
    return [ResultatControle(
        id="ARI-01",
        libelle="Équilibre du bilan",
        severite="BLOQUANT",
        statut="OK" if ok else "ANOMALIE",
        ecart=ecart,
        tolerance=tolerance,
        sources=(_source(actif_total, colonne), _source(passif_total, colonne)),
        message=message,
    )]


def controler_coherence_resultat_net(
    resultat_net_cr: PosteComptable,
    resultat_net_bilan: PosteComptable,
    *,
    colonne: str = "N",
    tolerance: float = TOLERANCE_DEFAUT,
) -> list[ResultatControle]:
    """ARI-03/04 — Résultat net du compte de résultat (RESULTAT, réf 'xi')
    == Résultat net reporté au bilan (BILAN, réf 'cj')."""
    rc = resultat_net_cr.valeurs.get(colonne)
    rb = resultat_net_bilan.valeurs.get(colonne)
    ok, ecart = _comparer(rc, rb, tolerance)

    message = (
        f"Résultat net cohérent : Compte de résultat = {rc or 0:,.0f}, Bilan = {rb or 0:,.0f}."
        if ok else
        f"Résultat net incohérent : Compte de résultat = {rc or 0:,.0f}, Bilan = {rb or 0:,.0f}, "
        f"écart = {ecart:,.0f}."
    )
    return [ResultatControle(
        id="ARI-03",
        libelle="Cohérence du résultat net (compte de résultat = bilan)",
        severite="BLOQUANT",
        statut="OK" if ok else "ANOMALIE",
        ecart=ecart,
        tolerance=tolerance,
        sources=(_source(resultat_net_cr, colonne), _source(resultat_net_bilan, colonne)),
        message=message,
    )]


def controler_variation_tresorerie(
    variation: PosteComptable,
    cloture: PosteComptable,
    ouverture: PosteComptable,
    *,
    colonne: str = "N",
    tolerance: float = TOLERANCE_DEFAUT,
) -> list[ResultatControle]:
    """ARI-06 — Variation de trésorerie (TFT, réf 'zg') == Trésorerie
    nette de clôture (TFT, réf 'zh') − Trésorerie nette d'ouverture
    (TFT, réf 'za').

    Formule vérifiée empiriquement sur samples/OHADAr HF 2025.xlsx (pas
    la formulation littérale de l'archive ROADMAP v3, qui nommait ZH
    "variation" alors qu'il s'agit du solde de clôture dans le template
    réel — voir PLAN_PRODUCTION.md)."""
    var = variation.valeurs.get(colonne)
    clo = cloture.valeurs.get(colonne)
    ouv = ouverture.valeurs.get(colonne)
    attendu = (clo or 0) - (ouv or 0)
    ok, ecart = _comparer(var, attendu, tolerance)

    message = (
        f"Variation de trésorerie cohérente : {var or 0:,.0f} "
        f"(clôture {clo or 0:,.0f} - ouverture {ouv or 0:,.0f})."
        if ok else
        f"Variation de trésorerie incohérente : déclarée = {var or 0:,.0f}, "
        f"calculée (clôture - ouverture) = {attendu:,.0f}, écart = {ecart:,.0f}."
    )
    return [ResultatControle(
        id="ARI-06",
        libelle="Cohérence de la variation de trésorerie (TFT)",
        severite="BLOQUANT",
        statut="OK" if ok else "ANOMALIE",
        ecart=ecart,
        tolerance=tolerance,
        sources=(_source(variation, colonne), _source(cloture, colonne), _source(ouverture, colonne)),
        message=message,
    )]


def controler_tresorerie_vs_bilan(
    cloture_tft: PosteComptable,
    tresorerie_actif_bilan: PosteComptable,
    tresorerie_passif_bilan: PosteComptable,
    *,
    colonne: str = "N",
    tolerance: float = TOLERANCE_DEFAUT,
) -> list[ResultatControle]:
    """ARI-07 — Trésorerie nette de clôture (TFT, réf 'zh') == Trésorerie
    actif (BILAN, réf 'bt') − Trésorerie passif (BILAN, réf 'dt').

    Vérifié empiriquement (6 625 578 = 6 625 578 - 0) ; correspond à la
    ligne "CONTRÔLE : TRESORERIE NETTE" déjà présente en NOTE 34 du
    fichier source réel."""
    zh = cloture_tft.valeurs.get(colonne)
    act = tresorerie_actif_bilan.valeurs.get(colonne)
    pas = tresorerie_passif_bilan.valeurs.get(colonne)
    attendu = (act or 0) - (pas or 0)
    ok, ecart = _comparer(zh, attendu, tolerance)

    message = (
        f"Trésorerie nette cohérente avec le bilan : TFT = {zh or 0:,.0f} "
        f"(actif {act or 0:,.0f} - passif {pas or 0:,.0f})."
        if ok else
        f"Trésorerie nette incohérente avec le bilan : TFT = {zh or 0:,.0f}, "
        f"bilan (actif - passif) = {attendu:,.0f}, écart = {ecart:,.0f}."
    )
    return [ResultatControle(
        id="ARI-07",
        libelle="Cohérence trésorerie TFT vs bilan",
        severite="BLOQUANT",
        statut="OK" if ok else "ANOMALIE",
        ecart=ecart,
        tolerance=tolerance,
        sources=(
            _source(cloture_tft, colonne),
            _source(tresorerie_actif_bilan, colonne),
            _source(tresorerie_passif_bilan, colonne),
        ),
        message=message,
    )]


# ─────────────────────────────────────────────────────────────────────────
# COH-06 — NOTE ↔ ligne référente (Sprint 3 Phase 3)
#
# Ne rejoue AUCUN matching : consomme uniquement les Appariement déjà
# journalisés pendant l'import (chercher_entry(), easyOHADA.py). Voir
# PLAN_PRODUCTION.md, section Sprint 3, pour le détail du raisonnement
# (pourquoi pas une somme des lignes de la note — cf. NOTE 7, qui a
# trois totaux distincts pour trois sous-sections différentes) et la
# limite connue sur les références multi-notes (cf. RL/RN → "3C&28").
# ─────────────────────────────────────────────────────────────────────────

SEPARATEURS_MULTI_NOTES = ("&", ",", "/", "+")
_MOTS_GENERIQUES_TOTAL = {
    "a", "au", "aux", "brut", "de", "des", "du", "et", "general", "la", "le",
    "les", "net", "total",
}


def _mots_comptables(libelle: str) -> set[str]:
    texte = unicodedata.normalize("NFKD", libelle)
    texte = texte.encode("ascii", "ignore").decode("ascii").lower()
    return {
        mot
        for mot in re.findall(r"[a-z0-9]+", texte)
        if len(mot) > 2 and mot not in _MOTS_GENERIQUES_TOTAL
    }


def _libelle_comptable(appariement: Appariement) -> str:
    return (
        appariement.libelle_source_ohada.strip()
        or appariement.libelle_dgi.strip()
        or appariement.ref_dgi
        or "poste sans libellé"
    )


def _valeur_appariement(a: Appariement, colonne: str) -> float | None:
    return a.valeur_N if colonne == "N" else a.valeur_N1


def _source_appariement(a: Appariement, colonne: str) -> SourceValeur:
    return SourceValeur(
        feuille=a.feuille_dgi,
        ligne=a.ligne_dgi,
        ref=a.ref_dgi,
        libelle=a.libelle_dgi,
        valeur=_valeur_appariement(a, colonne),
    )


def _confiance_appariement(a: Appariement) -> str:
    """'haute' (ref/exact), 'moyenne' (fuzzy, score >= 0.85 — seuil
    repris de MAP-03, archive/ROADMAP_easyOHADA_v3.md §5.4), 'faible'
    (fuzzy proche du seuil 0.72)."""
    if a.methode in ("ref", "exact"):
        return "haute"
    if a.methode == "fuzzy" and (a.score or 0) >= 0.85:
        return "moyenne"
    return "faible"


_SEVERITE_PAR_CONFIANCE = {"haute": "BLOQUANT", "moyenne": "ALERTE", "faible": "INFO"}


def controler_note_vs_ligne_referente(
    journal_appariement: list[Appariement],
    *,
    colonne: str = "N",
    tolerance: float = TOLERANCE_DEFAUT,
) -> list[ResultatControle]:
    """COH-06 généralisé. Un ResultatControle par ligne BILAN/RESULTAT/TFT
    porteuse d'une référence de note (`note_ref`) dans le journal
    d'appariement.

    Règle : comparer la ligne référente aux totaux dont le libellé partage
    un terme comptable significatif avec son poste. Ne jamais comparer des
    postes différents ni sommer les lignes de la note.
    NON_VERIFIABLE si aucun total pertinent n'est apparié, ou si la
    référence vise plusieurs notes à la fois (ex "3C&28")."""
    par_feuille: dict[str, list[Appariement]] = {}
    for a in journal_appariement:
        par_feuille.setdefault(a.feuille_dgi.strip().upper(), []).append(a)

    resultats: list[ResultatControle] = []

    for ligne in journal_appariement:
        if ligne.feuille_dgi.strip().upper() not in ("BILAN", "RESULTAT", "TFT"):
            continue
        if not ligne.note_ref:
            continue

        note_ref = ligne.note_ref.strip()
        valeur_ligne = _valeur_appariement(ligne, colonne)
        libelle_court = _libelle_comptable(ligne)

        if any(sep in note_ref for sep in SEPARATEURS_MULTI_NOTES):
            resultats.append(ResultatControle(
                id="COH-06",
                libelle=f"{ligne.feuille_dgi} — {libelle_court} ↔ notes {note_ref}",
                severite="INFO",
                statut="NON_VERIFIABLE",
                ecart=0.0,
                tolerance=tolerance,
                sources=(_source_appariement(ligne, colonne),),
                message=(
                    f"Ligne référençant plusieurs notes à la fois ({note_ref}) : "
                    "la distinction entre \"l'une ou l'autre note\" et \"la somme "
                    "des notes\" ne peut pas être déterminée automatiquement (les "
                    "deux hypothèses peuvent donner la même valeur numérique selon "
                    "le contenu des notes concernées) — vérification manuelle "
                    "nécessaire."
                ),
            ))
            continue

        nom_note = f"NOTE {note_ref.upper()}"
        entrees_note = par_feuille.get(nom_note, [])
        totaux = [e for e in entrees_note if "total" in e.libelle_dgi.lower()]
        mots_poste = _mots_comptables(libelle_court)
        totaux_pertinents = [
            total
            for total in totaux
            if mots_poste & _mots_comptables(total.libelle_dgi)
        ]

        if not totaux_pertinents:
            raison = (
                f"Aucun total pertinent pour le poste « {libelle_court} »"
                if totaux
                else f"Aucune ligne « TOTAL... » appariée dans {nom_note}"
            )
            resultats.append(ResultatControle(
                id="COH-06",
                libelle=f"{ligne.feuille_dgi} — {libelle_court} ↔ {nom_note}",
                severite="INFO",
                statut="NON_VERIFIABLE",
                ecart=0.0,
                tolerance=tolerance,
                sources=(_source_appariement(ligne, colonne),),
                message=(
                    f"{raison} dans {nom_note} : impossible de vérifier la "
                    "cohérence sans comparer des postes comptables différents."
                ),
            ))
            continue

        meilleur = min(
            totaux_pertinents,
            key=lambda t: abs(
                (_valeur_appariement(t, colonne) or 0) - (valeur_ligne or 0)
            ),
        )
        valeur_totale = _valeur_appariement(meilleur, colonne)
        ok, ecart = _comparer(valeur_ligne, valeur_totale, tolerance)
        confiance = _confiance_appariement(meilleur)
        severite = _SEVERITE_PAR_CONFIANCE[confiance]

        methode_txt = f"appariement {meilleur.methode}" + (
            f", score {meilleur.score:.2f}" if meilleur.score is not None else ""
        )
        # Note importante pour le lecteur du rapport : la confiance ci-dessous ne
        # porte QUE sur la fiabilité du rapprochement de libellé du total retenu
        # (entry['lbl'] vs source), PAS sur la justesse du CHOIX de ce total parmi
        # ceux de la note — un total au libellé bien apparié peut quand même être
        # le mauvais total à comparer si la note en contient plusieurs (cf. NOTE 7
        # : "TOTAL BRUT CLIENTS" / "TOTAL NET DE DEPRECIATION" / "TOTAL CLIENTS
        # CREDITEURS" répondent à trois questions différentes). D'où le rappel
        # explicite du libellé retenu et du nombre de totaux candidats dans le
        # message, pour qu'un comptable puisse vérifier lui-même le choix.
        indication_choix = (
            f" ({len(totaux_pertinents)} lignes \"TOTAL...\" pertinentes trouvées "
            f"dans {nom_note} — "
            "à vérifier que celle retenue est la bonne pour cette ligne "
            "référente si le choix vous semble douteux.)"
            if len(totaux_pertinents) > 1 else ""
        )

        message = (
            f"{nom_note} cohérente avec {ligne.feuille_dgi} — {libelle_court} : "
            f"{valeur_ligne or 0:,.0f} = \"{meilleur.libelle_dgi}\" ({valeur_totale or 0:,.0f})."
            + indication_choix
            if ok else
            f"{nom_note} incohérente avec {ligne.feuille_dgi} — {libelle_court} : "
            f"attendu {valeur_ligne or 0:,.0f}, total le plus proche trouvé "
            f"\"{meilleur.libelle_dgi}\" = {valeur_totale or 0:,.0f} (écart {ecart:,.0f}). "
            f"Confiance {confiance} ({methode_txt}) sur le rapprochement de "
            f"libellé de \"{meilleur.libelle_dgi}\" — PAS une garantie que c'est "
            "le bon total à comparer parmi ceux de la note : à vérifier "
            "manuellement, en particulier si la note contient plusieurs totaux "
            f"({len(totaux_pertinents)} trouvé(s) ici)."
        )

        resultats.append(ResultatControle(
            id="COH-06",
            libelle=f"{ligne.feuille_dgi} — {libelle_court} ↔ {nom_note}",
            severite=severite,
            statut="OK" if ok else "ANOMALIE",
            ecart=ecart,
            tolerance=tolerance,
            sources=(_source_appariement(ligne, colonne), _source_appariement(meilleur, colonne)),
            message=message,
        ))

    return resultats


# ─────────────────────────────────────────────────────────────────────────
# FICHE R4 — cohérence des cases A/N-A avec le contenu réel (Sprint 3
# Phase 4a). Consomme le journal d'appariement (Phase 2) pour savoir si
# une note a été effectivement remplie — ne relit jamais les feuilles
# NOTE elles-mêmes. Classification établie et vérifiée le 2026-08-24
# contre le vrai template DGI (samples/DGI-Etats-Financiers-BJ.xlsm) —
# voir PLAN_PRODUCTION.md pour le détail.
# ─────────────────────────────────────────────────────────────────────────

# Référentiel fixe (codes/nomenclature), pas une note à cocher au sens
# comptable — exclue de la boucle entièrement.
NOTES_HORS_SUJET_FICHE_R4 = {"NOTE 36"}

# Automatisables en principe (structure chiffrée observée dans le fichier
# réel) mais pas encore câblées dans NOTES_CONFIG — limite de l'outil,
# pas de la liasse.
NOTES_NON_CABLEES_FICHE_R4 = {"NOTE 3D", "NOTE 27B"}

# Hors périmètre par nature ou par décision produit explicite — jamais
# traité comme une anomalie, quel que soit le contenu réel du classeur.
#
# NOTE (correction du 2026-08-24) : NOTE 8B et NOTE 8C ont bien un onglet
# réel dans le template DGI (vérifié empiriquement — contrairement à une
# hypothèse initiale erronée pendant la conception). Elles sont donc
# listées ici explicitement (même famille que NOTE 8A : tableaux
# d'étalement spécialisés, absents du fichier source Perfecto et d'aucun
# mapper), et PAS via la détection dynamique "feuille inexistante"
# (celle-ci reste un filet de sécurité générique pour une future version
# du template DGI qui omettrait réellement un onglet listé en FICHE R4 —
# aucun exemple réel de ce cas dans ce fichier, seule NOTE 36 est dans ce
# cas et elle est déjà exclue de la boucle avant d'atteindre ce test).
RAISON_HORS_PERIMETRE_FICHE_R4 = {
    "NOTE 3E": "note narrative (texte libre sur les réévaluations), pas une donnée chiffrée automatisable",
    "NOTE 8A": "exclue par décision produit (mapper_note8a_vide, conformité DGI) — jamais remplie intentionnellement",
    "NOTE 8B": "tableau d'étalement spécialisé (provisions à répartir), absent du fichier source et non câblé",
    "NOTE 8C": "tableau d'étalement spécialisé (engagements de retraite), absent du fichier source et non câblé",
    "NOTE 12": "note majoritairement narrative (commentaires libres sur écarts de conversion et transferts de charges)",
    "NOTE 13": "donnée nominative (actionnariat), pas une donnée comptable issue d'un export standard",
    "NOTE 32": "donnée de gestion de production (quantités/valeurs), hors d'un export comptable standard",
    "NOTE 33": "donnée de gestion de production (quantités/valeurs), hors d'un export comptable standard",
    "NOTE 35": "note narrative RSE, obligatoire seulement pour les entités de plus de 250 salariés",
}


def _resultat_fiche_r4_non_verifiable(nom_note_brut: str, raison: str) -> ResultatControle:
    return ResultatControle(
        id="FICHE-R4",
        libelle=f"FICHE R4 — {nom_note_brut}",
        severite="INFO",
        statut="NON_VERIFIABLE",
        ecart=0.0,
        tolerance=0.0,
        sources=(),
        message=f"{nom_note_brut} : {raison}.",
    )


def controler_fiche_r4(
    journal_appariement: list[Appariement],
    cases_fiche_r4: dict[str, tuple[bool, bool]],
    *,
    feuilles_disponibles: set[str] | None = None,
) -> list[ResultatControle]:
    """Vérifie que les cases "A"/"N-A" de FICHE R4 correspondent à ce qui
    a été effectivement rempli dans chaque feuille NOTE, d'après le
    journal d'appariement (Phase 2) — jamais une relecture indépendante
    des notes.

    `cases_fiche_r4` : {nom_note: (case_A_cochee, case_N_A_cochee)},
    typiquement produit par `easyOHADA.lire_cases_fiche_r4()`.
    `feuilles_disponibles` : noms des feuilles réellement présentes dans
    le classeur — si fourni, une note listée en FICHE R4 sans feuille
    correspondante (ex NOTE 8B/8C dans le template DGI actuel) est
    automatiquement NON_VERIFIABLE, sans liste codée en dur.
    """
    notes_remplies = {
        a.feuille_dgi.strip().upper()
        for a in journal_appariement
        if a.feuille_dgi.strip().upper().startswith("NOTE")
    }
    feuilles_norm = (
        {f.strip().upper() for f in feuilles_disponibles}
        if feuilles_disponibles is not None else None
    )

    resultats: list[ResultatControle] = []

    for nom_note_brut, (case_a, case_na) in cases_fiche_r4.items():
        nom_note = nom_note_brut.strip().upper()

        if nom_note in NOTES_HORS_SUJET_FICHE_R4:
            continue

        if feuilles_norm is not None and nom_note not in feuilles_norm:
            resultats.append(_resultat_fiche_r4_non_verifiable(
                nom_note_brut, "aucune feuille correspondante dans ce classeur DGI"
            ))
            continue

        if nom_note in RAISON_HORS_PERIMETRE_FICHE_R4:
            resultats.append(_resultat_fiche_r4_non_verifiable(
                nom_note_brut, RAISON_HORS_PERIMETRE_FICHE_R4[nom_note]
            ))
            continue

        if nom_note in NOTES_NON_CABLEES_FICHE_R4:
            resultats.append(_resultat_fiche_r4_non_verifiable(
                nom_note_brut,
                "mapping non implémenté (note automatisable en principe, "
                "pas encore câblée dans NOTES_CONFIG)",
            ))
            continue

        remplie = nom_note in notes_remplies

        if case_a and case_na:
            resultats.append(ResultatControle(
                id="FICHE-R4",
                libelle=f"FICHE R4 — {nom_note_brut}",
                severite="ALERTE",
                statut="ANOMALIE",
                ecart=0.0,
                tolerance=0.0,
                sources=(),
                message=(
                    f"{nom_note_brut} : les cases \"A\" et \"N/A\" sont cochées "
                    "simultanément dans FICHE R4 — incohérence dans la fiche "
                    "elle-même, indépendamment du contenu de la note."
                ),
            ))
            continue

        if not case_a and not case_na:
            resultats.append(ResultatControle(
                id="FICHE-R4",
                libelle=f"FICHE R4 — {nom_note_brut}",
                severite="INFO",
                statut="NON_VERIFIABLE",
                ecart=0.0,
                tolerance=0.0,
                sources=(),
                message=(
                    f"{nom_note_brut} : aucune case cochée dans FICHE R4 (ni A ni "
                    "N/A) — impossible de vérifier la cohérence. D'après "
                    f"l'import, cette note est {'remplie' if remplie else 'vide'}."
                ),
            ))
            continue

        coherent = (case_a and remplie) or (case_na and not remplie)
        case_cochee = "A" if case_a else "N/A"
        if coherent:
            message = (
                f"{nom_note_brut} : cohérent — case \"{case_cochee}\" cochée et "
                f"note effectivement {'remplie' if remplie else 'vide'} d'après "
                "l'import."
            )
        else:
            message = (
                f"{nom_note_brut} : incohérent — case \"{case_cochee}\" cochée "
                f"mais la note est en réalité {'remplie' if remplie else 'vide'} "
                "d'après l'import."
            )

        resultats.append(ResultatControle(
            id="FICHE-R4",
            libelle=f"FICHE R4 — {nom_note_brut}",
            severite="ALERTE",
            statut="OK" if coherent else "ANOMALIE",
            ecart=0.0,
            tolerance=0.0,
            sources=(),
            message=message,
        ))

    return resultats


# ─────────────────────────────────────────────────────────────────────────
# RECEVABILITE DGI (REC-0X) — Sprint 3 Phase 4b. Catalogue source :
# archive/ROADMAP_easyOHADA_v3.md §5.3 (circulaire 0478/MEF/DC/SGM/DGI/DCFR
# — résumé ; la circulaire elle-même n'est pas dans ce dépôt, mais son
# texte intégral pour les conditions générales de recevabilité est
# reproduit tel quel, en texte statique sans formule, dans le classeur DGI
# lui-même, feuille "RECEVABILITE" — vérifié le 2026-08-25).
#
# Sur les 10 contrôles du catalogue, 5 sont implémentés ici : REC-02, 06,
# 07, 08, 10. Les 5 autres (REC-01, 03, 04, 05, 09) sont hors périmètre v1
# — aucune donnée exploitable dans le classeur pour les évaluer sans
# risquer un faux positif (seuils sectoriels, distinction champs
# "grisés"/auto-remplis par e-services, pièces jointes externes,
# adhésions professionnelles externes) ; détail dans PLAN_PRODUCTION.md.
#
# REC-06 et REC-07 ont une particularité par rapport aux autres contrôles
# du catalogue (y compris REC-02, REC-08, REC-10 ci-dessous) : leur
# severite est PLAFONNÉE à "ALERTE", jamais "BLOQUANT", même en anomalie
# franche — décision explicite de Salim (comptable, 2026-08-25), voir le
# docstring de chaque fonction et PLAN_PRODUCTION.md pour le détail.
# ─────────────────────────────────────────────────────────────────────────

def normaliser_nom_champ(nom: str) -> str:
    """Neutralise les retours à la ligne/espaces multiples dans les noms
    de champ DGI (ex libellés de colonne de la feuille Referentiels, qui
    contiennent parfois un saut de ligne)."""
    return " ".join(str(nom).split())


def normaliser_code(valeur) -> str:
    """'00'/'0'/0 -> '0' ; 10/'10' -> '10' — neutralise le mélange de
    types str/int observé dans la feuille Referentiels (ex champ ZX :
    '00'..'09' en chaînes avec zéro initial, 10..19 en entiers ; vérifié
    le 2026-08-25 sur samples/DGI-Etats-Financiers-BJ.xlsm)."""
    s = str(valeur).strip()
    return s.lstrip("0") or "0"


def controler_recevabilite_feuilles_presentes(
    feuilles_disponibles: set[str],
) -> list[ResultatControle]:
    """REC-02 — les feuilles structurellement obligatoires (BILAN,
    RESULTAT, TFT, FICHE R1 à R4) sont-elles présentes dans le classeur ?
    Ne vérifie PAS la présence des feuilles NOTE X individuelles : déjà
    couvert par controler_fiche_r4() (paramètre feuilles_disponibles),
    pour ne pas dupliquer cette vérification."""
    requises = {"BILAN", "RESULTAT", "TFT", "FICHE R1", "FICHE R2", "FICHE R3", "FICHE R4"}
    presentes = {f.strip().upper() for f in feuilles_disponibles}
    manquantes = sorted(requises - presentes)

    message = (
        "Toutes les feuilles structurellement obligatoires sont présentes."
        if not manquantes else
        f"Feuille(s) obligatoire(s) manquante(s) : {', '.join(manquantes)}."
    )
    return [ResultatControle(
        id="REC-02",
        libelle="Présence des feuilles obligatoires",
        severite="BLOQUANT",
        statut="OK" if not manquantes else "ANOMALIE",
        ecart=float(len(manquantes)),
        tolerance=0.0,
        sources=(),
        message=message,
    )]


def _ajouter_mois(date, mois: int):
    """Ajoute `mois` mois à une date, en clampant le jour au dernier jour
    du mois cible si besoin (ex 31/01 + 1 mois -> 28 ou 29/02)."""
    annee = date.year + (date.month - 1 + mois) // 12
    mois_cible = (date.month - 1 + mois) % 12 + 1
    jour = min(date.day, calendar.monthrange(annee, mois_cible)[1])
    return date.replace(year=annee, month=mois_cible, day=jour)


def controler_recevabilite_dates(
    date_arrete,
    date_signature,
    *,
    delai_depot_mois: int = 4,
) -> list[ResultatControle]:
    """REC-06 — la date de signature des états financiers (FICHE R1, ZV)
    doit se situer entre la date d'arrêté des comptes (ZB) et la fin du
    délai légal de dépôt (30 avril N+1 pour un exercice clos au 31/12/N,
    soit arrêté + 4 mois — confirmé par Salim, comptable, 2026-08-25).

    IMPORTANT — severite toujours "ALERTE", jamais "BLOQUANT", même en cas
    d'anomalie franche : une date hors délai est très souvent une omission
    ou une erreur de saisie d'année, pas un motif réel de non-recevabilité
    (cas observé sur samples/DGI-Etats-Financiers-HF 2025_VALIDER.xlsm,
    fixture locale non committée : ZV=30/04/2025 pour un exercice clos le
    31/12/2025, vraisemblablement 30/04/2026 attendu). Contrairement aux
    contrôles arithmétiques (ARI-01 etc.), un écart ici n'est jamais
    bloquant côté DGI en soi — voir PLAN_PRODUCTION.md."""
    if date_arrete is None or date_signature is None:
        return [ResultatControle(
            id="REC-06", libelle="Cohérence de la date de signature",
            severite="INFO", statut="NON_VERIFIABLE", ecart=0.0, tolerance=0.0,
            sources=(),
            message="Date d'arrêté ou date de signature absente : non vérifiable.",
        )]

    borne_max = _ajouter_mois(date_arrete, delai_depot_mois)
    dans_delai = date_arrete <= date_signature <= borne_max
    if dans_delai:
        ecart_jours = 0
    elif date_signature < date_arrete:
        ecart_jours = (date_arrete - date_signature).days
    else:
        ecart_jours = (date_signature - borne_max).days

    message = (
        f"Date de signature ({date_signature:%d/%m/%Y}) cohérente avec le délai légal de "
        f"dépôt (entre l'arrêté du {date_arrete:%d/%m/%Y} et le {borne_max:%d/%m/%Y})."
        if dans_delai else
        f"Date de signature ({date_signature:%d/%m/%Y}) hors du délai légal habituel "
        f"(entre l'arrêté du {date_arrete:%d/%m/%Y} et le {borne_max:%d/%m/%Y}) — probable "
        "omission ou erreur de saisie d'année, à vérifier manuellement ; ce n'est pas en "
        "soi un motif de non-recevabilité de la liasse."
    )
    return [ResultatControle(
        id="REC-06", libelle="Cohérence de la date de signature",
        severite="ALERTE",
        statut="OK" if dans_delai else "ANOMALIE",
        ecart=float(ecart_jours), tolerance=0.0, sources=(), message=message,
    )]


@dataclass(frozen=True)
class ReferentielsDGI:
    """Nomenclatures fermées de la feuille Referentiels du classeur DGI
    (Sprint 3 Phase 4b, REC-07) : un ensemble de codes valides, déjà
    normalisés (normaliser_code), par nom de champ (normalisé via
    normaliser_nom_champ — le CHAMP écrit ligne 2 de la feuille)."""
    codes_par_champ: dict[str, frozenset[str]]


def controler_recevabilite_codes_nomenclature(
    codes_saisis: dict[str, object],
    referentiels: ReferentielsDGI,
) -> list[ResultatControle]:
    """REC-07 — chaque code saisi (forme juridique, régime fiscal, pays du
    siège social, code nomenclature d'activité...) figure-t-il dans la
    nomenclature Referentiels correspondante ?

    IMPORTANT — severite jamais au-delà de "ALERTE", même en anomalie
    franche (code présent mais absent du référentiel) : selon Salim
    (comptable, 2026-08-25), un code non conforme ne rend PAS la liasse
    irrecevable en pratique — seules les données comptables et les
    informations d'identification essentielles (IFU, activité) comptent
    réellement pour la recevabilité. Cohérent avec le constat que ces
    champs (ZX/ZY/ZZ1) sont vides même sur le fichier réel HF 2025 déjà
    validé côté e-services — ils ne conditionnent visiblement pas la
    recevabilité.

    `codes_saisis` : {nom_champ: valeur_brute}. nom_champ est normalisé
    via normaliser_nom_champ() avant recherche dans
    referentiels.codes_par_champ — l'appelant n'a pas besoin de le faire
    lui-même."""
    resultats = []
    for champ_brut, valeur in codes_saisis.items():
        champ = normaliser_nom_champ(champ_brut)
        valides = referentiels.codes_par_champ.get(champ)

        if valides is None:
            resultats.append(ResultatControle(
                id="REC-07", libelle=f"Code nomenclature — {champ}",
                severite="INFO", statut="NON_VERIFIABLE", ecart=0.0, tolerance=0.0,
                sources=(),
                message=f"Champ \"{champ}\" absent de la feuille Referentiels : non vérifiable.",
            ))
            continue

        if valeur is None or str(valeur).strip() == "":
            resultats.append(ResultatControle(
                id="REC-07", libelle=f"Code nomenclature — {champ}",
                severite="INFO", statut="NON_VERIFIABLE", ecart=0.0, tolerance=0.0,
                sources=(),
                message=f"\"{champ}\" non renseigné : non vérifiable.",
            ))
            continue

        code_norm = normaliser_code(valeur)
        valide = code_norm in valides
        resultats.append(ResultatControle(
            id="REC-07", libelle=f"Code nomenclature — {champ}",
            severite="ALERTE",
            statut="OK" if valide else "ANOMALIE",
            ecart=0.0 if valide else 1.0, tolerance=0.0, sources=(),
            message=(
                f"\"{champ}\" = {valeur!r} : code valide."
                if valide else
                f"\"{champ}\" = {valeur!r} : absent de la nomenclature Referentiels — "
                "n'empêche pas la recevabilité (donnée non déterminante pour l'acceptation "
                "DGI), à corriger si possible."
            ),
        ))
    return resultats


def controler_recevabilite_ventilation_ca(
    pourcentage_total: float | None,
    *,
    tolerance: float = 0.01,
) -> list[ResultatControle]:
    """REC-08 — la ligne TOTAL du tableau de ventilation d'activité
    (FICHE R2, tableau NO_FR2B) doit valoir 100% (1.0 au format Excel
    pourcentage). Compare le TOTAL déjà calculé par le classeur, ne
    resomme pas les lignes individuelles — même logique que COH-06 (faire
    confiance à une ligne TOTAL plutôt que recalculer).

    `pourcentage_total` à 0 est traité comme "non renseigné", pas comme
    une anomalie franche à 0% : la cellule TOTAL du template DGI contient
    une formule qui vaut 0 quand le tableau d'activité est entièrement
    vide (vérifié le 2026-08-25 sur samples/DGI-Etats-Financiers-BJ.xlsm,
    template vierge — jamais None dans ce cas, contrairement à une cellule
    réellement vide). Sans cette exception, tout classeur où FICHE R2 n'a
    pas été rempli (le cas courant : aucun mapper n'écrit FICHE R2, cf.
    PLAN_PRODUCTION.md) déclencherait une fausse ANOMALIE."""
    if not pourcentage_total:
        return [ResultatControle(
            id="REC-08", libelle="Ventilation de l'activité (total = 100%)",
            severite="INFO", statut="NON_VERIFIABLE", ecart=0.0, tolerance=tolerance,
            sources=(), message="Ligne TOTAL non renseignée (ou tableau d'activité vide) : non vérifiable.",
        )]

    ecart = abs(pourcentage_total - 1.0)
    ok = ecart < tolerance
    message = (
        f"Ventilation de l'activité cohérente : total = {pourcentage_total:.1%}."
        if ok else
        f"Ventilation de l'activité incohérente : total = {pourcentage_total:.1%} (attendu 100%)."
    )
    return [ResultatControle(
        id="REC-08", libelle="Ventilation de l'activité (total = 100%)",
        severite="ALERTE", statut="OK" if ok else "ANOMALIE",
        ecart=ecart, tolerance=tolerance, sources=(), message=message,
    )]


def controler_recevabilite_cellules_fixe(
    taux_remplissage: dict[str, tuple[int, int]],
) -> list[ResultatControle]:
    """REC-10 — pour chaque tableau Fixe du schéma DGI, combien de ses
    champs sont effectivement renseignés dans le classeur généré.

    IMPORTANT — ne renvoie jamais "ANOMALIE" : ChampDGI ne porte aucun
    indicateur "obligatoire" distinct du type Fixe/Variable (vérifié les
    2026-08-24/25) ; un tableau entièrement vide n'est donc pas
    nécessairement une erreur (ex NOTE 8A, intentionnellement laissée
    vide par décision produit — cf. controler_fiche_r4 /
    mapper_note8a_vide). Purement informatif : "OK" si au moins un champ
    est rempli, "NON_VERIFIABLE" sinon."""
    resultats = []
    for code_tableau, (nb_remplis, nb_total) in taux_remplissage.items():
        vide = nb_remplis == 0
        resultats.append(ResultatControle(
            id="REC-10", libelle=f"Remplissage — {code_tableau}",
            severite="INFO",
            statut="NON_VERIFIABLE" if vide else "OK",
            ecart=0.0, tolerance=0.0, sources=(),
            message=(
                f"{code_tableau} : entièrement vide ({nb_total} champ(s)) — peut être "
                "normal (aucun indicateur \"obligatoire\" dans le schéma DGI), à vérifier "
                "au besoin."
                if vide else
                f"{code_tableau} : {nb_remplis}/{nb_total} champ(s) renseigné(s)."
            ),
        ))
    return resultats
