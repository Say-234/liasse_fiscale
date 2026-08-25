from pathlib import Path

import pytest

from easyOHADA import lire_cases_fiche_r4
from easyohada.domain.controles import Appariement, controler_fiche_r4

DGI_TEMPLATE = Path(__file__).resolve().parents[2] / "samples" / "DGI-Etats-Financiers-BJ.xlsm"


def _appariement(feuille_dgi, ligne_dgi=1) -> Appariement:
    """Entrée de journal minimale : seul feuille_dgi importe pour ce
    contrôle (existence, pas valeur)."""
    return Appariement(
        feuille_dgi=feuille_dgi, ligne_dgi=ligne_dgi, ref_dgi=None,
        libelle_dgi="x", methode="exact", score=None,
        libelle_source_ohada="x", valeur_N=1, valeur_N1=None,
    )


# ─────────────────────────────────────────────────────────────────────────
# lire_cases_fiche_r4 sur le vrai template DGI — vérifie en particulier
# que NOTE 8B/8C sont bien détectées dynamiquement comme sans feuille
# correspondante (pas codé en dur), sur des données réelles.
# ─────────────────────────────────────────────────────────────────────────

@pytest.mark.skipif(not DGI_TEMPLATE.exists(), reason="template DGI réel absent, test ignoré")
def test_lire_cases_fiche_r4_sur_vrai_template():
    cases, feuilles = lire_cases_fiche_r4(str(DGI_TEMPLATE))

    assert len(cases) == 48  # NOTE 1 .. NOTE 36, sous-variantes incluses
    assert "NOTE 7" in cases
    assert "NOTE 36" in cases  # listée en FICHE R4 même si hors sujet pour le contrôle

    # Aucune case cochée dans le template vierge
    assert cases["NOTE 7"] == (False, False)

    # Correction du 2026-08-24 : NOTE 8A/8B/8C ont bien un onglet réel
    # dans ce template (hypothèse initiale de conception erronée pour
    # 8B/8C, corrigée après ce test qui l'a détecté sur données réelles).
    assert "NOTE 8A" in feuilles
    assert "NOTE 8B" in feuilles
    assert "NOTE 8C" in feuilles

    # Le seul cas réel de note listée en FICHE R4 sans onglet correspondant
    # dans ce fichier est NOTE 36 (référentiel scindé en deux onglets au
    # nommage différent) — déjà exclue de la boucle par ailleurs.
    feuilles_norm = {f.strip().upper() for f in feuilles}
    manquantes = [n for n in cases if n.strip().upper() not in feuilles_norm]
    assert manquantes == ["NOTE 36"]


@pytest.mark.skipif(not DGI_TEMPLATE.exists(), reason="template DGI réel absent, test ignoré")
def test_controler_fiche_r4_sur_vrai_template_tout_non_verifiable_ou_hors_sujet():
    """Sur le template vierge (aucune case cochée nulle part), toute note
    câblée doit ressortir NON_VERIFIABLE ('aucune case cochée'), jamais
    OK ni ANOMALIE — et NOTE 8B/8C doivent être NON_VERIFIABLE via la
    détection dynamique, pas une liste codée en dur."""
    cases, feuilles = lire_cases_fiche_r4(str(DGI_TEMPLATE))
    journal = [_appariement("NOTE 7", 12)]  # une seule note "remplie", peu importe ici

    resultats = controler_fiche_r4(journal, cases, feuilles_disponibles=feuilles)

    # NOTE 36 exclue de la boucle -> 47 résultats (48 - 1)
    assert len(resultats) == 47
    assert all(r.statut != "ANOMALIE" for r in resultats)
    assert all(r.statut != "OK" for r in resultats)  # aucune case cochée nulle part

    r_8b = next(r for r in resultats if "NOTE 8B" in r.libelle)
    assert r_8b.statut == "NON_VERIFIABLE"
    assert "tableau d'étalement" in r_8b.message.lower()


# ─────────────────────────────────────────────────────────────────────────
# Note câblée : cohérent / incohérent (données synthétiques — le vrai
# template n'a jamais de case cochée)
# ─────────────────────────────────────────────────────────────────────────

def test_note_cablee_coherente_a_coche_et_remplie_ok():
    journal = [_appariement("NOTE 7")]
    cases = {"NOTE 7": (True, False)}

    r = controler_fiche_r4(journal, cases)[0]

    assert r.statut == "OK"
    assert r.id == "FICHE-R4"
    assert "cohérent" in r.message.lower()


def test_note_cablee_coherente_na_coche_et_vide_ok():
    journal = []  # NOTE 7 jamais journalisée -> vide
    cases = {"NOTE 7": (False, True)}

    r = controler_fiche_r4(journal, cases)[0]

    assert r.statut == "OK"


def test_note_cablee_incoherente_a_coche_mais_vide_anomalie():
    journal = []  # rien pour NOTE 7
    cases = {"NOTE 7": (True, False)}

    r = controler_fiche_r4(journal, cases)[0]

    assert r.statut == "ANOMALIE"
    assert r.severite == "ALERTE"
    assert "incohérent" in r.message.lower()


def test_note_cablee_incoherente_na_coche_mais_remplie_anomalie():
    journal = [_appariement("NOTE 7")]
    cases = {"NOTE 7": (False, True)}

    r = controler_fiche_r4(journal, cases)[0]

    assert r.statut == "ANOMALIE"


# ─────────────────────────────────────────────────────────────────────────
# Cas particuliers des cases elles-mêmes
# ─────────────────────────────────────────────────────────────────────────

def test_aucune_case_cochee_non_verifiable():
    journal = [_appariement("NOTE 7")]
    cases = {"NOTE 7": (False, False)}

    r = controler_fiche_r4(journal, cases)[0]

    assert r.statut == "NON_VERIFIABLE"
    assert "aucune case cochée" in r.message.lower()


def test_les_deux_cases_cochees_anomalie():
    journal = [_appariement("NOTE 7")]
    cases = {"NOTE 7": (True, True)}

    r = controler_fiche_r4(journal, cases)[0]

    assert r.statut == "ANOMALIE"
    assert "simultanément" in r.message.lower()


# ─────────────────────────────────────────────────────────────────────────
# Hors périmètre — trois raisons différentes, plus feuille inexistante
# détectée dynamiquement (pas codée en dur)
# ─────────────────────────────────────────────────────────────────────────

def test_hors_perimetre_narratif():
    r = controler_fiche_r4([], {"NOTE 3E": (True, False)})[0]
    assert r.statut == "NON_VERIFIABLE"
    assert "narrative" in r.message.lower()


def test_hors_perimetre_decision_produit():
    r = controler_fiche_r4([], {"NOTE 8A": (False, True)})[0]
    assert r.statut == "NON_VERIFIABLE"
    assert "décision produit" in r.message.lower()


def test_hors_perimetre_nominatif():
    r = controler_fiche_r4([], {"NOTE 13": (True, False)})[0]
    assert r.statut == "NON_VERIFIABLE"
    assert "nominative" in r.message.lower()


def test_feuille_inexistante_detectee_dynamiquement():
    """NOTE 8B n'est dans AUCUNE liste codée en dur du module — seule la
    présence dans feuilles_disponibles détermine le résultat."""
    r = controler_fiche_r4(
        [], {"NOTE 8B": (True, False)},
        feuilles_disponibles={"NOTE 7", "NOTE 8", "BILAN"},  # NOTE 8B absente
    )[0]
    assert r.statut == "NON_VERIFIABLE"
    assert "aucune feuille correspondante" in r.message.lower()


def test_feuille_listee_presente_traitee_normalement():
    """Contre-épreuve : une note fictive absente de toute liste
    d'exclusion, mais PRESENTE dans feuilles_disponibles, doit suivre la
    logique normale A/N-A, pas être écartée."""
    journal = [_appariement("NOTE 99")]
    r = controler_fiche_r4(
        journal, {"NOTE 99": (True, False)},
        feuilles_disponibles={"NOTE 99"},
    )[0]
    assert r.statut == "OK"


# ─────────────────────────────────────────────────────────────────────────
# Non câblée
# ─────────────────────────────────────────────────────────────────────────

def test_note_non_cablee_non_verifiable():
    r = controler_fiche_r4([], {"NOTE 3D": (True, False)})[0]
    assert r.statut == "NON_VERIFIABLE"
    assert "mapping non implémenté" in r.message.lower()


def test_note_27b_non_cablee_non_verifiable():
    r = controler_fiche_r4([], {"NOTE 27B": (False, True)})[0]
    assert r.statut == "NON_VERIFIABLE"


# ─────────────────────────────────────────────────────────────────────────
# Hors sujet — exclue de la boucle
# ─────────────────────────────────────────────────────────────────────────

def test_note_36_exclue_de_la_boucle():
    resultats = controler_fiche_r4([], {"NOTE 36": (True, False)})
    assert resultats == []
