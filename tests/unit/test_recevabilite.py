import datetime as dt
from pathlib import Path

import pytest

from easyohada.domain.controles import (
    ReferentielsDGI,
    controler_recevabilite_cellules_fixe,
    controler_recevabilite_codes_nomenclature,
    controler_recevabilite_dates,
    controler_recevabilite_feuilles_presentes,
    controler_recevabilite_ventilation_ca,
    normaliser_code,
    normaliser_nom_champ,
)

DGI_TEMPLATE = Path(__file__).resolve().parents[2] / "samples" / "DGI-Etats-Financiers-BJ.xlsm"
HF_2025 = Path(__file__).resolve().parents[2] / "samples" / "DGI-Etats-Financiers-HF 2025_VALIDER.xlsm"


# ─────────────────────────────────────────────────────────────────────────
# normaliser_code / normaliser_nom_champ
# ─────────────────────────────────────────────────────────────────────────

def test_normaliser_code_neutralise_melange_str_int():
    """Mélange de types réel observé dans Referentiels (ZX : '00'..'09' en
    chaînes, 10..19 en entiers)."""
    assert normaliser_code("00") == "0"
    assert normaliser_code("01") == "1"
    assert normaliser_code(1) == "1"
    assert normaliser_code(10) == "10"
    assert normaliser_code("10") == "10"


def test_normaliser_nom_champ_neutralise_saut_de_ligne():
    assert normaliser_nom_champ("Code nomenclature\nd'activité") == "Code nomenclature d'activité"
    assert normaliser_nom_champ("ZX") == "ZX"


# ─────────────────────────────────────────────────────────────────────────
# REC-02 — feuilles obligatoires présentes
# ─────────────────────────────────────────────────────────────────────────

def test_rec02_toutes_feuilles_presentes_ok():
    r = controler_recevabilite_feuilles_presentes(
        {"BILAN", "RESULTAT", "TFT", "FICHE R1", "FICHE R2", "FICHE R3", "FICHE R4", "NOTE 7"}
    )[0]
    assert r.id == "REC-02"
    assert r.statut == "OK"
    assert r.severite == "BLOQUANT"


def test_rec02_feuille_manquante_anomalie():
    r = controler_recevabilite_feuilles_presentes({"BILAN", "RESULTAT", "TFT", "FICHE R1"})[0]
    assert r.statut == "ANOMALIE"
    assert "FICHE R2" in r.message
    assert "FICHE R3" in r.message
    assert "FICHE R4" in r.message


# ─────────────────────────────────────────────────────────────────────────
# REC-06 — cohérence de la date de signature
# ─────────────────────────────────────────────────────────────────────────

def test_rec06_dates_absentes_non_verifiable():
    r = controler_recevabilite_dates(None, dt.datetime(2026, 1, 1))[0]
    assert r.statut == "NON_VERIFIABLE"
    assert r.severite == "INFO"


def test_rec06_signature_dans_le_delai_legal_ok():
    """Exercice clos le 31/12/2025, signé le 15/03/2026 -> dans le délai
    (arrêté, arrêté + 4 mois = 30/04/2026)."""
    r = controler_recevabilite_dates(
        dt.datetime(2025, 12, 31), dt.datetime(2026, 3, 15)
    )[0]
    assert r.statut == "OK"
    assert r.severite == "ALERTE"  # jamais BLOQUANT, même OK


def test_rec06_signature_a_la_borne_30_avril_ok():
    r = controler_recevabilite_dates(
        dt.datetime(2025, 12, 31), dt.datetime(2026, 4, 30)
    )[0]
    assert r.statut == "OK"


def test_rec06_signature_avant_larrete_anomalie_jamais_bloquant():
    """Cas réel observé sur samples/DGI-Etats-Financiers-HF 2025_VALIDER.xlsm
    (fixture locale non committée) : ZV=30/04/2025 pour un exercice clos
    le 31/12/2025 -- vraisemblablement une confusion d'année de saisie,
    jamais un motif de non-recevabilité réelle (Salim, 2026-08-25)."""
    r = controler_recevabilite_dates(
        dt.datetime(2025, 12, 31), dt.datetime(2025, 4, 30)
    )[0]
    assert r.statut == "ANOMALIE"
    assert r.severite == "ALERTE"  # jamais BLOQUANT
    assert "non-recevabilité" in r.message.lower() or "omission" in r.message.lower()


def test_rec06_signature_hors_delai_apres_anomalie_alerte():
    r = controler_recevabilite_dates(
        dt.datetime(2025, 12, 31), dt.datetime(2026, 6, 1)
    )[0]
    assert r.statut == "ANOMALIE"
    assert r.severite == "ALERTE"


def test_rec06_ajout_mois_clampe_fin_de_mois():
    """31/12 + 4 mois -> 30/04 (avril n'a pas 31 jours)."""
    r = controler_recevabilite_dates(
        dt.datetime(2025, 12, 31), dt.datetime(2026, 4, 30)
    )[0]
    assert "30/04/2026" in r.message


# ─────────────────────────────────────────────────────────────────────────
# REC-07 — codes nomenclature vs Referentiels
# ─────────────────────────────────────────────────────────────────────────

REFERENTIELS_TEST = ReferentielsDGI(codes_par_champ={
    "ZX": frozenset({normaliser_code(v) for v in
                     ["00", "01", "02", "03", "04", "05", "06", "07", "08", "09",
                      10, 11, 12, 13, 14, 15, 16, 17, 18, 19]}),
    "ZY": frozenset({"1", "2", "3", "4"}),
})


def test_rec07_code_valide_str_avec_zero_initial_ok():
    r = controler_recevabilite_codes_nomenclature({"ZX": "02"}, REFERENTIELS_TEST)[0]
    assert r.statut == "OK"
    assert r.severite == "ALERTE"  # jamais BLOQUANT même quand ça deviendrait ANOMALIE


def test_rec07_code_valide_int_malgre_type_different_du_referentiel_ok():
    """Démontre la normalisation : code saisi comme entier 3, alors que le
    référentiel le porte comme chaîne '03' -- doit quand même matcher."""
    r = controler_recevabilite_codes_nomenclature({"ZX": 3}, REFERENTIELS_TEST)[0]
    assert r.statut == "OK"


def test_rec07_code_absent_du_referentiel_anomalie_mais_jamais_bloquant():
    r = controler_recevabilite_codes_nomenclature({"ZX": "25"}, REFERENTIELS_TEST)[0]
    assert r.statut == "ANOMALIE"
    assert r.severite == "ALERTE"  # plafonné, jamais BLOQUANT (Salim, 2026-08-25)
    assert "n'empêche pas la recevabilité" in r.message


def test_rec07_champ_vide_non_verifiable():
    r = controler_recevabilite_codes_nomenclature({"ZX": None}, REFERENTIELS_TEST)[0]
    assert r.statut == "NON_VERIFIABLE"
    assert r.severite == "INFO"


def test_rec07_champ_absent_du_referentiel_non_verifiable():
    r = controler_recevabilite_codes_nomenclature({"CHAMP_INCONNU": "x"}, REFERENTIELS_TEST)[0]
    assert r.statut == "NON_VERIFIABLE"


def test_rec07_normalise_nom_de_champ_avec_saut_de_ligne():
    referentiels = ReferentielsDGI(codes_par_champ={"Code nomenclature d'activité": frozenset({"A0101"})})
    r = controler_recevabilite_codes_nomenclature(
        {"Code nomenclature\nd'activité": "A0101"}, referentiels
    )[0]
    assert r.statut == "OK"


# ─────────────────────────────────────────────────────────────────────────
# REC-08 — ventilation d'activité (total = 100%)
# ─────────────────────────────────────────────────────────────────────────

def test_rec08_total_100_pourcent_ok():
    r = controler_recevabilite_ventilation_ca(1.0)[0]
    assert r.statut == "OK"


def test_rec08_total_incorrect_anomalie():
    r = controler_recevabilite_ventilation_ca(0.8)[0]
    assert r.statut == "ANOMALIE"
    assert r.severite == "ALERTE"


def test_rec08_total_none_non_verifiable():
    r = controler_recevabilite_ventilation_ca(None)[0]
    assert r.statut == "NON_VERIFIABLE"


def test_rec08_total_zero_non_verifiable_pas_anomalie():
    """Trouvaille du 2026-08-25 : la cellule TOTAL du template DGI vaut 0
    (formule), jamais None, quand le tableau d'activité est vide -- sans
    ce traitement spécial, tout classeur où FICHE R2 n'a pas été rempli
    (cas courant, aucun mapper n'écrit FICHE R2) déclencherait une fausse
    ANOMALIE."""
    r = controler_recevabilite_ventilation_ca(0)[0]
    assert r.statut == "NON_VERIFIABLE"


# ─────────────────────────────────────────────────────────────────────────
# REC-10 — remplissage des tableaux Fixe
# ─────────────────────────────────────────────────────────────────────────

def test_rec10_tableau_rempli_ok():
    r = controler_recevabilite_cellules_fixe({"NO_FR1A": (22, 30)})[0]
    assert r.statut == "OK"
    assert r.severite == "INFO"
    assert "22/30" in r.message


def test_rec10_tableau_vide_non_verifiable_jamais_anomalie():
    """NOTE 8A (intentionnellement vide par décision produit) ne doit
    jamais ressortir ANOMALIE."""
    r = controler_recevabilite_cellules_fixe({"NO_8A": (0, 30)})[0]
    assert r.statut == "NON_VERIFIABLE"


def test_rec10_plusieurs_tableaux_un_resultat_chacun():
    resultats = controler_recevabilite_cellules_fixe({
        "NO_FR1A": (22, 30), "NO_FR2A": (0, 7),
    })
    assert len(resultats) == 2
    assert all(r.id == "REC-10" for r in resultats)
    assert all(r.statut != "ANOMALIE" for r in resultats)


# ─────────────────────────────────────────────────────────────────────────
# Lecture réelle — template DGI vierge (committé, toujours disponible)
# ─────────────────────────────────────────────────────────────────────────

@pytest.mark.skipif(not DGI_TEMPLATE.exists(), reason="template DGI réel absent, test ignoré")
def test_lecture_reelle_template_vierge():
    import sys
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
    import easyOHADA as e
    from easyohada.infrastructure.dgi_schema import SchemaDGI

    schema = SchemaDGI.depuis_classeur(DGI_TEMPLATE)

    referentiels = e.lire_referentiels(str(DGI_TEMPLATE))
    assert "ZX" in referentiels.codes_par_champ
    assert normaliser_code("00") in referentiels.codes_par_champ["ZX"]
    assert normaliser_code(19) in referentiels.codes_par_champ["ZX"]

    champs = e.lire_champs_par_libelle(
        str(DGI_TEMPLATE), schema, "NO_FR1A",
        {"date_arrete": "ARRETE EFFECTIF", "date_signature": "Date de signature"},
    )
    assert champs == {"date_arrete": None, "date_signature": None}

    # Sur le template vierge, le contrôle doit rester NON_VERIFIABLE.
    r_dates = controler_recevabilite_dates(champs.get("date_arrete"), champs.get("date_signature"))[0]
    assert r_dates.statut == "NON_VERIFIABLE"

    pct = e.lire_pourcentage_total_activite(str(DGI_TEMPLATE), schema)
    r_ca = controler_recevabilite_ventilation_ca(pct)[0]
    assert r_ca.statut == "NON_VERIFIABLE"  # 0 sur template vierge, jamais ANOMALIE

    taux = e.lire_taux_remplissage_champs_fixes(str(DGI_TEMPLATE), schema)
    assert len(taux) == 57  # nombre de tableaux Fixe du schéma, vérifié le 2026-08-25


# ─────────────────────────────────────────────────────────────────────────
# Lecture réelle — fichier réel validé e-services (fixture locale,
# gitignorée, fournie par Salim -- ignoré si absent, ex. CI)
# ─────────────────────────────────────────────────────────────────────────

@pytest.mark.skipif(not HF_2025.exists(), reason="fixture locale HF 2025 absente, test ignoré")
def test_lecture_reelle_fichier_valide_hf2025():
    import sys
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
    import easyOHADA as e
    from easyohada.infrastructure.dgi_schema import SchemaDGI

    schema = SchemaDGI.depuis_classeur(DGI_TEMPLATE)

    champs = e.lire_champs_par_libelle(
        str(HF_2025), schema, "NO_FR1A",
        {"date_arrete": "ARRETE EFFECTIF", "date_signature": "Date de signature"},
    )
    assert champs["date_arrete"] == dt.datetime(2025, 12, 31)
    assert champs["date_signature"] == dt.datetime(2025, 4, 30)

    # Cas réel : signature antérieure à l'arrêté -> ANOMALIE, mais jamais
    # BLOQUANT (cf. test_rec06_signature_avant_larrete_anomalie_jamais_bloquant).
    r_dates = controler_recevabilite_dates(champs["date_arrete"], champs["date_signature"])[0]
    assert r_dates.statut == "ANOMALIE"
    assert r_dates.severite == "ALERTE"

    # ZX/ZY/ZZ1 vides même sur ce fichier réel validé côté e-services.
    codes = e.lire_champs_par_libelle(
        str(HF_2025), schema, "NO_FR2A",
        {"ZX": "Forme juridique", "ZY": "fiscal", "ZZ1": "social"},
    )
    assert codes == {"ZX": None, "ZY": None, "ZZ1": None}
    referentiels = e.lire_referentiels(str(DGI_TEMPLATE))
    resultats_codes = controler_recevabilite_codes_nomenclature(codes, referentiels)
    assert all(r.statut == "NON_VERIFIABLE" for r in resultats_codes)

    # Ventilation d'activité réelle : "TRAVAUX BTP" = 100% -> OK.
    pct = e.lire_pourcentage_total_activite(str(HF_2025), schema)
    assert pct == 1
    r_ca = controler_recevabilite_ventilation_ca(pct)[0]
    assert r_ca.statut == "OK"
