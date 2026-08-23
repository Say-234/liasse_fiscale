from easyohada.domain.controles import (
    ResultatControle,
    controler_coherence_resultat_net,
    controler_equilibre_bilan,
    controler_tresorerie_vs_bilan,
    controler_variation_tresorerie,
)
from easyohada.infrastructure.ohada_reader import PosteComptable


def _poste(feuille, ligne, ref, libelle, **valeurs) -> PosteComptable:
    return PosteComptable(
        feuille=feuille, ligne=ligne, ref=ref, libelle=libelle.lower(),
        libelle_brut=libelle, signe="", valeurs=valeurs,
    )


# ─────────────────────────────────────────────────────────────────────────
# ARI-01 — Équilibre bilan
# ─────────────────────────────────────────────────────────────────────────

def test_ari01_ok():
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL", N=64935478)
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL", N=64935478)
    resultats = controler_equilibre_bilan(actif, passif)

    assert len(resultats) == 1
    r = resultats[0]
    assert isinstance(r, ResultatControle)
    assert r.id == "ARI-01"
    assert r.statut == "OK"
    assert r.ecart == 0
    assert r.severite == "BLOQUANT"
    assert len(r.sources) == 2


def test_ari01_anomalie_franche():
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL", N=64935478)
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL", N=50000000)
    r = controler_equilibre_bilan(actif, passif)[0]

    assert r.statut == "ANOMALIE"
    assert r.ecart == 14935478
    assert "déséquilibré" in r.message


def test_ari01_ecart_limite_dans_tolerance():
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL", N=1000)
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL", N=1001)
    r = controler_equilibre_bilan(actif, passif)[0]

    assert r.ecart == 1
    assert r.statut == "OK"


def test_ari01_ecart_juste_hors_tolerance():
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL", N=1000)
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL", N=1003)
    r = controler_equilibre_bilan(actif, passif)[0]

    assert r.ecart == 3
    assert r.statut == "ANOMALIE"


# ─────────────────────────────────────────────────────────────────────────
# ARI-03 — Cohérence résultat net
# ─────────────────────────────────────────────────────────────────────────

def test_ari03_ok():
    cr = _poste("RESULTAT", 49, "xi", "RESULTAT NET", N=6620798)
    bilan = _poste("BILAN", 18, "cj", "Résultat net de l'exercice", N=6620798)
    r = controler_coherence_resultat_net(cr, bilan)[0]

    assert r.id == "ARI-03"
    assert r.statut == "OK"
    assert r.ecart == 0


def test_ari03_anomalie_franche():
    cr = _poste("RESULTAT", 49, "xi", "RESULTAT NET", N=6620798)
    bilan = _poste("BILAN", 18, "cj", "Résultat net de l'exercice", N=2191760)
    r = controler_coherence_resultat_net(cr, bilan)[0]

    assert r.statut == "ANOMALIE"
    assert r.ecart == 4429038


def test_ari03_ecart_limite_dans_tolerance():
    cr = _poste("RESULTAT", 49, "xi", "RESULTAT NET", N=500)
    bilan = _poste("BILAN", 18, "cj", "Résultat net", N=499)
    r = controler_coherence_resultat_net(cr, bilan)[0]

    assert r.ecart == 1
    assert r.statut == "OK"


def test_ari03_ecart_juste_hors_tolerance():
    cr = _poste("RESULTAT", 49, "xi", "RESULTAT NET", N=500)
    bilan = _poste("BILAN", 18, "cj", "Résultat net", N=498)
    r = controler_coherence_resultat_net(cr, bilan)[0]

    assert r.ecart == 2
    assert r.statut == "ANOMALIE"


# ─────────────────────────────────────────────────────────────────────────
# ARI-06 — Variation de trésorerie (formule corrigée : ZG = ZH - ZA,
# vérifiée sur samples/OHADAr HF 2025.xlsx)
# ─────────────────────────────────────────────────────────────────────────

def test_ari06_ok_donnees_reelles():
    """Reprend les vraies valeurs du fichier réel (session du 2026-08-23)."""
    variation = _poste("TFT", 39, "zg", "VARIATION", N=-17832670)
    cloture = _poste("TFT", 40, "zh", "Trésorerie nette au 31 Décembre", N=6625578)
    ouverture = _poste("TFT", 10, "za", "Trésorerie nette au 1er janvier", N=24458248)
    r = controler_variation_tresorerie(variation, cloture, ouverture)[0]

    assert r.id == "ARI-06"
    assert r.statut == "OK"
    assert r.ecart == 0


def test_ari06_anomalie_franche():
    variation = _poste("TFT", 39, "zg", "VARIATION", N=0)
    cloture = _poste("TFT", 40, "zh", "Clôture", N=6625578)
    ouverture = _poste("TFT", 10, "za", "Ouverture", N=24458248)
    r = controler_variation_tresorerie(variation, cloture, ouverture)[0]

    assert r.statut == "ANOMALIE"
    assert r.ecart == 17832670


def test_ari06_ecart_limite_dans_tolerance():
    variation = _poste("TFT", 39, "zg", "VARIATION", N=-17832669)
    cloture = _poste("TFT", 40, "zh", "Clôture", N=6625578)
    ouverture = _poste("TFT", 10, "za", "Ouverture", N=24458248)
    r = controler_variation_tresorerie(variation, cloture, ouverture)[0]

    assert r.ecart == 1
    assert r.statut == "OK"


def test_ari06_ecart_juste_hors_tolerance():
    variation = _poste("TFT", 39, "zg", "VARIATION", N=-17832667)
    cloture = _poste("TFT", 40, "zh", "Clôture", N=6625578)
    ouverture = _poste("TFT", 10, "za", "Ouverture", N=24458248)
    r = controler_variation_tresorerie(variation, cloture, ouverture)[0]

    assert r.ecart == 3
    assert r.statut == "ANOMALIE"


# ─────────────────────────────────────────────────────────────────────────
# ARI-07 — Trésorerie TFT vs bilan
# ─────────────────────────────────────────────────────────────────────────

def test_ari07_ok_donnees_reelles():
    cloture = _poste("TFT", 40, "zh", "Trésorerie nette au 31 Décembre", N=6625578)
    actif = _poste("BILAN", 36, "bt", "TOTAL TRESORERIE-ACTIF", N=6625578)
    passif = _poste("BILAN", 36, "dt", "TOTAL TRESORERIE-PASSIF", N=0)
    r = controler_tresorerie_vs_bilan(cloture, actif, passif)[0]

    assert r.id == "ARI-07"
    assert r.statut == "OK"
    assert r.ecart == 0


def test_ari07_anomalie_franche():
    cloture = _poste("TFT", 40, "zh", "Clôture", N=6625578)
    actif = _poste("BILAN", 36, "bt", "Trésorerie actif", N=1000000)
    passif = _poste("BILAN", 36, "dt", "Trésorerie passif", N=0)
    r = controler_tresorerie_vs_bilan(cloture, actif, passif)[0]

    assert r.statut == "ANOMALIE"
    assert r.ecart == 5625578


def test_ari07_ecart_limite_dans_tolerance():
    cloture = _poste("TFT", 40, "zh", "Clôture", N=6625579)
    actif = _poste("BILAN", 36, "bt", "Trésorerie actif", N=6625578)
    passif = _poste("BILAN", 36, "dt", "Trésorerie passif", N=0)
    r = controler_tresorerie_vs_bilan(cloture, actif, passif)[0]

    assert r.ecart == 1
    assert r.statut == "OK"


def test_ari07_ecart_juste_hors_tolerance():
    cloture = _poste("TFT", 40, "zh", "Clôture", N=6625581)
    actif = _poste("BILAN", 36, "bt", "Trésorerie actif", N=6625578)
    passif = _poste("BILAN", 36, "dt", "Trésorerie passif", N=0)
    r = controler_tresorerie_vs_bilan(cloture, actif, passif)[0]

    assert r.ecart == 3
    assert r.statut == "ANOMALIE"


# ─────────────────────────────────────────────────────────────────────────
# Traçabilité / structure du résultat
# ─────────────────────────────────────────────────────────────────────────

def test_sources_pointent_vers_les_bons_postes():
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL ACTIF", N=100)
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL PASSIF", N=100)
    r = controler_equilibre_bilan(actif, passif)[0]

    assert r.sources[0].feuille == "BILAN"
    assert r.sources[0].ligne == 39
    assert r.sources[0].ref == "bz"
    assert r.sources[0].valeur == 100
    assert r.sources[1].ref == "dz"


def test_colonne_n1_utilisable():
    """Les contrôles doivent pouvoir s'exécuter sur la colonne N-1 aussi."""
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL", N=100, N1=200)
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL", N=999, N1=200)
    r = controler_equilibre_bilan(actif, passif, colonne="N1")[0]

    assert r.ecart == 0
    assert r.statut == "OK"


def test_valeur_absente_traitee_comme_zero():
    """Cohérent avec la convention du projet (None = non renseigné = 0
    en comptabilité) plutôt qu'un crash sur donnée manquante."""
    actif = _poste("BILAN", 39, "bz", "TOTAL GENERAL")  # pas de valeur N
    passif = _poste("BILAN", 39, "dz", "TOTAL GENERAL", N=0)
    r = controler_equilibre_bilan(actif, passif)[0]

    assert r.statut == "OK"
    assert r.ecart == 0
