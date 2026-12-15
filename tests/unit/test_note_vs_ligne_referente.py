from easyohada.domain.controles import (
    Appariement,
    controler_note_vs_ligne_referente,
)


def _appariement(feuille_dgi, ligne_dgi, ref_dgi, libelle_dgi, methode, score,
                  libelle_source_ohada, valeur_N, note_ref=None, valeur_N1=None) -> Appariement:
    return Appariement(
        feuille_dgi=feuille_dgi, ligne_dgi=ligne_dgi, ref_dgi=ref_dgi,
        libelle_dgi=libelle_dgi, methode=methode, score=score,
        libelle_source_ohada=libelle_source_ohada, valeur_N=valeur_N,
        valeur_N1=valeur_N1, note_ref=note_ref,
    )


# ─────────────────────────────────────────────────────────────────────────
# Cas réels validés manuellement (samples/OHADAr HF 2025.xlsx, session du
# 2026-08-24)
# ─────────────────────────────────────────────────────────────────────────

def test_note7_vs_bilan_clients_ok():
    """NOTE 7 a trois totaux distincts (clients débiteurs / dépréciation /
    clients créditeurs) — seul "TOTAL BRUT CLIENTS" doit réconcilier."""
    journal = [
        _appariement("BILAN", 31, "bi", "clients", "ref", None,
                      "clients", 31012624, note_ref="7"),
        _appariement("NOTE 7", 12, None, "clients (hors reserves de propriete groupe)",
                      "fuzzy", 0.93, "clients (hors reserves de propriete groupe)", 31012624),
        _appariement("NOTE 7", 19, None, "total brut clients", "exact", None,
                      "total brut clients", 31012624),
        _appariement("NOTE 7", 23, None, "total net de depreciation", "exact", None,
                      "total net de depreciation", 0),
        _appariement("NOTE 7", 27, None, "total clients crediteurs", "exact", None,
                      "total clients crediteurs", 0),
    ]
    resultats = controler_note_vs_ligne_referente(journal)

    assert len(resultats) == 1
    r = resultats[0]
    assert r.id == "COH-06"
    assert r.statut == "OK"
    assert r.ecart == 0
    assert r.severite == "BLOQUANT"  # total retenu apparié en 'exact' -> confiance haute
    assert "total brut clients" in r.message.lower()


def test_note8_vs_bilan_autres_creances_ok():
    """NOTE 8 : les deux totaux valent la même chose ici (dépréciation
    nulle) — toujours OK, pas d'ambiguïté à trancher."""
    journal = [
        _appariement("BILAN", 32, "bj", "autres creances", "ref", None,
                      "autres creances", 25465825, note_ref="8"),
        _appariement("NOTE 8", 23, None, "total brut autres creances", "exact", None,
                      "total brut autres creances", 25465825),
        _appariement("NOTE 8", 27, None, "total net de depreciation", "exact", None,
                      "total net de depreciation", 25465825),
    ]
    resultats = controler_note_vs_ligne_referente(journal)

    assert len(resultats) == 1
    assert resultats[0].statut == "OK"
    assert resultats[0].ecart == 0


# ─────────────────────────────────────────────────────────────────────────
# Anomalie franche
# ─────────────────────────────────────────────────────────────────────────

def test_anomalie_franche_aucun_total_ne_reconcilie():
    journal = [
        _appariement("BILAN", 31, "bi", "clients", "ref", None,
                      "clients", 100000, note_ref="7"),
        _appariement("NOTE 7", 19, None, "total brut clients", "exact", None,
                      "total brut clients", 40000),
        _appariement("NOTE 7", 23, None, "total net de depreciation", "exact", None,
                      "total net de depreciation", 0),
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "ANOMALIE"
    assert r.ecart == 60000  # le total le plus proche (40000) est retenu
    assert r.severite == "BLOQUANT"  # total apparié en 'exact' -> signal fort
    # Le message doit nommer le total retenu (pas juste le chiffre) et
    # préciser que la confiance porte sur le rapprochement de libellé,
    # pas sur la justesse du choix du total — un comptable doit pouvoir
    # vérifier lui-même si c'était le bon total à comparer.
    assert "total brut clients" in r.message.lower()
    assert "pas une garantie" in r.message.lower()
    assert "vérifier" in r.message.lower()


def test_message_anomalie_signale_plusieurs_totaux_pertinents():
    """Le message compte les totaux qui concernent réellement le poste."""
    journal = [
        _appariement("BILAN", 31, "bi", "clients", "ref", None,
                      "clients", 100000, note_ref="7"),
        _appariement("NOTE 7", 19, None, "total brut clients", "exact", None,
                      "total brut clients", 40000),
        _appariement("NOTE 7", 23, None, "total net de depreciation", "exact", None,
                      "total net de depreciation", 0),
        _appariement("NOTE 7", 27, None, "total clients crediteurs", "exact", None,
                      "total clients crediteurs", 0),
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "ANOMALIE"
    assert "2 trouvé" in r.message or "2 " in r.message


# ─────────────────────────────────────────────────────────────────────────
# Références multi-notes (cas RL/RN réel : "3C&28" — testé aussi avec un
# séparateur différent pour prouver que ce n'est pas câblé sur cet exemple)
# ─────────────────────────────────────────────────────────────────────────

def test_multi_notes_cas_reel_3c_28_non_verifiable():
    journal = [
        _appariement("RESULTAT", 36, "rl", "dotations aux amortissements, aux provisions et depreciations",
                      "exact", None, "dotations...", 22751, note_ref="3C&28"),
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "NON_VERIFIABLE"
    assert r.severite == "INFO"
    # Message générique sur le PATTERN, pas câblé sur "3C&28"
    assert "plusieurs notes" in r.message.lower()
    assert "l'une ou l'autre" in r.message.lower() or "somme" in r.message.lower()


def test_multi_notes_autre_separateur_prouve_la_genericite():
    """Un séparateur et des notes totalement différentes de l'exemple réel
    (3C&28) doivent produire le même comportement — la détection n'est
    pas câblée sur ce cas précis."""
    journal = [
        _appariement("BILAN", 20, "xx", "poste quelconque", "exact", None,
                      "poste quelconque", 5000, note_ref="9+21"),
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "NON_VERIFIABLE"
    assert "9+21" in r.message


# ─────────────────────────────────────────────────────────────────────────
# Note sans aucun total apparié
# ─────────────────────────────────────────────────────────────────────────

def test_note_sans_total_appariee_non_verifiable():
    journal = [
        _appariement("BILAN", 15, "ca", "capital", "ref", None,
                      "capital", -8978900, note_ref="13"),
        # NOTE 13 non câblée dans NOTES_CONFIG : aucune entrée "NOTE 13" au journal
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "NON_VERIFIABLE"
    assert r.severite == "INFO"
    assert "aucune ligne" in r.message.lower()


def test_note_detail_sans_total_pertinent_ne_genere_pas_de_faux_ecart():
    journal = [
        _appariement("BILAN", 22, "ch", "Report à nouveau", "ref", None,
                      "Report à nouveau", 12377000, note_ref="14"),
        _appariement("NOTE 14", 22, None, "Report à nouveau", "exact", None,
                      "Report à nouveau", 12377000),
        _appariement("NOTE 14", 25, None, "total primes", "exact", None,
                      "total primes", 0),
    ]

    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "NON_VERIFIABLE"
    assert r.severite == "INFO"
    assert "aucun total pertinent" in r.message.lower()
    assert "report à nouveau" in r.libelle.lower()
    assert "ch" not in r.libelle.lower()


# ─────────────────────────────────────────────────────────────────────────
# Confiance / sévérité selon la méthode d'appariement du total retenu
# ─────────────────────────────────────────────────────────────────────────

def test_anomalie_sur_total_fuzzy_score_eleve_donne_alerte():
    journal = [
        _appariement("BILAN", 31, "bi", "clients", "ref", None,
                      "clients", 100000, note_ref="7"),
        _appariement("NOTE 7", 19, None, "total brut clients", "fuzzy", 0.90,
                      "total brut des clients", 40000),
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "ANOMALIE"
    assert r.severite == "ALERTE"


def test_anomalie_sur_total_fuzzy_score_bas_donne_info():
    journal = [
        _appariement("BILAN", 31, "bi", "clients", "ref", None,
                      "clients", 100000, note_ref="7"),
        _appariement("NOTE 7", 19, None, "total brut clients", "fuzzy", 0.73,
                      "total brut clientele diverse", 40000),
    ]
    r = controler_note_vs_ligne_referente(journal)[0]

    assert r.statut == "ANOMALIE"
    assert r.severite == "INFO"


# ─────────────────────────────────────────────────────────────────────────
# Non-régression : lignes sans note_ref ignorées, feuilles NOTE X elles-
# mêmes jamais traitées comme "lignes référentes"
# ─────────────────────────────────────────────────────────────────────────

def test_lignes_sans_note_ref_ignorees():
    journal = [
        _appariement("BILAN", 11, "ad", "immobilisations incorporelles", "ref", None,
                      "immobilisations incorporelles", 0, note_ref=None),
        _appariement("NOTE 7", 19, None, "total brut clients", "exact", None,
                      "total brut clients", 31012624, note_ref=None),
    ]
    assert controler_note_vs_ligne_referente(journal) == []
