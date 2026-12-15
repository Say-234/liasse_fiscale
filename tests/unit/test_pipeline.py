import hashlib
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from easyohada.adapters.ooxml_writer import OoxmlPatchWriter
from easyohada.core.pipeline import (
    ArbitrageHumain,
    ValidationHierarchique,
    generer_liasse,
)
from easyohada.infrastructure.dgi_schema import SchemaDGI

OHADA = Path("samples/OHADAr HF 2025.xlsx")
DGI = Path("samples/DGI-Etats-Financiers-BJ.xlsm")
SCHEMA = Path("mappings/dgi_bj_2024.json")


@pytest.mark.skipif(not (OHADA.exists() and DGI.exists()), reason="Samples absents")
def test_pipeline_mode_brut_vs_assiste_et_pack_audit(tmp_path: Path) -> None:
    schema = SchemaDGI.depuis_json(SCHEMA) if SCHEMA.exists() else None
    infos = {
        "ifu": "1111111111111",
        "denomination": "DOSSIER TEST ANONYMISE",
        "date_ex_du": "01/01/2025",
        "date_ex_au": "31/12/2025",
        "date_ex_clos": "31/12/2025",
        "forme_jur_code": "1",
        "regime_code": "1",
        "pays_siege_code": "3",
    }

    # Mode Avant (brut : sans contrôles)
    with OoxmlPatchWriter(DGI) as w_brut:
        res_brut = generer_liasse(
            OHADA, DGI, tmp_path / "brut.xlsm", infos, w_brut,
            schema=schema, mode_controle="brut", faire_backup=False,
        )
    assert res_brut.controles == []
    assert len(res_brut.sha256_sortie) == 64

    # Mode Après (assisté : contrôles VI 1 + piste d'audit VI 2)
    with OoxmlPatchWriter(DGI) as w_assiste:
        res_assiste = generer_liasse(
            OHADA, DGI, tmp_path / "assiste.xlsm", infos, w_assiste,
            schema=schema, mode_controle="assiste", faire_backup=False,
            arbitrages=[ArbitrageHumain(feuille_dgi="NOTE 3A", ligne_dgi=12, action="valider")],
            validation=ValidationHierarchique(
                preparateur_nom="Collaborateur A",
                preparateur_horodatage="2026-12-14T10:00:00",
                reviseur_nom="Chef Comptable B",
                reviseur_horodatage="2026-12-14T10:05:00",
                statut="VALIDE_CHEF_COMPTABLE",
            ),
        )

    assert len(res_assiste.controles) > 0
    ids = {c.id for c in res_assiste.controles}
    assert "ARI-01" in ids
    assert "COH-06" in ids

    pack = json.loads(res_assiste.exporter_pack_audit_json())
    assert pack["telemetrie"]["sha256_sortie"] == res_assiste.sha256_sortie
    assert pack["validation_hierarchique"]["statut"] == "VALIDE_CHEF_COMPTABLE"


@pytest.mark.skipif(not (OHADA.exists() and DGI.exists()), reason="Samples absents")
def test_pipeline_applique_arbitrages_au_xlsm_et_recalcule_sha256(
    tmp_path: Path,
) -> None:
    sortie = tmp_path / "liasse_arbitree.xlsm"
    arbitrage = ArbitrageHumain(
        feuille_dgi="NOTE 14",
        ligne_dgi=22,
        action="corriger",
        valeur_N_corrigee=987654.0,
        valeur_N1_corrigee=0.0,
        commentaire="Correction validée pour le test.",
    )
    arbitrage_bilan_passif = ArbitrageHumain(
        feuille_dgi="BILAN",
        ligne_dgi=22,
        ref_dgi="da",
        action="corriger",
        valeur_N_corrigee=43210.0,
        valeur_N1_corrigee=3210.0,
    )
    validation = ValidationHierarchique(
        preparateur_nom="Collaborateur A",
        reviseur_nom="Chef Comptable B",
        statut="VALIDE_CHEF_COMPTABLE",
    )

    with OoxmlPatchWriter(DGI) as writer:
        resultat = generer_liasse(
            OHADA,
            DGI,
            sortie,
            {"ifu": "1111111111111"},
            writer,
            schema=SchemaDGI.depuis_json(SCHEMA) if SCHEMA.exists() else None,
            faire_backup=False,
            arbitrages=[arbitrage, arbitrage_bilan_passif],
            validation=validation,
        )

    classeur = load_workbook(sortie, read_only=True, data_only=False)
    try:
        feuille = classeur["NOTE 14"]
        assert feuille["F22"].value == 987654.0
        assert feuille["G22"].value == 0.0
        assert classeur["BILAN"]["M22"].value == 43210.0
        assert classeur["BILAN"]["N22"].value == 3210.0
    finally:
        classeur.close()

    empreinte_reelle = hashlib.sha256(sortie.read_bytes()).hexdigest()
    assert resultat.sha256_sortie == empreinte_reelle
    assert resultat.validation.statut == "VALIDE_CHEF_COMPTABLE"
    assert resultat.arbitrages == [arbitrage, arbitrage_bilan_passif]

    pack = json.loads(resultat.exporter_pack_audit_json())
    assert pack["telemetrie"]["sha256_sortie"] == empreinte_reelle
    assert pack["arbitrages_humains"][0]["valeur_N_corrigee"] == 987654.0
    assert pack["arbitrages_humains"][0]["valeur_N1_corrigee"] == 0.0
