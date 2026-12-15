import json
import time
from pathlib import Path

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from easyohada.core.pipeline import ResultatGeneration, ValidationHierarchique
from easyohada.domain.controles import Appariement, ResultatControle, SourceValeur
from easyohada.infrastructure.dgi_schema import SchemaDGI

APP_PATH = Path(__file__).resolve().parents[2] / "src" / "easyohada" / "web" / "app.py"
ROOT = APP_PATH.parents[3]


def _parametres_liasse(sortie_xlsm: Path) -> dict[str, object]:
    schema_path = ROOT / "mappings" / "dgi_bj_2024.json"
    return {
        "source_ohada": ROOT / "samples" / "demo_ohada_2025.xlsx",
        "modele_dgi": ROOT / "samples" / "DGI-Etats-Financiers-BJ.xlsm",
        "sortie_xlsm": sortie_xlsm,
        "infos": {"ifu": "1111111111111"},
        "schema": SchemaDGI.depuis_json(schema_path) if schema_path.exists() else None,
        "mode_controle": "assiste",
    }


def _resultat_synthetique(chemin_sortie: Path) -> ResultatGeneration:
    source = SourceValeur(
        feuille="BILAN",
        ligne=22,
        ref="ch",
        libelle="Report à nouveau",
        valeur=12377000,
    )
    anomalie = ResultatControle(
        id="COH-06",
        libelle="BILAN — Report à nouveau ↔ NOTE 14",
        severite="INFO",
        statut="ANOMALIE",
        ecart=12377000,
        tolerance=2,
        sources=(source,),
        message="Écart de test.",
    )
    conforme = ResultatControle(
        id="ARI-01",
        libelle="Équilibre du bilan",
        severite="BLOQUANT",
        statut="OK",
        ecart=0,
        tolerance=2,
        sources=(),
        message="Contrôle conforme.",
    )
    non_verifiable = ResultatControle(
        id="COH-06",
        libelle="BILAN — Capital ↔ NOTE 13",
        severite="INFO",
        statut="NON_VERIFIABLE",
        ecart=0,
        tolerance=2,
        sources=(),
        message="Aucun total disponible.",
    )
    appariement_flou = Appariement(
        feuille_dgi="BILAN",
        ligne_dgi=22,
        ref_dgi="ch",
        libelle_dgi="Report à nouveau",
        methode="fuzzy",
        score=0.8,
        libelle_source_ohada="Report à nouveau",
        valeur_N=12377000,
        valeur_N1=None,
        note_ref="14",
    )
    return ResultatGeneration(
        fichier_sortie=chemin_sortie,
        fichier_backup=None,
        sha256_sortie="empreinte-test",
        mode_controle="assiste",
        horodatage="2026-08-14T18:40:00",
        duree_generation_ms=10,
        journal_appariement=[appariement_flou],
        lignes_fuzzy=[appariement_flou],
        controles=[conforme, anomalie, non_verifiable],
        validation=ValidationHierarchique(),
    )


def test_interface_arbitre_les_ecarts_et_relegue_la_piste_technique(
    tmp_path: Path,
) -> None:
    resultat = _resultat_synthetique(tmp_path / "sortie.xlsm")
    app = AppTest.from_file(str(APP_PATH), default_timeout=60)
    app.session_state["res"] = resultat
    app.session_state["t_fin_gen"] = time.perf_counter()
    app.session_state["arbitrages_ok"] = False
    app.session_state["validation_finale"] = ValidationHierarchique()
    app.session_state["parametres_liasse"] = _parametres_liasse(
        tmp_path / "sortie_arbitree.xlsm"
    )

    app.run()

    assert not app.exception
    controles = app.dataframe[0].value
    assert controles["Statut"].tolist() == ["Conforme", "Écart"]
    assert "ch" not in controles.loc[1, "Contrôle"].lower()
    assert "NON_VERIFIABLE" not in controles["Statut"].tolist()
    assert app.session_state["arbitrages_ok"] is False
    assert app.get_by_key("arb_controle_0").options == [
        "À décider",
        "Confirmer le constat",
        "Rejeter le constat",
        "Corriger les montants",
    ]
    assert app.get_by_key("filtre_methode_appariement").options == [
        "Toutes",
        "ref",
        "exact",
        "fuzzy",
    ]

    journal = app.dataframe[2].value
    assert isinstance(journal.loc[0, "N"], str)
    assert isinstance(journal.loc[0, "N-1"], str)

    app.selectbox(key="arb_controle_0").set_value("Confirmer le constat")
    app.form_submit_button[0].click().run()
    assert not app.exception
    assert app.session_state["arbitrages_list"][0].action == "valider"
    resultat_prepare = app.session_state["res"]
    assert resultat_prepare.fichier_sortie.exists()
    assert resultat_prepare.arbitrages[0].ref_dgi == "ch"

    app.button[1].click().run()
    assert not app.exception
    resultat_valide = app.session_state["res"]
    assert resultat_valide.validation.statut == "VALIDE_CHEF_COMPTABLE"
    assert resultat_valide.sha256_sortie
    assert "sha256_sortie" in json.loads(
        resultat_valide.exporter_pack_audit_json()
    )["telemetrie"]

    pack = json.loads(resultat.exporter_pack_audit_json())
    assert {controle["statut"] for controle in pack["controles"]} == {
        "OK",
        "ANOMALIE",
        "NON_VERIFIABLE",
    }
    assert len(pack["journal_appariement"]) == 1


def test_interface_ne_demande_pas_d_arbitrage_sans_ecart(tmp_path: Path) -> None:
    resultat = _resultat_synthetique(tmp_path / "sortie.xlsm")
    resultat.controles = [resultat.controles[0], resultat.controles[2]]
    app = AppTest.from_file(str(APP_PATH), default_timeout=10)
    app.session_state["res"] = resultat
    app.session_state["t_fin_gen"] = time.perf_counter()
    app.session_state["arbitrages_ok"] = False
    app.session_state["validation_finale"] = ValidationHierarchique()

    app.run()

    assert not app.exception
    assert app.session_state["arbitrages_ok"] is True
    assert "arb_controle_0" not in app.session_state


def test_bouton_demo_charge_et_execute_le_classeur_synthetique() -> None:
    chemin_demo = ROOT / "samples" / "demo_ohada_2025.xlsx"
    app = AppTest.from_file(str(APP_PATH), default_timeout=120)

    app.run()
    assert not app.exception
    assert app.checkbox[0].value is True

    app.button[0].click().run()

    assert not app.exception
    parametres = app.session_state["parametres_liasse"]
    resultat = app.session_state["res"]
    assert parametres["source_ohada"] == chemin_demo
    assert parametres["infos"]["ifu"] == "0000000000000"
    assert parametres["infos"]["denomination"] == "SOCIETE DEMO BTP SARL"
    assert resultat.fichier_sortie.exists()
    assert len(resultat.sha256_sortie) == 64

    classeur = load_workbook(
        resultat.fichier_sortie,
        read_only=True,
        data_only=True,
        keep_vba=True,
    )
    try:
        assert classeur["Export XML"]["G11"].value == "0000000000000"
    finally:
        classeur.close()
