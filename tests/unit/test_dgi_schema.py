import pytest
from pathlib import Path
from easyohada.infrastructure.dgi_schema import SchemaDGI

@pytest.fixture
def path_dgi():
    return Path("samples/DGI-Etats-Financiers-SN.xlsm")

def test_extraction_schema(path_dgi):
    schema = SchemaDGI.depuis_classeur(path_dgi)
    assert len(schema.tableaux) >= 57
    champs_total = sum(len(t.champs) for t in schema.tableaux)
    assert champs_total >= 3000

def test_par_ref(path_dgi):
    schema = SchemaDGI.depuis_classeur(path_dgi)
    
    # Cas avec alias : AD (ACTIF) -> BILAN
    champ_actif = schema.par_ref("AD", "NET")
    assert champ_actif is not None
    assert champ_actif.onglet_declare == "ACTIF"
    assert champ_actif.cellule_declare == "H11"
    assert champ_actif.onglet_reel == "BILAN"
    assert champ_actif.cellule_reelle == "H11"
    assert champ_actif.onglet == "BILAN" # via property
    
    # Cas sans alias : TA (RESULTAT) -> RESULTAT
    champ_res = schema.par_ref("TA", "NET")
    assert champ_res is not None
    assert champ_res.onglet_declare == "RESULTAT"
    assert champ_res.cellule_declare == "I11"
    assert champ_res.onglet_reel == "RESULTAT"
    assert champ_res.cellule_reelle == "I11"
    assert champ_res.onglet == "RESULTAT"

def test_extraire_ref():
    assert SchemaDGI._extraire_ref("NO_ACTIF", "NO_ACTIF_AD") == "AD"
    assert SchemaDGI._extraire_ref("NO_ACTIF", "NO_ACTIF_AJ_1") is None
    assert SchemaDGI._extraire_ref("NO_ACTIF", "NO_AUTRE_AD") is None

def test_json_idempotency(path_dgi, tmp_path):
    schema = SchemaDGI.depuis_classeur(path_dgi)
    json_path = tmp_path / "schema.json"
    schema.to_json(json_path)
    
    schema2 = SchemaDGI.depuis_json(json_path)
    assert schema2.source_hash == schema.source_hash
    assert len(schema2.tableaux) == len(schema.tableaux)
    assert schema2.tableaux[0].code == schema.tableaux[0].code

def test_cellules_a_formule(path_dgi):
    schema = SchemaDGI.depuis_classeur(path_dgi)
    formulas = schema.cellules_a_formule(path_dgi)
    assert len(formulas) > 0
    # On a découvert que ACTIF!H11 contient la formule =BILAN!H11
    assert ("ACTIF", "H11") in formulas
