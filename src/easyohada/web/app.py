from __future__ import annotations

import csv
import datetime as dt
import io
import sys
import tempfile
import time
from pathlib import Path

import streamlit as st

ROOT = Path(__file__).resolve().parents[3]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from easyohada.adapters.ooxml_writer import OoxmlPatchWriter
from easyohada.core.pipeline import (
    ArbitrageHumain,
    ResultatGeneration,
    ValidationHierarchique,
    generer_liasse,
)
from easyohada.infrastructure.dgi_schema import SchemaDGI

SAMPLE_OHADA = ROOT / "samples" / "OHADAr HF 2025.xlsx"
SAMPLE_DGI = ROOT / "samples" / "DGI-Etats-Financiers-BJ.xlsm"
SCHEMA_PATH = ROOT / "mappings" / "dgi_bj_2024.json"

st.set_page_config(page_title="easyOHADA — Contrôle interne DGI", layout="wide")
st.title("easyOHADA — Préparation supervisée de la liasse fiscale DGI")
st.caption("Outil expérimental Master 2 CGAF · Contrôle interne, piste d'audit et supervision hiérarchique")

with st.sidebar:
    st.header("Paramètres du test")
    mode_label = st.radio(
        "Mode de fonctionnement (Volet 1)",
        ["Supervisé (Contrôles VI 1 & VI 2 actifs)", "Brut (Avant — sans rapport d'anomalies)"],
    )
    mode_controle = "assiste" if mode_label.startswith("Supervisé") else "brut"

    utiliser_demo = st.checkbox(
        "Charger le dossier de test anonymisé",
        value=SAMPLE_OHADA.exists() and SAMPLE_DGI.exists(),
    )

    if not utiliser_demo:
        up_ohada = st.file_uploader("États financiers OHADA (.xlsx)", type=["xlsx", "xlsm"])
        up_dgi = st.file_uploader("Modèle vierge DGI (.xlsm)", type=["xlsm"])
    else:
        up_ohada = None
        up_dgi = None
        st.info("Dossier anonymisé prêt : OHADAr + Modèle DGI Bénin.")

    st.subheader("Identification entreprise")
    ifu = st.text_input("IFU", value="1111111111111")
    denomination = st.text_input("Dénomination", value="PME TEST ANONYMISEE SARL")
    date_du = st.text_input("Exercice du (JJ/MM/AAAA)", value="01/01/2025")
    date_au = st.text_input("Exercice au (JJ/MM/AAAA)", value="31/12/2025")

lancer = st.button("Générer et analyser la liasse", type="primary")

if lancer:
    work_dir = Path(tempfile.mkdtemp(prefix="easyohada_"))
    if utiliser_demo:
        path_ohada = SAMPLE_OHADA
        path_dgi = SAMPLE_DGI
    else:
        if not up_ohada or not up_dgi:
            st.error("Veuillez fournir les deux classeurs (.xlsx et .xlsm) ou activer le dossier de test.")
            st.stop()
        path_ohada = work_dir / up_ohada.name
        path_ohada.write_bytes(up_ohada.getvalue())
        path_dgi = work_dir / up_dgi.name
        path_dgi.write_bytes(up_dgi.getvalue())

    sortie_xlsm = work_dir / f"Liasse_DGI_{ifu or 'TEST'}.xlsm"
    schema = SchemaDGI.depuis_json(SCHEMA_PATH) if SCHEMA_PATH.exists() else None
    infos = {
        "ifu": ifu,
        "denomination": denomination,
        "date_ex_du": date_du,
        "date_ex_au": date_au,
        "date_ex_clos": date_au,
        "forme_jur_code": "1",
        "regime_code": "1",
        "pays_siege_code": "3",
    }

    with st.spinner("Génération et exécution des contrôles..."):
        with OoxmlPatchWriter(path_dgi) as writer:
            res = generer_liasse(
                path_ohada,
                path_dgi,
                sortie_xlsm,
                infos,
                writer,
                schema=schema,
                mode_controle=mode_controle,
                faire_backup=False,
            )

    st.session_state["res"] = res
    st.session_state["t_fin_gen"] = time.perf_counter()
    st.session_state["arbitrages_ok"] = False
    st.session_state["validation_finale"] = ValidationHierarchique()

res: ResultatGeneration | None = st.session_state.get("res")

if res is not None:
    tel = res.telemetrie
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Temps génération", f"{tel['duree_generation_ms']} ms")
    c2.metric("Lignes appariées", tel["nb_lignes_appariees"])
    c3.metric("Exactes (REF/Libellé)", tel["nb_ref"] + tel["nb_exact"])
    c4.metric("Floues à arbitrer", tel["nb_fuzzy"])
    c5.metric("Anomalies VI 1", tel["nb_anomalies"])

    st.caption(f"Empreinte SHA-256 du fichier généré : `{res.sha256_sortie}`")

    if res.mode_controle == "brut":
        st.warning("Mode Brut (Avant) actif : aucun contrôle de cohérence ni arbitrage exigé.")
        st.download_button(
            "Télécharger la liasse brute (.xlsm)",
            data=res.fichier_sortie.read_bytes(),
            file_name=res.fichier_sortie.name,
            mime="application/vnd.ms-excel.sheet.macroEnabled.12",
        )
    else:
        tab_ctrl, tab_fuzzy, tab_audit = st.tabs([
            "1. Contrôles de cohérence (VI 1)",
            f"2. Arbitrage humain ({len(res.lignes_fuzzy)} floues)",
            "3. Piste d'audit & Validation (VI 2)",
        ])

        with tab_ctrl:
            lignes_ctrl = []
            for ctrl in res.controles:
                badge = {"OK": "✅ Conforme", "ANOMALIE": "⚠️ Écart", "NON_VERIFIABLE": "ℹ️ Non vérifiable"}.get(ctrl.statut, ctrl.statut)
                lignes_ctrl.append({
                    "Code": ctrl.id,
                    "Contrôle": ctrl.libelle,
                    "Statut": badge,
                    "Écart (FCFA)": round(ctrl.ecart, 2),
                    "Diagnostic": ctrl.message,
                })
            st.dataframe(lignes_ctrl, use_container_width=True, hide_index=True)

        with tab_fuzzy:
            if not res.lignes_fuzzy:
                st.success("Aucune ligne rapprochée par logique floue : 100 % des lignes sont exactes.")
                st.session_state["arbitrages_ok"] = True
            else:
                st.info("Vérifiez chaque ligne rapprochée approximativement (score < 100 %) avant de valider.")
                decisions: list[ArbitrageHumain] = []
                for idx, item in enumerate(res.lignes_fuzzy):
                    score_pct = round((item.score or 0) * 100, 1)
                    col_a, col_b = st.columns([3, 1])
                    with col_a:
                        st.markdown(
                            f"**{item.feuille_dgi} (L{item.ligne_dgi})** — DGI : `{item.libelle_dgi}` "
                            f"→ OHADA : `{item.libelle_source_ohada}` (**{score_pct}%** | "
                            f"N={item.valeur_N}, N-1={item.valeur_N1})"
                        )
                    with col_b:
                        action = st.selectbox(
                            "Décision",
                            ["valider", "rejeter", "corriger"],
                            key=f"arb_{idx}",
                            label_visibility="collapsed",
                        )
                    decisions.append(ArbitrageHumain(feuille_dgi=item.feuille_dgi, ligne_dgi=item.ligne_dgi, action=action))

                prep_nom = st.text_input("Nom du Préparateur (Collaborateur)", value="Collaborateur 1")
                if st.button("Enregistrer les arbitrages (Étape 1/2)"):
                    st.session_state["arbitrages_list"] = decisions
                    st.session_state["arbitrages_ok"] = True
                    val = st.session_state["validation_finale"]
                    val.preparateur_nom = prep_nom
                    val.preparateur_horodatage = dt.datetime.now().isoformat(timespec="seconds")
                    val.statut = "PREPARE_COLLABORATEUR"
                    st.success(f"Arbitrages enregistrés par {prep_nom} à {val.preparateur_horodatage}.")

        with tab_audit:
            st.subheader("Journal comptable des rapprochements")
            filtre = st.selectbox("Filtrer par méthode", ["Toutes", "ref", "exact", "fuzzy"])
            lignes_j = [
                {
                    "Feuille": a.feuille_dgi,
                    "Ligne": a.ligne_dgi,
                    "Méthode": a.methode,
                    "Score": round(a.score * 100, 1) if a.score is not None else 100.0,
                    "Libellé DGI": a.libelle_dgi,
                    "Libellé OHADA": a.libelle_source_ohada,
                    "N": a.valeur_N,
                    "N-1": a.valeur_N1,
                }
                for a in res.journal_appariement
                if filtre == "Toutes" or a.methode == filtre
            ]
            st.dataframe(lignes_j, use_container_width=True, hide_index=True)

            st.subheader("Supervision hiérarchique (Étape 2/2)")
            val = st.session_state["validation_finale"]
            rev_nom = st.text_input("Nom du Réviseur (Chef comptable)", value="Chef Comptable")
            if st.button("Valider la liasse pour télédéclaration DGI", disabled=not st.session_state.get("arbitrages_ok")):
                val.reviseur_nom = rev_nom
                val.reviseur_horodatage = dt.datetime.now().isoformat(timespec="seconds")
                val.statut = "VALIDE_CHEF_COMPTABLE"
                res.validation = val
                res.arbitrages = st.session_state.get("arbitrages_list", [])
                st.session_state["duree_arbitrage_s"] = round(time.perf_counter() - st.session_state["t_fin_gen"], 2)
                st.success(f"Liasse approuvée par {rev_nom} (durée arbitrage : {st.session_state['duree_arbitrage_s']} s).")

            verrouille = val.statut != "VALIDE_CHEF_COMPTABLE"
            if verrouille:
                st.info("L'export final est verrouillé jusqu'à la validation du Chef comptable.")
            else:
                buf_csv = io.StringIO()
                writer_csv = csv.DictWriter(buf_csv, fieldnames=list(tel.keys()) + ["duree_arbitrage_s"])
                writer_csv.writeheader()
                row_csv = dict(tel)
                row_csv["duree_arbitrage_s"] = st.session_state.get("duree_arbitrage_s", 0)
                writer_csv.writerow(row_csv)

                col_d1, col_d2, col_d3 = st.columns(3)
                col_d1.download_button(
                    "1. Liasse DGI (.xlsm)",
                    data=res.fichier_sortie.read_bytes(),
                    file_name=res.fichier_sortie.name,
                    mime="application/vnd.ms-excel.sheet.macroEnabled.12",
                )
                col_d2.download_button(
                    "2. Pack d'audit OECCA (.json)",
                    data=res.exporter_pack_audit_json(),
                    file_name=f"pack_audit_{ifu or 'TEST'}.json",
                    mime="application/json",
                )
                col_d3.download_button(
                    "3. Télémétrie terrain (.csv)",
                    data=buf_csv.getvalue(),
                    file_name=f"telemetrie_{ifu or 'TEST'}.csv",
                    mime="text/csv",
                )
