from __future__ import annotations

import csv
import datetime as dt
import io
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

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
from easyohada.domain.controles import ResultatControle, SourceValeur
from easyohada.infrastructure.dgi_schema import SchemaDGI

SAMPLE_OHADA = ROOT / "samples" / "demo_ohada_2025.xlsx"
SAMPLE_DGI = ROOT / "samples" / "DGI-Etats-Financiers-BJ.xlsm"
SCHEMA_PATH = ROOT / "mappings" / "dgi_bj_2024.json"


def _regenerer_liasse(
    parametres: dict[str, Any],
    arbitrages: list[ArbitrageHumain],
    validation: ValidationHierarchique,
) -> ResultatGeneration:
    with OoxmlPatchWriter(parametres["modele_dgi"]) as writer:
        return generer_liasse(
            parametres["source_ohada"],
            parametres["modele_dgi"],
            parametres["sortie_xlsm"],
            parametres["infos"],
            writer,
            schema=parametres["schema"],
            mode_controle=parametres["mode_controle"],
            faire_backup=False,
            arbitrages=arbitrages,
            validation=validation,
        )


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
        "Charger le jeu de démonstration synthétique",
        value=SAMPLE_OHADA.exists() and SAMPLE_DGI.exists(),
    )

    if not utiliser_demo:
        up_ohada = st.file_uploader("États financiers OHADA (.xlsx)", type=["xlsx", "xlsm"])
        up_dgi = st.file_uploader("Modèle vierge DGI (.xlsm)", type=["xlsm"])
    else:
        up_ohada = None
        up_dgi = None
        st.info("Jeu de démonstration synthétique prêt : SOCIETE DEMO BTP SARL.")

    st.subheader("Identification entreprise")
    ifu = st.text_input("IFU", value="0000000000000")
    denomination = st.text_input("Dénomination", value="SOCIETE DEMO BTP SARL")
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

    schema = SchemaDGI.depuis_json(SCHEMA_PATH) if SCHEMA_PATH.exists() else None
    sortie_xlsm = work_dir / f"Liasse_DGI_{ifu or 'TEST'}.xlsm"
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
    parametres_liasse = {
        "source_ohada": path_ohada,
        "modele_dgi": path_dgi,
        "sortie_xlsm": sortie_xlsm,
        "infos": infos,
        "schema": schema,
        "mode_controle": mode_controle,
    }

    with st.spinner("Génération et exécution des contrôles..."):
        res = _regenerer_liasse(
            parametres_liasse,
            arbitrages=[],
            validation=ValidationHierarchique(),
        )

    st.session_state["parametres_liasse"] = parametres_liasse
    st.session_state["res"] = res
    st.session_state["t_fin_gen"] = time.perf_counter()
    st.session_state["arbitrages_ok"] = False
    st.session_state["arbitrages_list"] = []
    st.session_state["validation_finale"] = ValidationHierarchique()

res: ResultatGeneration | None = st.session_state.get("res")

if res is not None:
    tel = res.telemetrie
    controles_verifiables = [
        ctrl for ctrl in res.controles if ctrl.statut in ("OK", "ANOMALIE")
    ]
    ecarts = [ctrl for ctrl in controles_verifiables if ctrl.statut == "ANOMALIE"]
    controles_conformes = sum(1 for ctrl in controles_verifiables if ctrl.statut == "OK")
    if res.mode_controle == "assiste" and not ecarts:
        st.session_state["arbitrages_ok"] = True

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Temps génération", f"{tel['duree_generation_ms']} ms")
    c2.metric("Lignes appariées", tel["nb_lignes_appariees"])
    c3.metric("Contrôles vérifiables", len(controles_verifiables))
    c4.metric("Conformes", controles_conformes)
    c5.metric("Écarts constatés", len(ecarts))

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
        tab_ctrl, tab_arbitrage, tab_technique, tab_validation = st.tabs([
            "1. Contrôles de cohérence (VI 1)",
            f"2. Arbitrage des écarts ({len(ecarts)})",
            "3. Piste d'audit technique",
            "4. Validation hiérarchique (VI 2)",
        ])

        with tab_ctrl:
            lignes_ctrl = []
            for ctrl in controles_verifiables:
                badge = {"OK": "Conforme", "ANOMALIE": "Écart"}[ctrl.statut]
                lignes_ctrl.append({
                    "Contrôle": ctrl.libelle,
                    "Statut": badge,
                    "Écart (FCFA)": round(ctrl.ecart, 2),
                    "Diagnostic": ctrl.message,
                })
            if lignes_ctrl:
                st.dataframe(
                    lignes_ctrl,
                    width="stretch",
                    hide_index=True,
                    alt="Contrôles de cohérence vérifiables et écarts constatés",
                )
            else:
                st.info("Aucun contrôle vérifiable à afficher.")

        ecarts_par_ligne: dict[
            tuple[str, int], tuple[SourceValeur, list[ResultatControle]]
        ] = {}
        ecarts_sans_source: list[ResultatControle] = []
        for ctrl in ecarts:
            if not ctrl.sources:
                ecarts_sans_source.append(ctrl)
                continue
            source = ctrl.sources[0]
            cle = (source.feuille, source.ligne)
            if cle not in ecarts_par_ligne:
                ecarts_par_ligne[cle] = (source, [])
            ecarts_par_ligne[cle][1].append(ctrl)

        with tab_arbitrage:
            if not ecarts:
                st.success("Aucun écart constaté ne nécessite d'arbitrage.")
                st.session_state["arbitrages_ok"] = True
            else:
                st.info("L'arbitrage porte uniquement sur les écarts relevés par les contrôles.")
                if ecarts_sans_source:
                    st.error(
                        "Certains écarts ne comportent pas de source DGI traçable; "
                        "ils ne peuvent pas être arbitrés dans ce formulaire."
                    )

                decisions_saisies: list[
                    tuple[SourceValeur, str, float | None, float | None, str]
                ] = []
                with st.form("arbitrages_controles"):
                    for idx, (_, (source, controles_ligne)) in enumerate(
                        ecarts_par_ligne.items()
                    ):
                        st.markdown(
                            f"**{source.feuille} — ligne {source.ligne} : "
                            f"{source.libelle}**"
                        )
                        for ctrl in controles_ligne:
                            st.write(f"{ctrl.libelle} — {ctrl.message}")
                        action_label = st.selectbox(
                            "Décision",
                            [
                                "À décider",
                                "Confirmer le constat",
                                "Rejeter le constat",
                                "Corriger les montants",
                            ],
                            key=f"arb_controle_{idx}",
                        )
                        valeur_n = None
                        valeur_n1 = None
                        col_n, col_n1 = st.columns(2)
                        valeur_n = col_n.number_input(
                            "Montant corrigé N (si correction)",
                            value=None,
                            step=1.0,
                            key=f"arb_n_{idx}",
                        )
                        valeur_n1 = col_n1.number_input(
                            "Montant corrigé N-1 (si correction)",
                            value=None,
                            step=1.0,
                            key=f"arb_n1_{idx}",
                        )
                        commentaire = st.text_input(
                            "Commentaire (facultatif)",
                            key=f"arb_commentaire_{idx}",
                        )
                        decisions_saisies.append(
                            (source, action_label, valeur_n, valeur_n1, commentaire)
                        )

                    prep_nom = st.text_input(
                        "Nom du préparateur",
                        value="Collaborateur 1",
                        key="nom_preparateur",
                    )
                    submitted = st.form_submit_button(
                        "Enregistrer les arbitrages",
                        type="primary",
                    )

                if submitted:
                    action_par_libelle = {
                        "Confirmer le constat": "valider",
                        "Rejeter le constat": "rejeter",
                        "Corriger les montants": "corriger",
                    }
                    non_decides = [
                        decision
                        for decision in decisions_saisies
                        if decision[1] == "À décider"
                    ]
                    corrections_vides = [
                        decision
                        for decision in decisions_saisies
                        if decision[1] == "Corriger les montants"
                        and decision[2] is None
                        and decision[3] is None
                    ]
                    if ecarts_sans_source:
                        st.error("Tous les écarts doivent disposer d'une source traçable.")
                    elif non_decides:
                        st.error("Choisissez une décision pour chaque écart.")
                    elif corrections_vides:
                        st.error("Saisissez au moins un montant corrigé.")
                    else:
                        decisions = [
                            ArbitrageHumain(
                                feuille_dgi=source.feuille,
                                ligne_dgi=source.ligne,
                                ref_dgi=source.ref,
                                action=action_par_libelle[action_label],
                                valeur_N_corrigee=valeur_n,
                                valeur_N1_corrigee=valeur_n1,
                                commentaire=commentaire,
                            )
                            for source, action_label, valeur_n, valeur_n1, commentaire
                            in decisions_saisies
                        ]
                        validation_preparee = ValidationHierarchique(
                            preparateur_nom=prep_nom,
                            preparateur_horodatage=dt.datetime.now().isoformat(
                                timespec="seconds"
                            ),
                            statut="PREPARE_COLLABORATEUR",
                        )
                        try:
                            with st.spinner("Application des arbitrages au classeur..."):
                                res = _regenerer_liasse(
                                    st.session_state["parametres_liasse"],
                                    decisions,
                                    validation_preparee,
                                )
                        except (OSError, ValueError, KeyError) as exc:
                            st.error(f"Impossible d'appliquer les arbitrages : {exc}")
                            st.stop()
                        st.session_state["res"] = res
                        st.session_state["arbitrages_list"] = decisions
                        st.session_state["arbitrages_ok"] = True
                        st.session_state["validation_finale"] = validation_preparee
                        st.success(
                            f"Arbitrages enregistrés par {prep_nom} "
                            f"à {validation_preparee.preparateur_horodatage}."
                        )
                        st.rerun()

        with tab_technique:
            st.subheader("Contrôles non vérifiables")
            controles_non_verifiables = [
                ctrl for ctrl in res.controles if ctrl.statut == "NON_VERIFIABLE"
            ]
            if controles_non_verifiables:
                lignes_non_verifiables = [
                    {
                        "Contrôle": ctrl.libelle,
                        "Diagnostic": ctrl.message,
                    }
                    for ctrl in controles_non_verifiables
                ]
                st.dataframe(
                    lignes_non_verifiables,
                    width="stretch",
                    hide_index=True,
                    alt="Contrôles dont les données ne permettent pas une vérification",
                )
            else:
                st.info("Aucun contrôle non vérifiable.")

            st.subheader("Journal technique des rapprochements")
            filtre = st.selectbox(
                "Filtrer par méthode",
                ["Toutes", "ref", "exact", "fuzzy"],
                key="filtre_methode_appariement",
            )
            lignes_j = [
                {
                    "Feuille": a.feuille_dgi,
                    "Ligne": a.ligne_dgi,
                    "Méthode": a.methode,
                    "Score": round(a.score * 100, 1) if a.score is not None else 100.0,
                    "Libellé DGI": a.libelle_dgi,
                    "Libellé OHADA": a.libelle_source_ohada,
                    "N": "" if a.valeur_N is None else str(a.valeur_N),
                    "N-1": "" if a.valeur_N1 is None else str(a.valeur_N1),
                }
                for a in res.journal_appariement
                if filtre == "Toutes" or a.methode == filtre
            ]
            st.dataframe(
                lignes_j,
                width="stretch",
                hide_index=True,
                alt="Journal technique des rapprochements entre lignes DGI et OHADA",
            )

        with tab_validation:
            st.subheader("Supervision hiérarchique")
            val = st.session_state["validation_finale"]
            if not st.session_state.get("arbitrages_ok"):
                st.info("L'export final attend l'arbitrage des écarts constatés.")
            rev_nom = st.text_input(
                "Nom du réviseur (chef comptable)",
                value="Chef Comptable",
            )
            if st.button(
                "Valider la liasse pour télédéclaration DGI",
                disabled=not st.session_state.get("arbitrages_ok"),
            ):
                validation_validee = ValidationHierarchique(
                    preparateur_nom=val.preparateur_nom,
                    preparateur_horodatage=val.preparateur_horodatage,
                    reviseur_nom=rev_nom,
                    reviseur_horodatage=dt.datetime.now().isoformat(
                        timespec="seconds"
                    ),
                    statut="VALIDE_CHEF_COMPTABLE",
                )
                try:
                    with st.spinner("Régénération du classeur final validé..."):
                        res = _regenerer_liasse(
                            st.session_state["parametres_liasse"],
                            st.session_state.get("arbitrages_list", []),
                            validation_validee,
                        )
                except (OSError, ValueError, KeyError) as exc:
                    st.error(f"Impossible de finaliser la liasse : {exc}")
                    st.stop()
                st.session_state["res"] = res
                st.session_state["validation_finale"] = validation_validee
                st.session_state["duree_arbitrage_s"] = round(
                    time.perf_counter() - st.session_state["t_fin_gen"], 2
                )
                st.success(
                    f"Liasse approuvée par {rev_nom} "
                    f"(durée arbitrage : {st.session_state['duree_arbitrage_s']} s)."
                )
                st.rerun()

            verrouille = val.statut != "VALIDE_CHEF_COMPTABLE"
            if verrouille:
                st.info("L'export final est verrouillé jusqu'à la validation du Chef comptable.")
            else:
                buf_csv = io.StringIO()
                writer_csv = csv.DictWriter(
                    buf_csv,
                    fieldnames=list(tel.keys()) + ["duree_arbitrage_s"],
                )
                writer_csv.writeheader()
                row_csv = dict(tel)
                row_csv["duree_arbitrage_s"] = st.session_state.get(
                    "duree_arbitrage_s", 0
                )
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
