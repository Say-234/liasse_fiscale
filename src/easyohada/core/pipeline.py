from __future__ import annotations

import datetime as dt
import hashlib
import json
import shutil
import time
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Literal

from easyohada.core.mappers import (
    NOTES_CONFIG,
    construire_index,
    lire_ohada,
    mapper_bilan,
    mapper_note2,
    mapper_note34,
    mapper_resultat,
    mapper_tft,
    mapper_toutes_notes,
    remplir_infos_entreprise,
)
from easyohada.core.ports import WorkbookWriter
from easyohada.domain.controles import (
    Appariement,
    ResultatControle,
    controler_coherence_resultat_net,
    controler_equilibre_bilan,
    controler_note_vs_ligne_referente,
    controler_tresorerie_vs_bilan,
    controler_variation_tresorerie,
)
from easyohada.domain.normalization import normaliser
from easyohada.infrastructure.dgi_schema import SchemaDGI


@dataclass
class ArbitrageHumain:
    feuille_dgi: str
    ligne_dgi: int
    action: Literal["valider", "rejeter", "corriger"]
    valeur_N_corrigee: float | None = None
    valeur_N1_corrigee: float | None = None
    commentaire: str = ""
    horodatage: str = field(default_factory=lambda: dt.datetime.now().isoformat(timespec="seconds"))
    ref_dgi: str | None = None


@dataclass
class ValidationHierarchique:
    preparateur_nom: str = ""
    preparateur_horodatage: str = ""
    reviseur_nom: str = ""
    reviseur_horodatage: str = ""
    statut: Literal["EN_ATTENTE_ARBITRAGE", "PREPARE_COLLABORATEUR", "VALIDE_CHEF_COMPTABLE"] = "EN_ATTENTE_ARBITRAGE"


@dataclass
class ResultatGeneration:
    fichier_sortie: Path
    fichier_backup: Path | None
    sha256_sortie: str
    mode_controle: Literal["brut", "assiste"]
    horodatage: str
    duree_generation_ms: int
    journal_appariement: list[Appariement]
    lignes_fuzzy: list[Appariement]
    controles: list[ResultatControle]
    validation: ValidationHierarchique
    arbitrages: list[ArbitrageHumain] = field(default_factory=list)

    @property
    def nb_anomalies(self) -> int:
        return sum(1 for c in self.controles if c.statut == "ANOMALIE")

    @property
    def telemetrie(self) -> dict[str, Any]:
        return {
            "horodatage": self.horodatage,
            "mode_controle": self.mode_controle,
            "duree_generation_ms": self.duree_generation_ms,
            "nb_lignes_appariees": len(self.journal_appariement),
            "nb_ref": sum(1 for a in self.journal_appariement if a.methode == "ref"),
            "nb_exact": sum(1 for a in self.journal_appariement if a.methode == "exact"),
            "nb_fuzzy": len(self.lignes_fuzzy),
            "nb_controles_total": len(self.controles),
            "nb_anomalies": self.nb_anomalies,
            "nb_non_verifiables": sum(1 for c in self.controles if c.statut == "NON_VERIFIABLE"),
            "sha256_sortie": self.sha256_sortie,
            "statut_validation": self.validation.statut,
        }

    def exporter_pack_audit_json(self) -> str:
        payload = {
            "telemetrie": self.telemetrie,
            "validation_hierarchique": asdict(self.validation),
            "arbitrages_humains": [asdict(a) for a in self.arbitrages],
            "controles": [
                {
                    "id": c.id,
                    "libelle": c.libelle,
                    "severite": c.severite,
                    "statut": c.statut,
                    "ecart": c.ecart,
                    "tolerance": c.tolerance,
                    "message": c.message,
                }
                for c in self.controles
            ],
            "lignes_fuzzy": [asdict(a) for a in self.lignes_fuzzy],
            "journal_appariement": [asdict(a) for a in self.journal_appariement],
        }
        return json.dumps(payload, ensure_ascii=False, indent=2)


def calculer_sha256(chemin: Path) -> str:
    h = hashlib.sha256()
    with chemin.open("rb") as f:
        for bloc in iter(lambda: f.read(65536), b""):
            h.update(bloc)
    return h.hexdigest()


def _executer_controles_vi1(
    ohada: dict[str, Any],
    journal: list[Appariement],
) -> list[ResultatControle]:
    resultats: list[ResultatControle] = []

    bilan = ohada.get("BILAN", [])
    res = ohada.get("RESULTAT", [])
    tft = ohada.get("TFT", [])

    idx_a, _ = construire_index(bilan, 0, 1, None, 5, 6, 9) if bilan else ({}, {})
    idx_p, _ = construire_index(bilan, 7, 8, None, 10, 11, 9) if bilan else ({}, {})
    idx_r, _ = construire_index(res, 0, 1, 2, 4, 5, 8) if res else ({}, {})
    idx_t, _ = construire_index(tft, 1, 2, None, 7, 8, 9) if tft else ({}, {})

    for col in ("N", "N1"):
        if "bz" in idx_a and "dz" in idx_p:
            resultats.extend(controler_equilibre_bilan(idx_a["bz"], idx_p["dz"], colonne=col))
        if "xi" in idx_r and "cj" in idx_p:
            resultats.extend(controler_coherence_resultat_net(idx_r["xi"], idx_p["cj"], colonne=col))
        if all(k in idx_t for k in ("zg", "zh", "za")):
            resultats.extend(controler_variation_tresorerie(idx_t["zg"], idx_t["zh"], idx_t["za"], colonne=col))
        if "zh" in idx_t and "bt" in idx_a and "dt" in idx_p:
            resultats.extend(controler_tresorerie_vs_bilan(idx_t["zh"], idx_a["bt"], idx_p["dt"], colonne=col))

    if journal:
        resultats.extend(controler_note_vs_ligne_referente(journal, colonne="N"))

    return resultats


def _appliquer_arbitrages(
    writer: WorkbookWriter,
    journal: list[Appariement],
    arbitrages: list[ArbitrageHumain],
) -> None:
    """Applique les corrections humaines aux cellules déjà appariées."""
    for arbitrage in arbitrages:
        if arbitrage.action != "corriger":
            continue

        correspondances = [
            app
            for app in journal
            if normaliser(app.feuille_dgi) == normaliser(arbitrage.feuille_dgi)
            and app.ligne_dgi == arbitrage.ligne_dgi
            and (
                arbitrage.ref_dgi is None
                or normaliser(app.ref_dgi) == normaliser(arbitrage.ref_dgi)
            )
        ]
        if len(correspondances) != 1:
            raise ValueError(
                f"Arbitrage ambigu ou sans appariement : "
                f"{arbitrage.feuille_dgi} ligne {arbitrage.ligne_dgi} "
                f"(référence {arbitrage.ref_dgi or 'absente'})."
            )
        app = correspondances[0]
        feuille = arbitrage.feuille_dgi.strip().upper()

        if feuille == "BILAN":
            ref = normaliser(arbitrage.ref_dgi or app.ref_dgi)
            if not ref:
                raise ValueError(
                    f"Référence DGI absente pour l'arbitrage BILAN ligne "
                    f"{arbitrage.ligne_dgi}."
                )
            refs_actif = normaliser(writer.read_cell("BILAN", arbitrage.ligne_dgi, 1))
            refs_passif = normaliser(writer.read_cell("BILAN", arbitrage.ligne_dgi, 10))
            if refs_actif == ref and refs_passif != ref:
                col_n, col_n1 = 8, 9
            elif refs_passif == ref and refs_actif != ref:
                col_n, col_n1 = 13, 14
            else:
                raise ValueError(
                    f"Référence {ref} introuvable ou ambiguë dans BILAN "
                    f"ligne {arbitrage.ligne_dgi}."
                )
        elif feuille in ("RESULTAT", "TFT"):
            col_n, col_n1 = 9, 10
        else:
            configuration = next(
                (
                    cfg
                    for cfg in NOTES_CONFIG
                    if cfg[1].strip().upper() == feuille
                ),
                None,
            )
            if configuration is None:
                raise ValueError(
                    f"Feuille non prise en charge pour un arbitrage : {feuille}."
                )
            col_n = configuration[7] + 1 if configuration[7] is not None else None
            col_n1 = configuration[8] + 1 if configuration[8] is not None else None

        valeurs = (
            (col_n, arbitrage.valeur_N_corrigee, "N"),
            (col_n1, arbitrage.valeur_N1_corrigee, "N-1"),
        )
        if all(valeur is None for _, valeur, _ in valeurs):
            raise ValueError(
                f"Aucun montant corrigé fourni pour {feuille} "
                f"ligne {arbitrage.ligne_dgi}."
            )
        for colonne, valeur, exercice in valeurs:
            if valeur is None:
                continue
            if colonne is None:
                raise ValueError(
                    f"La colonne {exercice} n'existe pas pour {feuille}."
                )
            if not writer.write_cell(
                feuille,
                arbitrage.ligne_dgi,
                colonne,
                valeur,
                allow_zero=True,
            ):
                raise ValueError(
                    f"Écriture de la correction {exercice} impossible pour "
                    f"{feuille} ligne {arbitrage.ligne_dgi}."
                )


def generer_liasse(
    source_ohada: Path,
    modele_dgi: Path,
    sortie_xlsm: Path,
    infos: dict[str, Any],
    writer: WorkbookWriter,
    schema: SchemaDGI | None = None,
    mode_controle: Literal["brut", "assiste"] = "assiste",
    faire_backup: bool = True,
    arbitrages: list[ArbitrageHumain] | None = None,
    validation: ValidationHierarchique | None = None,
    log_fn=lambda _: None,
) -> ResultatGeneration:
    t0 = time.perf_counter()

    fichier_backup: Path | None = None
    if faire_backup:
        fichier_backup = modele_dgi.with_name(f"{modele_dgi.stem}_BACKUP{modele_dgi.suffix}")
        if modele_dgi.resolve() != fichier_backup.resolve():
            shutil.copy2(modele_dgi, fichier_backup)

    ohada = lire_ohada(source_ohada)
    journal: list[Appariement] = []

    remplir_infos_entreprise(writer, infos, log_fn=log_fn)
    mapper_bilan(ohada, writer, log_fn=log_fn, journal=journal)
    mapper_resultat(ohada, writer, log_fn=log_fn, journal=journal)
    mapper_tft(ohada, writer, log_fn=log_fn, journal=journal)
    mapper_note34(ohada, writer, log_fn=log_fn)
    mapper_note2(writer, log_fn=log_fn)
    mapper_toutes_notes(ohada, writer, schema, log_fn=log_fn, journal=journal)

    liste_arbitrages = arbitrages or []
    if liste_arbitrages:
        _appliquer_arbitrages(writer, journal, liste_arbitrages)

    writer.save(sortie_xlsm)
    sha256 = calculer_sha256(sortie_xlsm)

    lignes_fuzzy = [a for a in journal if a.methode == "fuzzy"]
    controles = _executer_controles_vi1(ohada, journal) if mode_controle == "assiste" else []

    duree_ms = int((time.perf_counter() - t0) * 1000)
    val_etat = validation or ValidationHierarchique(
        statut="EN_ATTENTE_ARBITRAGE" if (mode_controle == "assiste" and lignes_fuzzy and not liste_arbitrages) else "PREPARE_COLLABORATEUR"
    )

    return ResultatGeneration(
        fichier_sortie=sortie_xlsm,
        fichier_backup=fichier_backup,
        sha256_sortie=sha256,
        mode_controle=mode_controle,
        horodatage=dt.datetime.now().isoformat(timespec="seconds"),
        duree_generation_ms=duree_ms,
        journal_appariement=journal,
        lignes_fuzzy=lignes_fuzzy,
        controles=controles,
        validation=val_etat,
        arbitrages=liste_arbitrages,
    )
