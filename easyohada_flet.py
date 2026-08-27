"""
⚠️ PROTOTYPE EXPLORATOIRE, ABANDONNÉ le 2026-08-27 au profit de Tkinter
   (easyOHADA.py) — conservé pour référence uniquement.

   Ne PAS considérer ce fichier comme du code actif à maintenir. L'app
   réelle est Tkinter (voir easyOHADA.py, classe LiasseApp) : c'est elle
   qui reçoit corrections et évolutions. Ce fichier n'a jamais été branché
   au backend (run_import() n'est pas appelé, cf. section "ÉTAT DE CE
   FICHIER" ci-dessous) et ne le sera pas. Motif de l'abandon : plusieurs
   incompatibilités d'API entre versions de Flet rencontrées pendant le
   développement (FilePicker, Dropdown, classes géométrie Border/Padding/
   Margin/Alignment...), une régression de défilement non résolue sur les
   menus déroulants, et une préférence exprimée pour la palette sombre
   d'origine de Tkinter une fois l'app vue tourner réellement.

easyOHADA — Assistant de génération de liasse fiscale DGI (Bénin)
Interface Flet, construite à partir du design "L'Excellence OHADA"
(Stitch) — cf. C:\\Users\\Salim\\Documents\\PROJET\\HF_site\\
stitch_assistant_liasse_dgi_b_nin pour les maquettes de référence.

Pour exécuter :
    pip install flet
    flet run easyohada_flet.py

ÉTAT DE CE FICHIER — à lire avant de considérer que c'est branché :
- L'interface est complète et fonctionnelle (navigation, sélection de
  fichiers réels, formulaire entreprise, options, récapitulatif,
  rapport de vérification, historique avec recherche).
- La génération elle-même (étape "Lancer" → "Confirmer et générer") est
  SIMULÉE (délai + nom de fichier construit), elle n'appelle PAS encore
  easyOHADA.run_import(). C'est un chantier séparé, volontairement pas
  fait ici pour ne pas mélanger refonte UI et intégration COM/Excel.
- Le rapport de vérification (étape 4) affiche des données de
  démonstration au format exact de `ResultatControle`
  (src/easyohada/domain/controles.py : id, libelle, statut, message) —
  pour brancher le vrai rapport, remplacer `_resultats_verification_demo()`
  par les résultats réels des contrôles Sprint 3 (aucun n'est encore
  câblé dans run_import(), cf. PLAN_PRODUCTION.md).
- Les listes de nomenclature DGI (forme juridique, régime fiscal, pays,
  code activité) sont des ébauches courtes marquées "DEMO" — les vraies
  listes officielles existent déjà dans easyOHADA.py
  (FORMES_JURIDIQUES_LABELS, REGIMES_FISCAUX_LABELS, PAYS_LABELS,
  CODES_ACTIVITE_LABELS) et doivent remplacer ces ébauches avant mise en
  production.
"""

import asyncio
import os
from datetime import datetime

import flet as ft

# ─────────────────────────────────────────────────────────────────────────
# Jetons de design — valeurs exactes du design system "L'Excellence OHADA"
# ─────────────────────────────────────────────────────────────────────────
PRIMARY = "#00288E"
PRIMARY_CONTAINER = "#1E40AF"
SECONDARY = "#0051D5"
BACKGROUND = "#F7F9FB"
SURFACE_WHITE = "#FFFFFF"
SURFACE_LOW = "#F1F5F9"
BORDER_SUBTLE = "#E2E8F0"
SUCCESS_GREEN = "#10B981"
WARNING_AMBER = "#F59E0B"
ERROR_RED = "#EF4444"
TEXT_MAIN = "#191C1E"
TEXT_MUTED = "#444653"
OUTLINE = "#757684"
OUTLINE_VARIANT = "#C4C5D5"

AMBIENT_SHADOW = ft.BoxShadow(
    blur_radius=12, spread_radius=0, offset=ft.Offset(0, 4),
    color="#0D1E40AF",  # bleu primaire très dilué, cf. DESIGN.md
)

# Nomenclatures DGI — ÉBAUCHES DE DÉMONSTRATION, à remplacer par les
# vraies listes officielles déjà présentes dans easyOHADA.py avant mise
# en production (FORMES_JURIDIQUES_LABELS, REGIMES_FISCAUX_LABELS,
# PAYS_LABELS, CODES_ACTIVITE_LABELS).
FORMES_JURIDIQUES_DEMO = ["SARL", "SA", "SU", "GIE", "Entreprise Individuelle", "Autre"]
REGIMES_FISCAUX_DEMO = ["Réel Normal (RN)", "Réel Simplifié (RS)", "TPS", "Autre"]
PAYS_DEMO = ["Bénin", "Togo", "Côte d'Ivoire", "Niger", "Burkina Faso", "Sénégal", "Autre"]
TYPE_CONTROLE_DEMO = [
    "Entité sous contrôle public",
    "Entité sous contrôle privé national",
    "Entité sous contrôle privé étranger",
]
CODES_ACTIVITE_DEMO = ["BTP, Matériaux de construction", "Commerce général", "Services", "Industrie", "Autre"]


def main(page: ft.Page):
    page.title = "easyOHADA — Générateur de liasse fiscale OHADA"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.window.width = 1140
    page.window.height = 900
    page.window.min_width = 1000
    page.window.min_height = 800
    # page.window.center() est une coroutine dans cette version de Flet et
    # main() est synchrone ici — centrage cosmétique, pas essentiel, omis
    # plutôt que de restructurer main() en async pour ça seul.
    page.bgcolor = BACKGROUND
    page.padding = 0
    page.fonts = {"Inter": "https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700"}
    page.theme = ft.Theme(font_family="Inter")

    # ── État de l'application ───────────────────────────────────────────
    current_step = 1
    files = {"ohada": None, "dgi_vierge": None, "dest_dir": None}
    company_data: dict[str, str] = {}
    expanded_sections = {"exercice": True}
    options = {"backup": True, "entreprise": True, "financier": True}
    generated_file_path = {"value": None}
    has_anomaly = True  # démo : passer à False pour voir l'état "succès"
    history_search = {"value": ""}

    history_data = [
        {"date": "12/10/2024", "entreprise": "TECHNO AFRIQUE SARL", "ifu": "1234567890ABCD", "ok": True},
        {"date": "08/10/2024", "entreprise": "BTP CONSTRUCTION CI", "ifu": "9876543210XYZW", "ok": False},
        {"date": "25/09/2024", "entreprise": "AGRO INDUSTRIE SA", "ifu": "4561237890QWER", "ok": True},
        {"date": "14/09/2024", "entreprise": "SERVICES LOGISTIQUES PLUS", "ifu": "7418529630MNBV", "ok": False},
    ]

    REQUIRED_FIELDS = ["denomination", "adresse", "ifu", "date_ex_du", "date_ex_au"]

    # ── Sélecteurs de fichiers ───────────────────────────────────────────
    # Flet 0.86 : FilePicker n'utilise plus on_result — pick_files()/
    # get_directory_path() sont des coroutines à awaiter qui renvoient
    # directement le résultat.
    fp_files = ft.FilePicker()
    fp_dir = ft.FilePicker()
    # FilePicker est un Service dans cette version de Flet, pas un overlay
    # (page.services est une liste simple, comme page.overlay)
    page.services.extend([fp_files, fp_dir])

    def make_pick_file_handler(target_key: str, extensions: list[str]):
        async def handler(e):
            result = await fp_files.pick_files(file_type=ft.FilePickerFileType.CUSTOM, allowed_extensions=extensions)
            if result:
                files[target_key] = result[0].path
                update_view()
        return handler

    def make_pick_dir_handler(target_key: str):
        async def handler(e):
            result = await fp_dir.get_directory_path()
            if result:
                files[target_key] = result
                update_view()
        return handler

    # ── Résultats de vérification (DONNÉES DE DÉMONSTRATION) ────────────
    # Même forme que ResultatControle (src/easyohada/domain/controles.py) :
    # id, libelle, statut ("OK"/"ANOMALIE"), message. À remplacer par les
    # vrais résultats une fois les contrôles Sprint 3 câblés dans
    # run_import() — cf. note en tête de fichier.
    def _resultats_verification_demo() -> list[dict]:
        ok = [
            {"id": "ARI-01", "libelle": "Équilibre du bilan", "message": "Bilan équilibré : Actif net = 45 320 000, Passif net = 45 320 000."},
            {"id": "ARI-06", "libelle": "Cohérence de la variation de trésorerie (TFT)", "message": "Variation de trésorerie cohérente : 6 625 578 (clôture 6 625 578 - ouverture 0)."},
            {"id": "ARI-07", "libelle": "Cohérence trésorerie TFT vs bilan", "message": "Trésorerie nette cohérente avec le bilan."},
            {"id": "COH-06", "libelle": "NOTE 7 ↔ BILAN Clients", "message": "NOTE 7 cohérente avec BILAN Clients : 31 012 624 = \"TOTAL BRUT CLIENTS\" (31 012 624)."},
            {"id": "FICHE-R4", "libelle": "FICHE R4 — NOTE 7", "message": "NOTE 7 : cohérent — case \"A\" cochée et note effectivement remplie."},
            {"id": "REC-02", "libelle": "Feuilles obligatoires présentes", "message": "Toutes les feuilles obligatoires (BILAN, RESULTAT, TFT, FICHE R1-R4) sont présentes."},
            {"id": "REC-08", "libelle": "Ventilation d'activité = 100%", "message": "Ventilation de l'activité cohérente : total = 100%."},
        ]
        anomalies = [
            {
                "id": "ARI-03",
                "libelle": "Cohérence du résultat net (compte de résultat = bilan)",
                "message": (
                    "Résultat net incohérent : Compte de résultat = 6 620 798, "
                    "Bilan = 6 618 200, écart = 2 598."
                ),
            },
        ]
        return anomalies + ok if has_anomaly else ok

    # ── Aides de construction d'interface ────────────────────────────────
    def _card(*, content, padding=24, border_color=BORDER_SUBTLE, shadow=True) -> ft.Container:
        return ft.Container(
            bgcolor=SURFACE_WHITE, border=ft.Border.all(1, border_color),
            border_radius=8, padding=padding,
            shadow=AMBIENT_SHADOW if shadow else None,
            content=content,
        )

    def _icon(name, color=PRIMARY, size=20):
        return ft.Icon(name, color=color, size=size)

    def _champ(spec: dict) -> ft.Container:
        key, label = spec["key"], spec["label"]
        required = spec.get("required", False)
        options_list = spec.get("options")
        libelle = label + (" *" if required else "")

        if options_list:
            field = ft.Dropdown(
                value=company_data.get(key) or None,
                options=[ft.dropdown.Option(o) for o in options_list],
                bgcolor=SURFACE_LOW, border_color=BORDER_SUBTLE,
                border_radius=4, height=40, text_size=14,
                on_select=lambda e, k=key: company_data.__setitem__(k, e.control.value),
            )
        else:
            field = ft.TextField(
                value=company_data.get(key, ""),
                hint_text=spec.get("hint", ""),
                bgcolor=SURFACE_LOW, border_color=BORDER_SUBTLE,
                focused_border_color=PRIMARY, border_radius=4,
                height=40, content_padding=ft.Padding.symmetric(horizontal=12),
                text_size=14,
                on_change=lambda e, k=key: company_data.__setitem__(k, e.control.value),
            )
        return ft.Container(
            col={"sm": 12, "md": 6},
            content=ft.Column(spacing=4, controls=[
                ft.Text(libelle, size=13, color=TEXT_MUTED),
                field,
            ]),
        )

    def _section_accordion(spec: dict) -> ft.Container:
        key = spec["key"]
        is_open = expanded_sections.get(key, False)
        specs = spec["fields"]
        rempli = sum(1 for f in specs if (company_data.get(f["key"]) or "").strip())
        total = len(specs)

        def _toggle(e):
            expanded_sections[key] = not expanded_sections.get(key, False)
            update_view()

        header = ft.Container(
            padding=20, border_radius=ft.BorderRadius.only(top_left=8, top_right=8) if is_open else 8,
            bgcolor=SURFACE_WHITE, on_click=_toggle,
            content=ft.Row(alignment=ft.MainAxisAlignment.SPACE_BETWEEN, controls=[
                ft.Row(spacing=12, controls=[
                    _icon(spec["icon"], color=PRIMARY if is_open else OUTLINE),
                    ft.Text(spec["title"], size=16, weight=ft.FontWeight.W_600, color=TEXT_MAIN),
                ]),
                ft.Row(spacing=16, controls=[
                    ft.Container(
                        padding=ft.Padding.symmetric(horizontal=8, vertical=4), border_radius=4,
                        bgcolor="#0D00288E" if is_open else SURFACE_LOW,
                        content=ft.Text(f"{rempli}/{total} champs remplis", size=11, weight=ft.FontWeight.BOLD,
                                        color=PRIMARY if is_open else TEXT_MUTED),
                    ),
                    ft.Icon(ft.Icons.EXPAND_MORE if is_open else ft.Icons.CHEVRON_RIGHT, color=TEXT_MUTED),
                ]),
            ]),
        )

        body = ft.Container(
            padding=ft.Padding.only(left=20, right=20, top=4, bottom=20),
            border=ft.Border.only(top=ft.BorderSide(1, BORDER_SUBTLE)),
            content=ft.ResponsiveRow(run_spacing=16, spacing=24, controls=[_champ(f) for f in specs]),
        ) if is_open else None

        return ft.Container(
            border=ft.Border.all(1, BORDER_SUBTLE),
            border_radius=8, bgcolor=SURFACE_WHITE,
            shadow=AMBIENT_SHADOW if is_open else None,
            content=ft.Column(spacing=0, controls=[c for c in [header, body] if c]),
        )

    SECTIONS = [
        {"key": "exercice", "icon": ft.Icons.CALENDAR_MONTH, "title": "Exercice fiscal", "fields": [
            {"key": "date_ex_du", "label": "Date de début", "hint": "JJ/MM/AAAA", "required": True},
            {"key": "date_ex_au", "label": "Date de fin", "hint": "JJ/MM/AAAA", "required": True},
            {"key": "date_ex_clos", "label": "Date de clôture", "hint": "JJ/MM/AAAA"},
            {"key": "date_arrete", "label": "Date d'arrêté des comptes", "hint": "JJ/MM/AAAA"},
            {"key": "duree_mois", "label": "Durée en mois", "hint": "12"},
            {"key": "exercice_prec_clos", "label": "Exercice précédent clos le", "hint": "JJ/MM/AAAA"},
            {"key": "duree_prec", "label": "Durée exercice précédent", "hint": "12"},
        ]},
        {"key": "identification", "icon": ft.Icons.BADGE, "title": "Identification", "fields": [
            {"key": "denomination", "label": "Dénomination sociale", "required": True},
            {"key": "sigle", "label": "Sigle usuel"},
            {"key": "adresse", "label": "Adresse complète", "required": True},
            {"key": "ifu", "label": "IFU", "required": True},
            {"key": "centre_depot", "label": "Centre de dépôt"},
        ]},
        {"key": "contact", "icon": ft.Icons.CONTACT_MAIL, "title": "Contact & coordonnées", "fields": [
            {"key": "telephone", "label": "Téléphone"},
            {"key": "email", "label": "Email"},
            {"key": "ville", "label": "Ville"},
            {"key": "bp", "label": "Boîte postale"},
            {"key": "code_postal", "label": "Code postal"},
        ]},
        {"key": "legal", "icon": ft.Icons.GAVEL, "title": "Identification légale", "fields": [
            {"key": "greffe", "label": "Greffe"},
            {"key": "num_rc", "label": "N° Registre du Commerce"},
            {"key": "num_caisse", "label": "N° Caisse sociale"},
            {"key": "code_activite", "label": "Code activité"},
            {"key": "activite_desc", "label": "Description de l'activité"},
            {"key": "num_repertoire", "label": "N° Répertoire des entités"},
            {"key": "num_importateur", "label": "N° Code importateur"},
        ]},
        {"key": "signataire", "icon": ft.Icons.DRAW, "title": "Signataire & approbation", "fields": [
            {"key": "signataire", "label": "Nom du signataire"},
            {"key": "qualite_sign", "label": "Qualité du signataire"},
            {"key": "date_signature", "label": "Date de signature", "hint": "JJ/MM/AAAA"},
            {"key": "approbation_ag", "label": "Approbation AG (Oui/Non)", "hint": "Oui"},
        ]},
        {"key": "comptable", "icon": ft.Icons.CALCULATE, "title": "Comptable inscrit à l'Ordre", "fields": [
            {"key": "comptable_nom", "label": "Nom du comptable"},
            {"key": "comptable_adr", "label": "Adresse du comptable"},
            {"key": "comptable_tel", "label": "Téléphone du comptable"},
            {"key": "comptable_email", "label": "Email du comptable"},
        ]},
        {"key": "banques", "icon": ft.Icons.ACCOUNT_BALANCE, "title": "Banques & domiciliations", "fields": [
            {"key": "banque1_nom", "label": "Banque 1 (Nom)"},
            {"key": "banque1_cpt", "label": "Compte 1 (N°)"},
            {"key": "banque2_nom", "label": "Banque 2 (Nom)"},
            {"key": "banque2_cpt", "label": "Compte 2 (N°)"},
            {"key": "banque3_nom", "label": "Banque 3 (Nom)"},
            {"key": "banque3_cpt", "label": "Compte 3 (N°)"},
        ]},
        {"key": "dirigeants", "icon": ft.Icons.GROUPS, "title": "Dirigeants & administrateurs", "fields": [
            {"key": "dir_nom", "label": "Nom et prénom (dirigeant principal)"},
            {"key": "dir_nat", "label": "Nationalité", "hint": "EX: Béninoise"},
            {"key": "dir_qual", "label": "Qualité / Titre", "hint": "EX: Gérant"},
            {"key": "dir_ifu", "label": "IFU du dirigeant"},
            {"key": "dir_adr", "label": "Adresse complète"},
            {"key": "ca1_nom", "label": "Nom et prénom (administrateur)"},
            {"key": "ca1_str", "label": "Structure représentée"},
            {"key": "ca1_qual", "label": "Qualité", "hint": "EX: Administrateur"},
            {"key": "ca1_adr", "label": "Adresse"},
        ]},
        {"key": "statut", "icon": ft.Icons.VERIFIED, "title": "Statut", "fields": [
            {"key": "forme_jur_code", "label": "Forme juridique", "options": FORMES_JURIDIQUES_DEMO},
            {"key": "regime_code", "label": "Régime fiscal", "options": REGIMES_FISCAUX_DEMO},
            {"key": "pays_siege_code", "label": "Pays du siège social", "options": PAYS_DEMO},
            {"key": "type_controle", "label": "Type de contrôle", "options": TYPE_CONTROLE_DEMO},
            {"key": "premiere_annee", "label": "Première année d'exercice", "hint": "AAAA"},
            {"key": "nb_etablissements", "label": "Nb établissements dans le pays"},
            {"key": "nb_etab_compta", "label": "Nb établissements hors du pays"},
        ]},
        {"key": "activite", "icon": ft.Icons.TRENDING_UP, "title": "Activité de l'entité", "fields": [
            {"key": "code_activite_r2", "label": "Code nomenclature d'activité", "options": CODES_ACTIVITE_DEMO},
            {"key": "activite_desc_r2", "label": "Désignation précise de l'activité"},
            {"key": "ca_activite", "label": "CA HT ou VA (montant)"},
        ]},
    ]

    # ── En-tête & stepper ─────────────────────────────────────────────
    def go_to_step(step_idx):
        nonlocal current_step
        current_step = step_idx
        update_view()

    header = ft.Container(
        height=64, bgcolor=SURFACE_WHITE,
        border=ft.Border.only(bottom=ft.BorderSide(1, BORDER_SUBTLE)),
        padding=ft.Padding.symmetric(horizontal=32),
        content=ft.Row(alignment=ft.MainAxisAlignment.SPACE_BETWEEN, vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[
                            ft.Text("easyOHADA", size=22, weight=ft.FontWeight.BOLD, color=PRIMARY),
                            ft.TextButton(
                                content=ft.Row(spacing=8, controls=[
                                    ft.Icon(ft.Icons.HISTORY, color=PRIMARY, size=18),
                                    ft.Text("Mes déclarations", size=13, weight=ft.FontWeight.W_600, color=PRIMARY),
                                ]),
                                on_click=lambda e: go_to_step(5),
                            ),
                        ]),
    )

    def build_stepper():
        if current_step == 5:
            return [ft.Container()]
        steps = [(1, "FICHIERS"), (2, "ENTREPRISE"), (3, "LANCER"), (4, "RÉSULTAT")]
        items = []
        for idx, name in steps:
            is_done = idx < current_step
            is_active = idx == current_step
            if is_done:
                circle = ft.Container(width=32, height=32, border_radius=16, bgcolor=PRIMARY,
                                       alignment=ft.Alignment.CENTER,
                                       content=ft.Icon(ft.Icons.CHECK, color=ft.Colors.WHITE, size=16))
                text_col = PRIMARY
            elif is_active:
                circle = ft.Container(width=32, height=32, border_radius=16, border=ft.Border.all(2, PRIMARY),
                                       bgcolor=SURFACE_WHITE, alignment=ft.Alignment.CENTER,
                                       content=ft.Text(str(idx), color=PRIMARY, weight=ft.FontWeight.BOLD, size=14))
                text_col = PRIMARY
            else:
                circle = ft.Container(width=32, height=32, border_radius=16, border=ft.Border.all(2, OUTLINE_VARIANT),
                                       bgcolor=SURFACE_WHITE, alignment=ft.Alignment.CENTER,
                                       content=ft.Text(str(idx), color=OUTLINE, size=14))
                text_col = OUTLINE
            items.append(ft.Column(horizontal_alignment=ft.CrossAxisAlignment.CENTER, spacing=6, controls=[
                circle, ft.Text(name, size=11, weight=ft.FontWeight.BOLD, color=text_col),
            ]))
            if idx < 4:
                items.append(ft.Container(width=80, height=2, bgcolor=PRIMARY if idx < current_step else BORDER_SUBTLE,
                                           margin=ft.Margin.only(bottom=16)))
        return items

    stepper_bar = ft.Row(alignment=ft.MainAxisAlignment.CENTER, controls=build_stepper())
    stepper_container = ft.Container(height=80, bgcolor=SURFACE_WHITE,
                                      border=ft.Border.only(bottom=ft.BorderSide(1, BORDER_SUBTLE)),
                                      alignment=ft.Alignment.CENTER, content=stepper_bar)

    content_area = ft.Container(expand=True, padding=32)

    # ── Étape 1 : Fichiers ────────────────────────────────────────────
    def _fichier_input(label, icon, target_key, extensions=None, is_dir=False):
        chemin = files.get(target_key)
        nom_affiche = os.path.basename(chemin) if chemin else (
            "Sélectionnez un dossier de sortie..." if is_dir else "Aucun fichier sélectionné...")
        return ft.Column(spacing=6, controls=[
            ft.Row(spacing=4, controls=[
                ft.Icon(icon, size=16, color=TEXT_MUTED),
                ft.Text(label.upper(), size=11, weight=ft.FontWeight.BOLD, color=TEXT_MUTED),
            ]),
            ft.Row(controls=[
                ft.Container(expand=True, height=40, bgcolor=SURFACE_LOW, border=ft.Border.all(1, BORDER_SUBTLE),
                             border_radius=4, padding=ft.Padding.symmetric(horizontal=12),
                             alignment=ft.Alignment.CENTER_LEFT,
                             content=ft.Text(nom_affiche, size=13, color=TEXT_MAIN if chemin else OUTLINE,
                                              overflow=ft.TextOverflow.ELLIPSIS)),
                ft.OutlinedButton(
                    "Parcourir…",
                    style=ft.ButtonStyle(color=PRIMARY, side=ft.BorderSide(1, PRIMARY)),
                    on_click=make_pick_dir_handler(target_key) if is_dir
                    else make_pick_file_handler(target_key, extensions),
                ),
            ]),
        ])

    def build_step1():
        tout_selectionne = all(files.values())

        checklist = _card(content=ft.Column(spacing=16, controls=[
            ft.Text("Pré-requis", size=16, weight=ft.FontWeight.W_600),
            *[
                ft.Row(spacing=12, vertical_alignment=ft.CrossAxisAlignment.START, controls=[
                    _icon(icon, size=20),
                    ft.Column(spacing=0, controls=[
                        ft.Text(titre, size=14, weight=ft.FontWeight.W_500),
                        ft.Text(sous_titre, size=11, color=TEXT_MUTED),
                    ]),
                ])
                for icon, titre, sous_titre in [
                    (ft.Icons.TABLE_CHART, "Export comptable .xlsx", "Balance générale"),
                    (ft.Icons.DESCRIPTION, "Modèle DGI vierge .xlsm", "Format officiel requis"),
                    (ft.Icons.FOLDER, "Dossier destination", "Emplacement d'enregistrement"),
                ]
            ],
        ]))

        astuce = _card(content=ft.Column(spacing=12, horizontal_alignment=ft.CrossAxisAlignment.STRETCH, controls=[
            ft.Row(spacing=8, controls=[ft.Icon(ft.Icons.LIGHTBULB, color=WARNING_AMBER),
                                         ft.Text("Astuce", size=16, weight=ft.FontWeight.W_600)]),
            ft.Text("Vous avez déjà rempli une déclaration l'an dernier ?", size=13, color=TEXT_MUTED),
            ft.OutlinedButton("Importer les informations →", icon=ft.Icons.UPLOAD_FILE,
                               style=ft.ButtonStyle(color=TEXT_MUTED, side=ft.BorderSide(1, BORDER_SUBTLE))),
        ]))

        colonne_gauche = ft.Column(col={"md": 4}, spacing=24, controls=[
            ft.Column(spacing=8, controls=[
                ft.Text("Initialisation", size=22, weight=ft.FontWeight.W_600),
                ft.Text("Pour commencer, préparez ces 3 éléments indispensables pour la génération "
                        "de vos états financiers.", size=14, color=TEXT_MUTED),
            ]),
            checklist, astuce,
        ])

        formulaire = _card(content=ft.Column(spacing=20, controls=[
            _fichier_input("Export comptable (Balance)", ft.Icons.TABLE_CHART, "ohada", ["xlsx", "xlsm"]),
            ft.Divider(height=1, color="#F1F5F9"),
            _fichier_input("Modèle DGI (liasse vierge)", ft.Icons.DESCRIPTION, "dgi_vierge", ["xlsm"]),
            ft.Divider(height=1, color="#F1F5F9"),
            _fichier_input("Dossier de destination", ft.Icons.FOLDER_OPEN, "dest_dir", is_dir=True),
        ]))

        colonne_droite = ft.Column(col={"md": 8}, spacing=16, controls=[
            formulaire,
            ft.Row(alignment=ft.MainAxisAlignment.END, controls=[
                ft.FilledButton("Continuer", icon=ft.Icons.ARROW_FORWARD, disabled=not tout_selectionne,
                                 style=ft.ButtonStyle(bgcolor=PRIMARY_CONTAINER if tout_selectionne else SURFACE_LOW),
                                 on_click=lambda e: go_to_step(2)),
            ]),
        ])

        return ft.ResponsiveRow(spacing=20, controls=[colonne_gauche, colonne_droite])

    # ── Étape 2 : Entreprise ──────────────────────────────────────────
    def build_step2():
        champs_manquants = [f for f in REQUIRED_FIELDS if not (company_data.get(f) or "").strip()]
        peut_continuer = not champs_manquants

        carte_profil = _card(content=ft.Row(
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN, vertical_alignment=ft.CrossAxisAlignment.CENTER,
            wrap=True, controls=[
                ft.Column(spacing=6, controls=[
                    ft.Text("Profil entreprise", size=11, weight=ft.FontWeight.BOLD, color=TEXT_MUTED),
                    ft.Dropdown(hint_text="Sélectionner un profil existant…", width=340, height=40, text_size=13,
                                bgcolor=SURFACE_LOW, border_color=BORDER_SUBTLE, border_radius=4,
                                options=[]),
                ]),
                ft.Row(spacing=8, controls=[
                    ft.OutlinedButton("Charger", icon=ft.Icons.UPLOAD,
                                       style=ft.ButtonStyle(color=TEXT_MAIN, side=ft.BorderSide(1, BORDER_SUBTLE))),
                    ft.OutlinedButton("Nouveau", icon=ft.Icons.ADD,
                                       style=ft.ButtonStyle(color=PRIMARY, side=ft.BorderSide(1, PRIMARY))),
                    ft.FilledButton("Enregistrer", icon=ft.Icons.SAVE,
                                     style=ft.ButtonStyle(bgcolor=PRIMARY)),
                    ft.OutlinedButton("Supprimer", icon=ft.Icons.DELETE,
                                       style=ft.ButtonStyle(color=ERROR_RED, side=ft.BorderSide(1, ERROR_RED))),
                ]),
            ]))

        sections = ft.Column(spacing=12, controls=[_section_accordion(s) for s in SECTIONS])

        barre_actions = ft.Container(
            padding=ft.Padding.symmetric(vertical=16), border=ft.Border.only(top=ft.BorderSide(1, BORDER_SUBTLE)),
            content=ft.Row(alignment=ft.MainAxisAlignment.SPACE_BETWEEN, vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            controls=[
                                ft.TextButton("← Retour", on_click=lambda e: go_to_step(1)),
                                ft.Row(spacing=12, controls=[
                                    ft.Text(f"{len(champs_manquants)} champ(s) requis manquant(s)", size=12,
                                             color=ERROR_RED) if champs_manquants else ft.Container(),
                                    ft.FilledButton("Continuer", icon=ft.Icons.ARROW_FORWARD, disabled=not peut_continuer,
                                                     style=ft.ButtonStyle(
                                                         bgcolor=PRIMARY_CONTAINER if peut_continuer else SURFACE_LOW),
                                                     on_click=lambda e: go_to_step(3)),
                                ]),
                            ]))

        # Un seul Column expand+scroll, contenu ET barre d'actions inclus
        # (pas de barre fixée en bas) — structure imbriquée expand+scroll
        # à deux niveaux abandonnée : soupçonnée de causer une page vide
        # côté client (Flutter) sur cette version de Flet.
        return ft.Column(spacing=24, scroll=ft.ScrollMode.AUTO, expand=True, controls=[
            carte_profil, sections, barre_actions,
        ])

    # ── Étape 3 : Lancer ──────────────────────────────────────────────
    dlg_recap = ft.AlertDialog(modal=True, content=ft.Container())  # contenu réel injecté par _ouvrir_recap()
    snack_info = ft.SnackBar(content=ft.Text(""))
    page.overlay.extend([dlg_recap, snack_info])

    def _toggle_option(key):
        def handler(e):
            options[key] = e.control.value
            update_view()
        return handler

    def _fermer_recap(e=None):
        dlg_recap.open = False
        page.update()

    async def _confirmer_generation(e):
        dlg_recap.open = False
        page.update()
        content_area.content = _vue_generation_en_cours()
        page.update()
        await asyncio.sleep(1.6)
        nom = (company_data.get("denomination") or "Entreprise").strip().replace(" ", "_")
        annee = datetime.now().year
        generated_file_path["value"] = os.path.join(files["dest_dir"] or ".", f"Liasse_{nom}_{annee}.xlsm")
        go_to_step(4)

    def _vue_generation_en_cours():
        return ft.Column(expand=True, alignment=ft.MainAxisAlignment.CENTER,
                          horizontal_alignment=ft.CrossAxisAlignment.CENTER, spacing=20, controls=[
                              ft.ProgressRing(color=PRIMARY, width=48, height=48),
                              ft.Text("Génération de la liasse en cours…", size=15, color=TEXT_MUTED),
                          ])

    def _ouvrir_recap(e):
        debut = company_data.get("date_ex_du") or "—"
        fin = company_data.get("date_ex_au") or "—"
        denom = company_data.get("denomination") or "cette entreprise"

        options_actives = []
        if options["backup"]:
            options_actives.append(("Sauvegarde de sécurité", "Une copie du fichier DGI sera conservée (une seule version, remplacée à chaque import)."))
        if options["entreprise"]:
            options_actives.append(("Informations entreprise", "GARDE, FICHE R1/R2/R3 seront renseignées."))
        if options["financier"]:
            options_actives.append(("Données financières", "BILAN, RESULTAT, TFT et NOTES seront remplis."))

        lignes_options = [
            ft.Row(spacing=10, vertical_alignment=ft.CrossAxisAlignment.START, controls=[
                ft.Icon(ft.Icons.CHECK_CIRCLE, color=SUCCESS_GREEN, size=18),
                ft.Column(spacing=0, controls=[
                    ft.Text(t, size=13, weight=ft.FontWeight.W_500),
                    ft.Text(s, size=11, color=TEXT_MUTED),
                ]),
            ]) for t, s in options_actives
        ] if options_actives else [ft.Text("Aucune option active.", size=12, color=TEXT_MUTED)]

        dlg_recap.content = ft.Container(width=560, content=ft.Column(spacing=20, tight=True, controls=[
            ft.Text(
                f"Vous allez générer la liasse fiscale pour {denom}, concernant l'exercice du {debut} au {fin}.",
                size=14, color=TEXT_MUTED),
            ft.Container(bgcolor=BACKGROUND, border=ft.Border.all(1, BORDER_SUBTLE), border_radius=8, padding=16,
                         content=ft.Column(spacing=12, controls=[
                             ft.Text("Options actives", size=14, weight=ft.FontWeight.W_600),
                             *lignes_options,
                         ])),
        ]))
        dlg_recap.actions = [
            ft.OutlinedButton("Modifier", on_click=_fermer_recap),
            ft.FilledButton("Confirmer et générer", icon=ft.Icons.AUTORENEW,
                             style=ft.ButtonStyle(bgcolor=PRIMARY), on_click=_confirmer_generation),
        ]
        dlg_recap.open = True
        page.update()

    def _option_row(label, description, key):
        return ft.Container(padding=ft.Padding.symmetric(vertical=12),
                             border=ft.Border.only(bottom=ft.BorderSide(1, "#F1F5F9")),
                             content=ft.Row(alignment=ft.MainAxisAlignment.SPACE_BETWEEN, controls=[
                                 ft.Column(spacing=2, expand=True, controls=[
                                     ft.Text(label, size=14, weight=ft.FontWeight.W_500),
                                     ft.Text(description, size=12, color=TEXT_MUTED),
                                 ]),
                                 ft.Switch(value=options[key], active_color=PRIMARY_CONTAINER,
                                           on_change=_toggle_option(key)),
                             ]))

    def build_step3():
        carte_options = _card(content=ft.Column(spacing=0, controls=[
            ft.Text("Paramètres de traitement", size=16, weight=ft.FontWeight.W_600),
            ft.Container(height=8),
            _option_row("Créer une sauvegarde de sécurité",
                        "Une copie du fichier DGI est conservée et remplacée à chaque nouvel import "
                        "(une seule version, jamais d'accumulation).", "backup"),
            _option_row("Remplir les informations de l'entreprise",
                        "Injecte les données saisies à l'étape précédente (GARDE, FICHE R1/R2/R3).", "entreprise"),
            _option_row("Remplir les données financières",
                        "Reporte les soldes de votre export comptable vers le bilan, le résultat et le TFT.",
                        "financier"),
        ]))

        panneau_droit = ft.Column(col={"md": 4}, spacing=12, controls=[
            _card(content=ft.Column(spacing=16, horizontal_alignment=ft.CrossAxisAlignment.STRETCH, controls=[
                ft.Row(spacing=8, controls=[ft.Icon(ft.Icons.INFO, color=PRIMARY),
                                             ft.Text("Prêt pour la génération", size=15, weight=ft.FontWeight.W_600)]),
                ft.Text("L'assistant va procéder à une série de contrôles de cohérence "
                        "(équilibre du bilan, résultat net, trésorerie…) avant de générer le document final.",
                        size=13, color=TEXT_MUTED),
                ft.FilledButton("Vérifier et générer ma liasse", icon=ft.Icons.ARROW_FORWARD,
                                 style=ft.ButtonStyle(bgcolor=PRIMARY_CONTAINER),
                                 on_click=_ouvrir_recap),
            ])),
            ft.Container(bgcolor=SURFACE_LOW, border=ft.Border.all(1, BORDER_SUBTLE), border_radius=8, padding=16,
                         content=ft.Column(spacing=8, controls=[
                             ft.Text("FICHIERS DÉTECTÉS", size=11, weight=ft.FontWeight.BOLD, color=TEXT_MUTED),
                             *[
                                 ft.Row(spacing=8, controls=[ft.Icon(ft.Icons.CHECK_CIRCLE, color=SUCCESS_GREEN, size=16),
                                                              ft.Text(os.path.basename(files[k]), size=12,
                                                                       overflow=ft.TextOverflow.ELLIPSIS)])
                                 for k in ("ohada", "dgi_vierge") if files.get(k)
                             ],
                         ])),
        ])

        entete = ft.Column(spacing=4, controls=[
            ft.Text("Options de génération", size=22, weight=ft.FontWeight.W_600),
            ft.Text("Configurez les paramètres avant de lancer la vérification et la génération de votre liasse.",
                    size=13, color=TEXT_MUTED),
        ])

        return ft.Column(spacing=20, controls=[
            entete,
            ft.ResponsiveRow(spacing=20, controls=[
                ft.Column(col={"md": 8}, controls=[carte_options]),
                panneau_droit,
            ]),
        ])

    # ── Étape 4 : Résultat ────────────────────────────────────────────
    def _ouvrir_fichier(e=None):
        chemin = generated_file_path["value"]
        if chemin and os.path.exists(chemin):
            try:
                os.startfile(chemin)  # Windows uniquement, cohérent avec la plateforme cible
            except OSError:
                pass
        else:
            snack_info.content = ft.Text("Le fichier généré n'est pas encore disponible (génération simulée dans cette version).")
            snack_info.open = True
            page.update()

    def _nouvel_import(e=None):
        nonlocal has_anomaly
        for k in files:
            files[k] = None
        company_data.clear()
        generated_file_path["value"] = None
        go_to_step(1)

    def build_step4():
        resultats = _resultats_verification_demo()
        # _resultats_verification_demo() place la ou les anomalies en tête
        # de liste (cf. son propre code) — à remplacer par un vrai filtre
        # sur statut=="ANOMALIE" une fois les contrôles réels câblés.
        anomalies = resultats[:1] if has_anomaly else []
        verifies = resultats[1:] if has_anomaly else resultats

        if not anomalies:
            return ft.Column(expand=True, alignment=ft.MainAxisAlignment.CENTER,
                              horizontal_alignment=ft.CrossAxisAlignment.CENTER, controls=[
                                  ft.Container(bgcolor=SURFACE_WHITE, border=ft.Border.all(1, BORDER_SUBTLE),
                                               border_radius=16, padding=40, width=680, shadow=AMBIENT_SHADOW,
                                               content=ft.Column(horizontal_alignment=ft.CrossAxisAlignment.STRETCH,
                                                                  spacing=16, controls=[
                                                   ft.Container(width=96, height=96, border_radius=48,
                                                                bgcolor="#1A10B981", alignment=ft.Alignment.CENTER,
                                                                content=ft.Icon(ft.Icons.CHECK_CIRCLE, color=SUCCESS_GREEN, size=56)),
                                                   ft.Text("Votre liasse fiscale est prête et cohérente.", size=22,
                                                            weight=ft.FontWeight.W_600, text_align=ft.TextAlign.CENTER),
                                                   ft.Text("Les données ont été traitées avec succès selon les normes "
                                                            "OHADA. Aucun problème de cohérence n'a été détecté.",
                                                            size=13, color=TEXT_MUTED, text_align=ft.TextAlign.CENTER),
                                                   ft.Container(bgcolor=BACKGROUND, border=ft.Border.all(1, BORDER_SUBTLE),
                                                                border_radius=8, padding=16,
                                                                content=ft.Row(spacing=12, controls=[
                                                                    ft.Container(bgcolor=SURFACE_WHITE, border=ft.Border.all(1, BORDER_SUBTLE),
                                                                                 border_radius=6, padding=10,
                                                                                 content=ft.Icon(ft.Icons.DESCRIPTION, color=PRIMARY)),
                                                                    ft.Column(spacing=0, controls=[
                                                                        ft.Text(os.path.basename(generated_file_path["value"] or "Liasse.xlsm"),
                                                                                 size=14, weight=ft.FontWeight.W_600),
                                                                        ft.Text(f"Généré le {datetime.now().strftime('%d %B %Y')}", size=11, color=TEXT_MUTED),
                                                                    ]),
                                                                ])),
                                                   ft.Row(alignment=ft.MainAxisAlignment.CENTER, spacing=12, controls=[
                                                       ft.FilledButton("Ouvrir le fichier", icon=ft.Icons.FILE_OPEN,
                                                                        style=ft.ButtonStyle(bgcolor=PRIMARY_CONTAINER),
                                                                        on_click=_ouvrir_fichier),
                                                       ft.OutlinedButton("Nouvel import", icon=ft.Icons.ADD,
                                                                          style=ft.ButtonStyle(color=SECONDARY, side=ft.BorderSide(1, SECONDARY)),
                                                                          on_click=_nouvel_import),
                                                   ]),
                                               ])),
                              ])

        # État "à vérifier" — jamais bloquant : la liasse est déjà générée
        expanded = {"warn": True, "ok": False}

        def _toggle(key):
            def h(e):
                expanded[key] = not expanded[key]
                update_view()
            return h

        bloc_verifies = ft.Container(
            border=ft.Border.all(1, BORDER_SUBTLE), border_radius=8, bgcolor=SURFACE_WHITE,
            content=ft.Column(spacing=0, controls=[
                ft.Container(padding=16, on_click=_toggle("ok"), content=ft.Row(
                    alignment=ft.MainAxisAlignment.SPACE_BETWEEN, controls=[
                        ft.Row(spacing=10, controls=[ft.Icon(ft.Icons.CHECK_CIRCLE, color=SUCCESS_GREEN),
                                                      ft.Text("Points vérifiés", size=14, weight=ft.FontWeight.W_600),
                                                      ft.Container(bgcolor=SURFACE_LOW, border_radius=12,
                                                                   padding=ft.Padding.symmetric(horizontal=8, vertical=2),
                                                                   content=ft.Text(f"{len(verifies)} vérification(s) passée(s)", size=11, color=TEXT_MUTED))]),
                        ft.Icon(ft.Icons.EXPAND_MORE if expanded["ok"] else ft.Icons.CHEVRON_RIGHT, color=TEXT_MUTED),
                    ])),
                ft.Container(
                    padding=ft.Padding.only(left=16, right=16, bottom=16),
                    border=ft.Border.only(top=ft.BorderSide(1, BORDER_SUBTLE)),
                    content=ft.Column(spacing=8, controls=[
                        ft.Row(spacing=8, vertical_alignment=ft.CrossAxisAlignment.START, controls=[
                            ft.Icon(ft.Icons.CHECK, color=SUCCESS_GREEN, size=16),
                            ft.Text(r["message"], size=13, color=TEXT_MUTED, expand=True),
                        ]) for r in verifies
                    ]),
                ) if expanded["ok"] else ft.Container(),
            ]))

        bloc_alertes = ft.Container(
            border=ft.Border.all(1, BORDER_SUBTLE), border_radius=8, bgcolor=SURFACE_WHITE,
            content=ft.Column(spacing=0, controls=[
                ft.Container(padding=16, bgcolor=SURFACE_LOW, on_click=_toggle("warn"), content=ft.Row(
                    alignment=ft.MainAxisAlignment.SPACE_BETWEEN, controls=[
                        ft.Row(spacing=10, controls=[ft.Icon(ft.Icons.WARNING, color=WARNING_AMBER),
                                                      ft.Text("À vérifier avant dépôt", size=14, weight=ft.FontWeight.BOLD)]),
                        ft.Icon(ft.Icons.EXPAND_MORE if expanded["warn"] else ft.Icons.CHEVRON_RIGHT, color=TEXT_MUTED),
                    ])),
                ft.Container(
                    padding=16, border=ft.Border.only(top=ft.BorderSide(1, BORDER_SUBTLE)),
                    content=ft.Column(spacing=12, controls=[
                        ft.Container(bgcolor=BACKGROUND, border=ft.Border.all(1, "#33F59E0B"), border_radius=8,
                                     padding=16, content=ft.Row(spacing=12, vertical_alignment=ft.CrossAxisAlignment.START, controls=[
                                         ft.Icon(ft.Icons.WARNING_AMBER, color=WARNING_AMBER),
                                         ft.Column(expand=True, spacing=4, controls=[
                                             ft.Text(r["libelle"], size=14, weight=ft.FontWeight.W_600),
                                             ft.Text(r["message"], size=13, color=TEXT_MUTED),
                                         ]),
                                     ])) for r in anomalies
                    ]),
                ) if expanded["warn"] else ft.Container(),
            ]))

        return ft.Column(spacing=16, controls=[
            ft.Row(alignment=ft.MainAxisAlignment.SPACE_BETWEEN, controls=[
                ft.Column(spacing=4, controls=[
                    ft.Text("Rapport de vérification", size=22, weight=ft.FontWeight.W_600),
                    ft.Text("L'analyse de vos données comptables est terminée.", size=13, color=TEXT_MUTED),
                ]),
                ft.Row(spacing=12, controls=[
                    ft.OutlinedButton("Nouvel import", on_click=_nouvel_import,
                                       style=ft.ButtonStyle(color=PRIMARY, side=ft.BorderSide(1, PRIMARY))),
                    ft.FilledButton("Ouvrir le fichier", icon=ft.Icons.FILE_OPEN,
                                     style=ft.ButtonStyle(bgcolor=PRIMARY_CONTAINER), on_click=_ouvrir_fichier),
                ]),
            ]),
            ft.Container(bgcolor="#1AF59E0B", border=ft.Border.all(1, "#33F59E0B"), border_radius=8, padding=16,
                         content=ft.Row(spacing=12, controls=[
                             ft.Icon(ft.Icons.WARNING, color=WARNING_AMBER, size=28),
                             ft.Column(spacing=2, controls=[
                                 ft.Text(f"{len(anomalies)} point(s) à vérifier", size=14, weight=ft.FontWeight.BOLD),
                                 ft.Text("Ceci est une information, pas un blocage : vous pouvez déposer la liasse "
                                          "telle quelle si vous jugez ces points normaux.", size=12, color=TEXT_MUTED),
                             ]),
                         ])),
            bloc_alertes, bloc_verifies,
        ])

    # ── Historique ────────────────────────────────────────────────────
    def build_history():
        def _filtre(e):
            history_search["value"] = e.control.value
            update_view()

        recherche = (history_search["value"] or "").strip().lower()
        lignes = [h for h in history_data
                  if recherche in h["entreprise"].lower() or recherche in h["ifu"].lower()] if recherche else history_data

        entetes = ["Date", "Entreprise", "IFU", "Statut", ""]
        table_rows = []
        for h in lignes:
            statut = (ft.Icons.CHECK_CIRCLE, SUCCESS_GREEN, "Cohérente") if h["ok"] else (ft.Icons.WARNING, WARNING_AMBER, "À vérifier")
            table_rows.append(ft.DataRow(cells=[
                ft.DataCell(ft.Text(h["date"], size=13, color=TEXT_MUTED)),
                ft.DataCell(ft.Text(h["entreprise"], size=13, weight=ft.FontWeight.W_600)),
                ft.DataCell(ft.Text(h["ifu"], size=13, color=OUTLINE)),
                ft.DataCell(ft.Container(bgcolor=f"#1A{statut[1][1:]}", border_radius=20,
                                          padding=ft.Padding.symmetric(horizontal=10, vertical=4),
                                          content=ft.Row(spacing=6, controls=[ft.Icon(statut[0], color=statut[1], size=14),
                                                                               ft.Text(statut[2], size=11, color=statut[1])]))),
                ft.DataCell(ft.IconButton(ft.Icons.OPEN_IN_NEW, icon_color=PRIMARY, icon_size=18,
                                           tooltip="Rouvrir la liasse")),
            ]))

        return ft.Column(spacing=20, controls=[
            ft.Row(spacing=16, controls=[
                ft.IconButton(ft.Icons.ARROW_BACK, on_click=lambda e: go_to_step(1), tooltip="Retour"),
                ft.Column(spacing=2, controls=[
                    ft.Text("Historique des déclarations", size=22, weight=ft.FontWeight.W_600),
                    ft.Text("Consultez et reprenez vos liasses fiscales précédentes.", size=13, color=TEXT_MUTED),
                ]),
            ]),
            ft.Container(bgcolor=SURFACE_WHITE, border=ft.Border.all(1, BORDER_SUBTLE), border_radius=8, padding=16,
                         content=ft.TextField(hint_text="Rechercher par entreprise ou IFU…",
                                               prefix_icon=ft.Icons.SEARCH, height=40, text_size=13,
                                               bgcolor=SURFACE_LOW, border_color=BORDER_SUBTLE, border_radius=4,
                                               on_change=_filtre)),
            ft.Container(bgcolor=SURFACE_WHITE, border=ft.Border.all(1, BORDER_SUBTLE), border_radius=8,
                         content=ft.DataTable(
                             columns=[ft.DataColumn(ft.Text(t, size=11, weight=ft.FontWeight.BOLD, color=TEXT_MUTED)) for t in entetes],
                             rows=table_rows, heading_row_color=BACKGROUND, divider_thickness=1,
                         ) if table_rows else ft.Container(
                             padding=40, alignment=ft.Alignment.CENTER,
                             content=ft.Text("Aucune déclaration ne correspond à votre recherche.", color=TEXT_MUTED))),
        ])

    # ── Boucle de rendu ───────────────────────────────────────────────
    def update_view():
        stepper_bar.controls = build_stepper()
        if current_step == 1:
            content_area.content = build_step1()
        elif current_step == 2:
            content_area.content = build_step2()
        elif current_step == 3:
            content_area.content = build_step3()
        elif current_step == 4:
            content_area.content = build_step4()
        elif current_step == 5:
            content_area.content = build_history()
        page.update()

    page.add(
        ft.Column(expand=True, spacing=0, controls=[header, stepper_container, content_area]),
    )
    update_view()


if __name__ == "__main__":
    ft.run(main)
