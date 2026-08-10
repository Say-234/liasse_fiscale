# PLAN DE MISE EN PRODUCTION — easyOHADA v2

> **À lire au début de chaque session IA.**
> Ce fichier est la référence unique du projet. Ne pas diverger.

---

## Contexte rapide

- **Projet** : Application desktop Python qui remplit automatiquement la liasse
  fiscale DGI Bénin (`.xlsm`) depuis les états financiers OHADA (`.xlsx`)
  générés par Perfecto, Sage, ou autre logiciel comptable.
- **Stack** : Python 3.11+, Tkinter (IHM), pywin32 (écriture COM Excel),
  openpyxl (lecture), pytest (tests).
- **Cible commerciale** : PME béninoises + cabinets comptables
  (Perfecto = principal, Sage = secondaire).
- **Validation métier** : supérieurs comptables de Salim testent sur eBilan.
- **Horizon** : 2 semaines pour une version distribuable.

---

## Décisions prises (ne pas remettre en question sans note)

| Décision | Détail |
|----------|--------|
| **Architecture** | Clean architecture modulaire `src/easyohada/` — extraction progressive, pas de réécriture totale d'un coup |
| **IHM** | `easyOHADA.py` reste le point d'entrée Tkinter ; les modules `src/` sont appelés depuis lui |
| **Écriture Excel** | COM (`win32com`) — ne jamais basculer sur openpyxl pour l'écriture (détruit les macros VBA) |
| **Schéma DGI** | Chargé depuis `mappings/dgi_sn_2024.json` (LOT-1, fait ✅) — ne pas recoder des coordonnées en dur |
| **Modèle éco** | Desktop `.exe` + licence Ed25519 (recommandé) — à confirmer avant Sprint 4 |
| **Zéros** | `0` déclaré ≠ case vide — distinguer `None` (ne pas écrire) de `0.0` (écrire) |

---

## État du projet au démarrage de ce plan

### Fait ✅
- LOT-1 : `src/easyohada/infrastructure/dgi_schema.py` + `mappings/dgi_sn_2024.json`
- Tests unitaires LOT-1 : `tests/unit/test_dgi_schema.py`
- Tests reproduction LOT-4 : `tests/unit/test_bugs_lot4.py` (B1/B2/B3/B4/B7 documentés)
- Correctif Bug B1 : `max_row` dérivé du schéma DGI appliqué et vérifié (`a2e22e1`)
- Correctif Bug B2 : `mapper_toutes_notes` déplacé dans le bloc `if faire_financier:` et testé

### À faire (ce plan)
- Sprint 1 : corriger B1, B3, B4, B7 + tests verts
- Sprint 2 : rapport d'import + adaptabilité Perfecto/Sage
- Sprint 3 : `ohada_reader.py` + contrôles de cohérence comptable
- Sprint 4 : packaging `.exe`

---

## 4 Sprints détaillés

### ✅ Sprint 1 — Bugs critiques (Jours 1–4)
**Objectif** : le code ne perd plus de données silencieusement.

#### B1 — Bornes de boucle fausses (`copier_feuille_generique`)
- **Symptôme** : `UsedRange.Rows.Count` ne donne pas l'index de la dernière
  ligne si `UsedRange` ne commence pas en ligne 1 → postes non parcourus.
- **Solution validée** :
  1. `charger_schema_dgi(log_fn)` → charge `mappings/dgi_sn_2024.json`,
     retourne `None` si absent (jamais de crash).
  2. `obtenir_max_row_onglet(schema, nom_onglet)` → lit `derniere_cellule`
     du tableau, ou max des numéros de ligne des champs.
  3. `copier_feuille_generique(..., max_row=None)` → utilise `max_row`
     si fourni et > 0, sinon repli `UsedRange.Rows.Count`.
  4. `mapper_toutes_notes()` → charge schéma 1 fois, passe `max_row`
     à chaque appel.
- **Tests** : `test_B1_schema_max_row_borne_boucle` + `test_B1_fallback_used_range_si_schema_none` (remplace l'ancien `test_B1_used_range_bounds_repro` qui devient test de documentation).

#### B3 — Exceptions silencieuses (`ecrire_cellule`)
- **Symptôme** : `except Exception: pass` avale toutes les erreurs COM.
- **Solution** : `ecrire_cellule` logue l'erreur via `log_fn` et ne l'avale plus.
- **Déjà partiellement implémenté** — vérifier que tous les chemins sont couverts.

#### B4 — Zéro confondu avec vide
- **Symptôme** : `appliquer_signe(0, ...)` retourne `None` → zéros jamais écrits.
- **Solution** : distinguer `None` (non renseigné) de `0.0` (zéro déclaré).

#### B7 — Processus Excel fantômes
- **Symptôme** : `xl.Quit()` sans libération COM → `EXCEL.EXE` résiduel.
- **Solution** : `try/finally` garantit `wb.Close()` + `xl.Quit()` + `del` + `gc.collect()`.

**Critère de sortie Sprint 1** : `pytest tests/unit/test_bugs_lot4.py` → tout vert.

---

### Sprint 2 — Rapport d'import + adaptabilité source (Jours 5–8)
**Objectif** : l'outil dit ce qu'il a fait et s'adapte à Perfecto/Sage.

| Tâche | Fichier |
|-------|---------|
| Rapport d'import : `{lignes_ok, lignes_manquantes, erreurs_ecriture}` affiché dans l'IHM et sauvegardé `.txt` | `easyOHADA.py` |
| Détection automatique ligne d'en-tête OHADA (plus de `o_row_debut` en dur) | `easyOHADA.py` |
| Détection auto colonnes OHADA (REF, LBL, N, N-1) par en-tête → compatible Perfecto ET Sage | `easyOHADA.py` |
| Tests : fixture Perfecto + fixture Sage | `tests/` |

**Critère de sortie Sprint 2** : fichier Perfecto ET Sage → liasse sans ligne manquante sur BILAN/RESULTAT/TFT.

---

### Sprint 3 — Structure modulaire + contrôles de cohérence (Jours 9–12)
**Objectif** : code organisé, alertes comptables avant enregistrement.

| Tâche | Fichier |
|-------|---------|
| `ohada_reader.py` : lecture découplée → `PosteComptable` | `src/easyohada/infrastructure/ohada_reader.py` |
| `controles.py` : ARI-01 (bilan équilibré), ARI-03 (résultat CR = bilan), vérif numéros de note col H | `src/easyohada/domain/controles.py` |
| Rapport de contrôle affiché avant enregistrement (alertes bloquantes + avertissements) | IHM |

**Critère de sortie Sprint 3** : bilan délibérément déséquilibré → alerte visible avant écriture.

---

### Sprint 4 — Packaging + stabilisation (Jours 13–14)
**Objectif** : livrable installable et testable par les comptables.

| Tâche |
|-------|
| `pytest --cov` ≥ 60% sur modules critiques |
| Packaging Nuitka ou PyInstaller `.exe` |
| README utilisateur (installation, fichiers à préparer) |
| Mise à jour `gemini.md` + `taches.md` |
| **Décision modèle éco** : Desktop + licence Ed25519 ou SaaS ? |

---

## Architecture cible (progressive)

```
easyOHADA/
├── easyOHADA.py              ← IHM Tkinter (point d'entrée)
├── PLAN_PRODUCTION.md        ← CE FICHIER
├── taches.md                 ← Suivi fin des tâches
├── gemini.md                 ← Journal de session
├── mappings/
│   └── dgi_sn_2024.json      ← Schéma DGI ✅
└── src/easyohada/
    ├── infrastructure/
    │   ├── dgi_schema.py     ← ✅ Fait
    │   └── ohada_reader.py   ← Sprint 3
    └── domain/
        └── controles.py      ← Sprint 3
```

---

## Modèle économique (décision avant Sprint 4)

| Modèle | Pour | Contre |
|--------|------|--------|
| **Desktop + licence Ed25519** ⭐ recommandé | Hors ligne, données sensibles locales, anti-piratage suffisant, évolutif SaaS | MAJ manuelles |
| **Web SaaS** | MAJ centralisées, abonnement récurrent | Serveur, données fiscales en ligne (risqué) |
| **Desktop simple** | Rapide à packager | Copie trop facile |

---

## Règles pour les sessions IA

1. **1 session = 1 tâche précise** d'un sprint. Ne pas sauter de sprint.
2. **Toujours montrer le code avant d'exécuter** — Salim valide d'abord.
3. **Ne jamais coder des coordonnées en dur** — utiliser `mappings/dgi_sn_2024.json`.
4. **Ne jamais écrire dans une cellule qui contient une formule** (`HasFormula`).
5. **Ne jamais utiliser openpyxl pour écrire** dans le `.xlsm` DGI.
6. **Chaque modification** = mise à jour de `gemini.md` (journal de session).
7. **Chaque sprint terminé** = mise à jour du statut dans `taches.md`.

---

## Prompt de démarrage de session (copier-coller)

```
Lis PLAN_PRODUCTION.md et gemini.md.
Sprint en cours : [numéro]
Tâche : [titre de la tâche]
Fichier(s) : [...]
Contrainte : ne pas casser [bug déjà corrigé].
Montre-moi le code complet avant d'exécuter.
```

---

*Dernière mise à jour : 2026-08-10 — Plan initial défini avec Salim.*
