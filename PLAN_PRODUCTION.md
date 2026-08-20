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
| **Schéma DGI** | Chargé depuis `mappings/dgi_bj_2024.json` (LOT-1, fait ✅) — ne pas recoder des coordonnées en dur |
| **Modèle éco** | Desktop `.exe` + licence Ed25519 (recommandé) — à confirmer avant Sprint 4 |
| **Zéros** | `0` déclaré ≠ case vide — distinguer `None` (ne pas écrire) de `0.0` (écrire) |

---

## État du projet au démarrage de ce plan

### Fait ✅
- LOT-1 : `src/easyohada/infrastructure/dgi_schema.py` + `mappings/dgi_bj_2024.json`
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
  1. `charger_schema_dgi(log_fn)` → charge `mappings/dgi_bj_2024.json`,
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

#### Fault connu (non bloquant) — `Windows fatal exception: code 0x80010108 / 0x800706ba`
- **Symptôme** : sous pytest ou tout code appelant `faulthandler.enable()`, un
  fatal exception COM (`RPC_E_DISCONNECTED` / `RPC_E_SERVERUNAVAILABLE`)
  peut s'afficher sur stderr pendant le nettoyage COM de `run_import()`
  (`del wb`, `del xl` ou `pythoncom.CoUninitialize()`), même après un
  import 100% réussi.
- **Diagnostic (2026-08-20)** : reproduit isolément et de façon fiable
  (pywin32 312 / Python 3.14.6). Exhaustivement testé et écarté : mauvais
  PID capturé, `DisplayAlerts` bloquant, attente passive avant
  libération, attente + terminaison forcée **avec confirmation OS
  (`tasklist`) que le process Excel est bien mort** avant `del xl` — le
  fault se reproduit quand même dans ce dernier cas, ce qui exclut un
  problème d'ordre de libération ou de timing côté application. Ticket
  pywin32 connu de longue date sur ce type de crash, cause racine jamais
  identifiée : [mhammond/pywin32#1761](https://github.com/mhammond/pywin32/issues/1761).
- **Impact réel** : aucun. `run_import()` retourne toujours
  `succes=True`, le fichier de sortie est correct, aucun process Excel
  ne survit. Confirmé **invisible en usage réel** : lancé hors pytest,
  sans `faulthandler.enable()` (conditions exactes de la GUI Tkinter,
  dont le callback de log écrit dans un widget `Text`, jamais sur la
  console), stderr est vide (0 octet) et le script se termine normalement.
- **Décision** : ne pas tenter de le supprimer davantage (chassé sans
  succès via réordonnancement, attente, terminaison forcée) — documenté
  ici et en commentaire dans `easyOHADA.py` au-dessus du bloc `finally`
  de `run_import()`.

**Critère de sortie Sprint 1** : `pytest tests/unit/test_bugs_lot4.py` → tout vert.

---

### Sprint 2 — Tâche 2 (révisée) : Progression + rapport technique
**Objectif** : le comptable voit que ça avance et sait immédiatement si la
liasse a été remplie ou non — rien de plus, rien de moins.

- Barre de progression **grossière** (Infos → Financier → Vérifications →
  Sauvegarde), pas de détail feuille par feuille à l'écran.
- Messages d'erreur affichés au comptable = uniquement des échecs
  **mécaniques** empêchant d'atteindre l'objectif (remplir la liasse) :
  fichier illisible, écriture impossible, feuille introuvable, processus
  Excel planté. Jamais de commentaire sur la qualité comptable du bilan —
  ce n'est pas le rôle de l'outil à cette étape.
- Historique simple des imports effectués (par profil entreprise) —
  consultable par un responsable pour suivre le travail d'un collaborateur.
  Pas encore un rapport d'audit conforme aux normes SI — ça reste une
  amélioration long terme (voir note ci-dessous).

**Le rapport technique détaillé actuel (logs)** reste, mais devient un
niveau "développeur" — utile à Salim en cas de bug, jamais montré tel quel
au comptable.

### Sprint 2 — Tâche 3 : Fixtures de test Perfecto/Sage
**Objectif** : prouver que la détection auto d'en-tête (Tâche 1, faite) et le
reste du pipeline fonctionnent réellement sur les deux formats visés, pas
seulement sur des cas construits à la main.

| Tâche | Fichier |
|-------|---------|
| Fixture représentative d'un export Perfecto (structure réelle, pas juste un extrait synthétique) | `tests/fixtures/` |
| Fixture représentative d'un export Sage | `tests/fixtures/` |
| Test bout-en-bout : chaque fixture → liasse remplie sans ligne manquante sur BILAN/RESULTAT/TFT | `tests/` |

**Critère de sortie Sprint 2** : fichier Perfecto ET Sage → liasse sans
ligne manquante sur BILAN/RESULTAT/TFT. **Pas encore atteint** — la Tâche 1
(détection d'en-tête) est validée par des tests unitaires ciblés
(`test_sprint2_adaptabilite.py`), mais aucun test bout-en-bout sur un vrai
export complet n'existe encore.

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
│   └── dgi_bj_2024.json      ← Schéma DGI ✅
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
3. **Ne jamais coder des coordonnées en dur** — utiliser `mappings/dgi_bj_2024.json`.
4. **Ne jamais écrire dans une cellule qui contient une formule** (`HasFormula`).
5. **Ne jamais utiliser openpyxl pour écrire** dans le `.xlsm` DGI.
6. **Chaque modification** = mise à jour de `gemini.md` (journal de session).
7. **Chaque sprint terminé** = mise à jour du statut dans `taches.md`.

---
### Note long terme (post-Sprint 4, pas maintenant)
Rapport d'audit conforme aux normes de système d'information (à creuser :
COBIT, ISO 27001, piste d'audit ISAE) — pertinent seulement si l'outil
prend de l'ampleur commercialement. Le catalogue de contrôles de cohérence
(Sprint 3) sert de brique de départ pour ce futur rapport, mais reste
interne/log pour l'instant, jamais bloquant côté comptable.
- Sécurité (Salim, 2026-08-15) : COM AutomationSecurity=3 pour désactiver
  les macros à l'ouverture (à faire dès Sprint 2, correctif léger).
  Hash SHA-256 dans l'historique des imports (infalsifiabilité, Sprint 2
  Tâche 2). Licence anti-piratage, sécurité SaaS, audit formel : reportés
  à la décision de forme finale (fin Sprint 3).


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
