# Tâches du projet — easyOHADA v2 → v3

> Ce fichier remplace la version générique précédente. Il suit **exactement** les
> lots définis dans `ROADMAP_easyOHADA_v3.md` (section 6) — ne pas diverger.
> Un lot = un thread Gemini. Ne jamais démarrer un lot avant que le précédent
> de même priorité (P0) ne soit accepté.

## Comment lire ce fichier
- `id` = identifiant du lot, réutilisé tel quel dans `gemini.md`.
- `statut` = `à faire` / `en cours` / `bloqué` / `fait`.
- `critères d'acceptation` = condition binaire, vérifiable en une commande ou un test.
- Mettre à jour le `statut` immédiatement après chaque session, jamais en différé.

---

## Backlog (ordre d'exécution réel — respecter les priorités)

### P0 — LOT-1 : Extraction du schéma DGI ★ priorité absolue
- id : `lot1-dgi-schema`
- statut : fait
- Description : lire les feuilles `tableaux`, `champs fixes`, `champs variables`,
  `Referentiels` du fichier `.xlsm` DGI et produire un objet Python
  (`infrastructure/dgi_schema.py`) qui donne, pour un code REF SYSCOHADA donnée,
  la cellule exacte à écrire — sans aucune coordonnée en dur dans le code.
  *Note : 175 champs (120 ACTIF + 55 PASSIF) résolus via alias vers BILAN,
  confirmé par balayage complet des 3008 champs.*
- Pourquoi en premier : c'est ce qui élimine la fragilité que tes collègues
  comptables ont identifiée (correspondance en dur → cassée au moindre
  changement de structure).
- Dépendances : aucune.
- Critères d'acceptation :
  1. Le script extrait ≥ 3000 champs fixes et 57 tableaux depuis le `.xlsm` réel.
  2. `par_ref("AD", "NET")` retourne bien la cellule attendue (`H11` sur le
     fichier fourni — à vérifier, pas à supposer).
  3. Un export JSON du schéma est généré dans `mappings/dgi_sn_2024.json`
     (relisible sans rouvrir le `.xlsm`).
  4. Test unitaire qui échoue si une des 4 feuilles techniques disparaît du
     fichier (garde-fou si la DGI change de version).
- Référence : ROADMAP §3 et §6/LOT-1.

### P0 — LOT-4 (partiel) : correction des bugs de perte de données silencieuse
- id : `lot4-bugs-critiques`
- statut : à faire
- Description : corriger B1 (bornes de lecture fausses), B3 (`except: pass`
  qui avale les erreurs d'écriture), B4 (zéro déclaré confondu avec case vide),
  B7 (processus Excel fantômes non libérés).
- Dépendances : aucune (peut être fait en parallèle de LOT-1).
- Critères d'acceptation :
  1. Chaque bug a un test qui échoue sur le code v1 et passe après correctif.
  2. Aucune exception n'est avalée silencieusement : toute erreur d'écriture
     est loguée avec la cellule concernée.
  3. `EXCEL.EXE` ne reste jamais ouvert après une exécution, y compris en cas
     d'erreur (vérifier via le Gestionnaire des tâches après un test qui plante
     volontairement).
- Référence : ROADMAP §2.1 (tableau B1–B8) et §6/LOT-4.

### P0 — LOT-6 : tests + F1-score reproductible
- id : `lot6-metriques`
- statut : à faire
- Description : mesurer précision/rappel/F1 du moteur de correspondance sur un
  jeu de données annoté, pour remplacer le chiffre "> 95 %" du mémoire par une
  mesure reproductible.
- Dépendances : `lot1-dgi-schema` (le calcul du F1 n'a de sens qu'une fois la
  correspondance cible déterministe).
- Critères d'acceptation :
  1. `tests/test_f1_score.py` tourne et affiche precision/recall/F1 réels.
  2. Le résultat est ventilé par niveau de cascade (REF exact / libellé exact / fuzzy).
- Référence : ROADMAP §6/LOT-6, §9 point 3.

---

### P1 — LOT-5 : moteur de conformité (contrôles ARI/COH/REC/MAP)
- id : `lot5-controles`
- statut : à faire — **nécessite validation externe, voir ci-dessous**
- Description : implémenter le catalogue de contrôles (arithmétiques,
  cohérence inter-états, recevabilité DGI, qualité du mapping) comme des
  fonctions pures pilotées par `mappings/controles.yaml`.
- Dépendances : `lot1-dgi-schema`.
- Action bloquante avant de coder : faire valider par tes contacts comptables
  et par M. OKPEIFA les questions listées dans ROADMAP §10 — en particulier
  quels contrôles provoquent *réellement* un rejet eBilan aujourd'hui. Ne pas
  coder de contrôle inventé sans confirmation d'un praticien.
- Critères d'acceptation : voir ROADMAP §5.5 (format déclaratif) — chaque
  contrôle a un id, une sévérité, une expression, un message, une référence
  réglementaire tracée (article AUDCIF ou § de la circulaire 0478).
- Référence : ROADMAP §5 (catalogue complet) et §6/LOT-5.

### P1 — LOT-0 + LOT-2 + LOT-3 : clean architecture
- id : `lot023-architecture`
- statut : à faire
- Description : mettre en place l'arborescence `domain/ · application/ ·
  infrastructure/ · matching/ · ui/` (ROADMAP §4.1) et le test qui garantit que
  `domain/` n'importe jamais `openpyxl`, `win32com`, `tkinter`.
- Dépendances : aucune techniquement, mais plus utile une fois LOT-1 et LOT-4
  posés (sinon on architecture du code qu'on va réécrire).
- Critères d'acceptation : `tests/unit/test_architecture.py` passe ; `ruff` et
  `mypy` propres sur le squelette.
- Référence : ROADMAP §4.

### P1 — LOT-4 (suite) : transaction / rollback
- id : `lot4-transaction`
- statut : à faire
- Description : copie temporaire → écriture → commit ou rollback automatique
  en cas d'interruption (coupure, plantage Excel).
- Dépendances : `lot4-bugs-critiques`.
- Référence : ROADMAP §6/LOT-4, §9 point 1.

---

### P2 — LOT-7 : sécurité (résistance au piratage)
- id : `lot7-securite`
- statut : à faire
- Description : chiffrement des profils entreprises (IFU, données fiscales),
  durcissement du packaging.
- Dépendances : `lot023-architecture`.

### P2 — LOT-8 : IHM + interface d'arbitrage humain
- id : `lot8-ihm-arbitrage`
- statut : à faire
- Description : quand le moteur ne trouve pas de correspondance fiable
  (fuzzy < seuil), proposer une correction manuelle qui est mémorisée dans
  `mappings/alias_sources.json` pour les exécutions suivantes.
- Dépendances : `lot1-dgi-schema`, `lot5-controles`.

---

### P3 — LOT-9 : packaging et distribution
- id : `lot9-packaging`
- statut : à faire (après mémoire de préférence)

### P3 — LOT-10 : ouverture v3 (post-mémoire)
- id : `lot10-v3`
- statut : idée, non planifiée
- Contient : API FastAPI, multi-acteurs, export XML direct, module IA
  classification IS (déductible/non déductible) — **c'est la seule étape où le
  NLP a une vraie valeur ajoutée**, pas avant.

---

## Règle de suivi avec Gemini CLI

1. Un thread = un `id` de ce fichier. Copier le prompt correspondant dans
   ROADMAP §8 (ou en écrire un nouveau sur le même modèle si le lot n'y est
   pas encore détaillé).
2. Ne jamais dire à Gemini "explore les fichiers Excel" en général — lui
   donner l'objectif précis du lot en cours, avec les critères d'acceptation
   copiés-collés dans le prompt. C'est ce qui l'empêche de partir sur du code
   non testé ou hors périmètre.
3. À la fin de chaque session : mettre à jour le `statut` ici, et ajouter
   l'entrée correspondante dans `gemini.md`.
4. Si un lot P0 n'est pas fini, ne pas commencer de lot P1/P2 — même si
   Gemini le propose.
