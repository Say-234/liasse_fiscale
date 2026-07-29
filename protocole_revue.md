# Protocole de revue — anti-complaisance, sans orchestration multi-agents

> Objectif : obtenir les bénéfices d'une "équipe" (angles morts couverts,
> sécurité vérifiée, architecture respectée) sans construire une infrastructure
> multi-agents. Principe : séparer les rôles par *contexte frais* et par
> *outil déterministe*, pas par agent IA dédié permanent.

## 1. Rôle "implémenteur" — Gemini CLI, tel quel
Reste responsable d'écrire le code lot par lot, selon `ROADMAP_easyOHADA_v3.md`
et `taches.md`. Aucun changement ici.

## 2. Rôle "relecteur sceptique" — contexte neuf, obligatoire avant merge
À la fin de **chaque lot P0/P1**, avant de considérer le lot comme "fait" :

1. Ouvrir une session neuve (nouvelle fenêtre Gemini, ou un autre assistant),
   **sans** lui donner l'historique des décisions.
2. Coller ce prompt type :
   > Tu es un relecteur senior sceptique. Voici le code produit pour le lot
   > `<id>` (fichiers en pièce jointe). Voici les critères d'acceptation
   > attendus (coller depuis `taches.md`). Trouve : (1) les critères non
   > réellement remplis, (2) les cas limites non gérés, (3) tout écart avec
   > la règle "domain/ n'importe aucune lib externe", (4) toute écriture
   > silencieuse d'erreur. Sois dur, ne cherche pas à me rassurer.
3. Ne marquer le lot `fait` dans `taches.md` qu'après cette revue, pas avant.

## 3. Rôle "sécurité" — outils déterministes, pas un agent
À intégrer dans le pre-commit / CI (LOT-0 et LOT-9 de la ROADMAP) :

| Outil | Rôle | Commande de base |
|---|---|---|
| `ruff` | style + bugs évidents | `ruff check .` |
| `mypy` | typage | `mypy src/` |
| `bandit` | sécurité Python (secrets en dur, `eval`, etc.) | `bandit -r src/` |
| `semgrep` | règles sécurité/qualité étendues | `semgrep --config auto src/` |
| `pip-audit` | CVE connues dans les dépendances | `pip-audit` |
| GitHub Dependabot | scan continu des dépendances | activer dans repo settings |
| GitHub CodeQL | scan continu du code | activer dans Actions (gratuit, repo public) |

Ces outils ne "discutent" pas — ils appliquent des règles fixes. C'est
volontairement préférable à un agent IA "sécurité" qui pourrait, comme tout
LLM, être complaisant sur son propre code ou celui d'un autre agent qu'il
connaît déjà.

## 4. Rôle "architecture" — un test, pas un agent
Déjà prévu en ROADMAP §4.2 (`test_domain_est_pur`). Ne rien ajouter de plus
lourd : le test échoue ou passe, aucune place à l'interprétation.

## 5. Rôle "expert métier / bonnes sources" — reste humain
M. OKPEIFA et tes amis comptables, pour tout ce qui touche à la recevabilité
DGI (LOT-5, catalogue de contrôles ROADMAP §5). Une IA ne valide pas les
règles fiscales béninoises à ta place — elle les code une fois validées.

## Règle générale
Avant d'ajouter un nouvel "agent" à ce protocole, se demander : est-ce que ce
rôle peut être rempli par un outil déterministe (test, linter, scanner) ?
Si oui, préférer l'outil. Réserver l'IA aux tâches qui demandent un vrai
jugement (implémentation, revue critique) — pas à la surveillance répétitive,
où un outil non-complaisant fait mieux.
