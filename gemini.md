# GEMINI — Journal de session et contexte

Objectif

Ce fichier sert de journal de bord pour chaque session de travail. Il contient un résumé, décisions, références de fichiers, actions effectuées et prochaines étapes. À chaque session : ajouter une entrée datée.

Format recommandé pour chaque entrée

- Date : YYYY-MM-DD HH:MM
- Auteur : (ex: Salim / Assistant)
- Contexte : Bref rappel de l'objectif de la session
- Actions réalisées : liste concise (commits, fichiers modifiés, tests lancés)
- Décisions prises : design, choix d'implémentation, dépendances
- Problèmes rencontrés : bugs, obstacles, besoin d'information
- Prochaines étapes : tâches suivantes tirées de taches.md (référence id)
- Références : chemins de fichiers, lignes importantes, issues/PR

Exemple d'entrée

---
Date : 2026-07-28 06:12
Auteur : Salim
Contexte : Démarrage du dossier de suivi pour V2 ; création de fichiers de gouvernance
Actions réalisées : créé taches.md, gemini.md, formation.md ; initialisation des todos dans la DB de session
Décisions prises : suivre découpage en modules (parsing/validation/generation/IO)
Problèmes rencontrés : aucun majeur
Prochaines étapes : travailler sur spécification-fonctionnelle (id: spécification-fonctionnelle)
Références : C:\Users\Salim\Documents\PROJET\liasse_fiscale\taches.md
---

Règles d'usage
- Mettre toujours l'entrée en haut du fichier (ou ajouter une nouvelle section en tête).
- Être bref, précis et orienté actions (utile pour retrouver le fil entre sessions).
- L'assistant (moi) pourra résumer automatiquement la session et proposer la liste de tâches pour la suite.

Mise à jour
- Après chaque session, ajouter l'entrée et mettre à jour "Prochaines étapes" dans taches.md si nécessaire.
