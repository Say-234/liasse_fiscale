# Formation & Perfectionnement — Plan développeur

Objectif

Ce fichier vise à guider l'amélioration continue des compétences de développement nécessaires au projet (bonnes pratiques, outils, revues de code, tests, architecture). Il servira également de référentiel d'exercices pratiques et de ressources.

Structure proposée

1. Compétences techniques clés
- Langage(s) et écosystème utilisés (ex: Python/Node/etc.)
- Tests (unitaires, intégration)
- CI/CD et automatisation
- Packaging et distribution
- Design modulaires et API stables
- Observabilité et logging

2. Plan hebdomadaire (exemple)
- Semaine 1 : Mise en place de l'environnement, familiarisation avec le code
- Semaine 2 : Tests unitaires pour module X + code review
- Semaine 3 : CI simple + corrections issues
- Semaine 4 : Packaging et release d'une version alpha

3. Exercices pratiques
- Écrire tests unitaires pour le module de parsing
- Simuler un fichier d'entrée invalide et gérer la validation
- Ajouter un workflow CI simple qui exécute les tests

4. Ressources recommandées
- Documentation officielle du langage
- Guides sur testing (ex: pytest, jest)
- Tutoriels CI/CD (GitHub Actions)
- Articles sur architecture modulaire et principes SOLID

5. Checklist de revue de code
- Le code a-t-il des tests ?
- Les fonctions sont-elles petites et composées d'une seule responsabilité ?
- Les erreurs sont-elles gérées proprement et loggées ?
- La documentation (README/usage) est-elle mise à jour ?
- Les dépendances sont-elles justifiées et à jour ?

6. Auto-évaluation
- Tenir un court journal (hebdomadaire) des progrès et des points à améliorer.

Utilisation
- Mettre à jour ce fichier avec les ressources spécifiques au projet et les exercices assignés.
- L'assistant peut proposer des exercices concrets et vérifier les PR/commits pour donner un retour pédagogique.

---

Notes
- Ce fichier est destiné à être vivant : lister de nouvelles ressources au fur et à mesure que le projet évolue.
