# Formation : Résolution des alias Excel (LOT-1)

## 1. Ce que nous avons fait
Nous avons ajouté un "moteur de résolution d'alias" dans le script d'extraction du schéma DGI. 
Le script ne se contente plus de lire la cellule indiquée dans les feuilles techniques (ex: `ACTIF!H11`), il va vérifier si cette cellule contient une formule pointant vers une autre feuille (ex: `=BILAN!H11`) et "suit le lien" jusqu'à trouver la cellule de destination réelle.

## 2. À quoi ça sert ?
Dans le fichier Excel de la DGI (Sénégal), les feuilles **ACTIF** et **PASSIF** ne sont que des miroirs de la feuille **BILAN**. 
- Si on écrit directement dans `ACTIF!H11`, on casse la formule Excel et on ne remplit pas la feuille `BILAN`.
- En résolvant l'alias, le programme découvre que la "vraie" cible est `BILAN!H11`. 
- Cela garantit que les données sont écrites au bon endroit, là où Excel les attend pour ses propres calculs.

## 3. Comment le refaire seul ? (La méthode)

### A. Charger deux fois le fichier (Le secret d'openpyxl)
`openpyxl` a deux modes incompatibles entre eux pour un même objet :
1. `data_only=True` : Pour lire le **résultat** des calculs (ex: lire `125` au lieu de `=A1+A2`). Indispensable pour lire les coordonnées que la DGI calcule par formules dans ses feuilles techniques.
2. `data_only=False` : Pour lire la **formule** elle-même (ex: lire `=BILAN!H11`). Indispensable pour détecter les alias.

**Méthode :** On ouvre deux instances du classeur (`wb` et `wb_formulas`) pour avoir accès aux deux mondes en même temps.

### B. Utiliser les Expressions Régulières (Regex)
Pour savoir si une cellule est un alias pur, on utilise un pattern :
`r"^='?([^'!]+)'?!(\$?[A-Z]+\$?[0-9]+)$"`
- `^=` : Commence par un égal.
- `'?([^'!]+)'?` : Capture le nom de la feuille (avec ou sans guillemets simples).
- `!` : Le séparateur Excel.
- `(\$?[A-Z]+\$?[0-9]+)$` : Capture les coordonnées de la cellule (ex: `H11` ou `$H$11`).

### C. La Récursivité et la Protection
Un alias peut pointer vers un alias qui pointe vers une cellule. On utilise donc une fonction qui s'appelle elle-même (récursivité).
**Risque :** Si `A1` pointe vers `B1` et `B1` pointe vers `A1`, le programme plante (boucle infinie).
**Solution :** On garde une trace des cellules déjà visitées dans un `set()` appelé `vus`. Si on retombe sur une cellule déjà vue, on s'arrête.

### D. La Dataclass propre
Pour garder le code facile à lire, on sépare :
- `onglet_declare` : Ce que dit la doc DGI.
- `onglet_reel` : Là où on va vraiment écrire.
On utilise des `@property` pour que le reste du programme continue d'utiliser `.onglet` sans savoir qu'une redirection a eu lieu en arrière-plan.
