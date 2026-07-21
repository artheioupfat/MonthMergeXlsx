# MonthMerge Xlsx

Page web statique pour mettre à jour le fichier « Gestion clients » depuis un export mensuel « Taux de pénétration ».

## Utilisation

1. Ouvrir la page sur un hébergement statique (GitHub Pages convient) ou lancer localement :

   ```bash
   npm install
   npm run site
   ```

2. Dans un second terminal, servir le dossier statique :

   ```bash
   python3 -m http.server 8000 --directory docs
   ```

3. Visiter `http://localhost:8000`.
4. Choisir le mois à intégrer, puis déposer le fichier Mère et le fichier de taux de pénétration. La date choisie est comparée à celle indiquée dans l’export avant tout traitement.

Le traitement s’exécute dans le navigateur avec Python/Pyodide : les fichiers ne sont envoyés vers aucun serveur applicatif.

L’interface utilise Tailwind CSS compilé localement, Alpine.js et les composants [Pines](https://devdojo.com/pines).

## Tests

Le projet utilise `uv` pour ses dépendances de développement :

```bash
uv sync --group dev
uv run pytest
```

## Structure

```text
docs/             # site déployable directement avec GitHub Pages
  css/             # styles
  js/              # interface navigateur
  python/          # traitement Pyodide
tests/             # tests pytest
```

## Déploiement GitHub Pages

Le workflow [ci.yml](/Users/arthurprigent/Documents/Arthur/Github/MonthMergeXlsx/.github/workflows/ci.yml) compile Tailwind, exécute les tests, puis déploie `docs/` à chaque push sur `main`.

Dans les réglages GitHub du dépôt, ouvrir **Settings → Pages** et sélectionner **GitHub Actions** comme source de publication. Le premier push sur `main` déclenchera le déploiement.

## Règles appliquées

- La période choisie est comparée à celle lue dans l’export. Si elle est le prochain mois attendu mais n’existe pas encore dans le fichier Mère, son bloc est créé automatiquement avec la mise en forme et les formules de synthèse correspondantes.
- La période sélectionnée est bloquée si le fichier Mère contient déjà des porteurs ou du chiffre d’affaires pour ce mois : aucun écrasement n’est possible.
- Les lignes sont associées en priorité via la commune et l’IRIS/la zone. Un doublon est résolu automatiquement seulement si le nombre de ménages permet d’identifier une unique ligne ; sinon l’utilisateur choisit.
- Une ligne absente de l’export est à saisir manuellement afin qu’aucune donnée ne soit inventée.
- `Écart N-1 = Nb porteurs du mois en cours − Nb porteurs du même mois de l’année précédente`, conformément au fichier Mère.
- Le taux de pénétration est arrondi comme affiché : d’abord au dixième, puis au pourcentage entier (`2,4716 % → 2,5 % → 3 %`, `2,3 % → 2 %`). Il est comparé au même mois de l’année précédente : blanc si égal, vert s’il augmente, rouge s’il diminue. Les lignes sont ensuite classées blanc, vert, rouge, puis par taux de pénétration croissant dans chaque couleur.
- Les cellules de données du bloc N-1 conservent leurs valeurs mais n’ont aucun fond coloré ; les couleurs sont réservées au taux du mois courant.

Aucune commune, ligne Excel, date ou valeur métier n’est inscrite dans le traitement : les en-têtes, la période et les correspondances sont lus dans les fichiers déposés. Les classeurs `.xlsx` sont exclus de Git ; le traitement s’exécute localement dans le navigateur et ne les envoie vers aucun serveur.
