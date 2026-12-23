# Veille des prix du Journal officiel

Ce dépôt publie une page web qui relève chaque nuit les prix de médicaments parus au Journal officiel. Une personne qui
ouvre la page peut y comparer sa propre liste de produits. Cette comparaison se fait dans son navigateur : sa liste n'est
envoyée nulle part.

**Ce dépôt est public. Il ne doit jamais contenir de fichier d'hôpital, de liste de produits réelle ou de prix payé.**

## Ce que contient le dépôt

- `page/index.html` est la page web.
- `moteur/` contient le programme qui lit le Journal officiel, et les textes déjà lus dans `moteur/donnees/`.
- `.github/workflows/mise-a-jour.yml` décrit la mise à jour de nuit.

## Mise en route sur un nouveau compte

1. Copiez ces fichiers dans un nouveau dépôt public, sur la branche `main`.
2. Dans « Settings », puis « Pages », choisissez « GitHub Actions » comme source.
3. Dans « Actions », ouvrez « Mise à jour des prix » et cliquez sur « Run workflow ». Le premier passage lit toutes les
   archives disponibles et dure plus longtemps que les suivants.
4. L'adresse de la page s'affiche à la fin, sous la forme `https://nom-du-compte.github.io/nom-du-depot/`.

## Surveillance

GitHub envoie un e-mail au propriétaire quand une mise à jour échoue. La page signale elle-même un retard de plus de deux
jours. Les prix viennent des archives ouvertes de la DILA, l'administration qui publie le Journal officiel.
