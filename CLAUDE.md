# Contexte du dépôt

Suivi de portefeuille projets pour la direction matériel / chauffeurs d'**AGL**.

## Qui travaille sur ce dépôt

Le compte Claude appartient à **Cheriff Ouattara**, mais **tous les sujets AGL
sont traités par Sandia**, son épouse, qui utilise ce compte.

Règle d'attribution, à appliquer sans demander :

| Domaine du sujet | Personne à nommer |
|---|---|
| AGL : transport, chauffeurs, camions, matériel, géolocalisation, plateformes SEBEYA / Renault / Photon / CIT / ATCD | **Sandia** |
| Glovo : Q-Commerce, MFC, category management, business reviews, négociation fournisseurs | **Cheriff** |

Cela vaut pour toute signature, mention d'auteur, adresse dans un mail, colonne
« Responsable » et exemple. En cas de doute sur le domaine, demander plutôt que
supposer.

## Contenu

| Fichier | Rôle |
|---|---|
| `Suivi_Projets.xlsx` | Le classeur de suivi, utilisé au quotidien |
| `scripts/build_suivi_projets.py` | Script qui régénère le classeur depuis zéro |

## Régénérer le classeur

```bash
pip install openpyxl
python3 scripts/build_suivi_projets.py
python3 recalc.py Suivi_Projets.xlsx 300
```

Régénérer **écrase toute saisie déjà faite**. Le script sert à faire évoluer la
structure, jamais à mettre à jour les données.

## Règles de conception du classeur

- Aucun seuil ni libellé codé en dur dans une formule : tout passe par une
  cellule nommée de l'onglet Paramètres.
- Le classeur raisonne à deux niveaux : tâche principale et sous-tâche. Une ligne
  du suivi vaut une sous-tâche.
- Aucun pourcentage ne se saisit. Une sous-tâche vaut 100 % au statut Terminé et
  0 % sinon ; le taux d'une tâche principale est la part de ses sous-tâches
  terminées. Répartition strictement égale, aucune pondération. Ne jamais
  réintroduire de % en saisie : c'est la porte ouverte aux contradictions avec
  le statut.
- La mise en forme conditionnelle utilise des règles de type formule pointant
  vers ces mêmes cellules nommées, jamais des comparaisons littérales.
- Les plages de calcul couvrent les lignes de réserve, pour qu'ajouter une tâche
  ou un projet ne casse rien.
- Pas de fonction postérieure à Excel 2007 sans préfixe `_xlfn.`, et jamais
  `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT` ni `SEQUENCE` : LibreOffice, qui sert à
  vérifier les formules, ne sait pas les évaluer correctement.
