# Suivi des projets — planning chauffeurs (AGL)

Portefeuille piloté par **Sandia**. Voir `CLAUDE.md` pour la règle d'attribution
Cheriff / Sandia sur ce compte partagé.

## Contenu

| Fichier | Rôle |
|---|---|
| `Suivi_Projets.xlsx` | Le classeur de suivi, à utiliser au quotidien |
| `scripts/build_suivi_projets.py` | Script qui régénère le classeur depuis zéro |

## Structure du classeur

Trois onglets.

**Tableau de bord** — entièrement automatique. Huit indicateurs de portefeuille,
avancement par projet sur une liste qui se construit seule à partir des saisies,
répartition par priorité.

**Suivi des tâches** — 38 tâches renseignées, suivies de 100 lignes de réserve
déjà équipées (listes déroulantes, contrôles de saisie, formules, couleurs).
Colonnes calculées : ID, % Avancement projet, Jours restants, Écart délai,
Alerte, plus une colonne technique masquée qui numérote les projets.

## Avancement : calculé, jamais saisi

Aucun pourcentage ne se saisit. Une tâche porte un **poids**, pré-rempli à 1, et
un projet avance de la part des tâches qu'il a terminées :

```
% du projet = Σ poids des tâches au statut Terminé  ÷  Σ poids de toutes ses tâches
```

Trois tâches de poids égal donnent 33,3 %, puis 66,7 %, puis 100 %. Une tâche
pesée 3 face à deux tâches pesées 1 vaut 60 % du projet à elle seule. Les statuts
En cours et En attente comptent pour zéro tant que la tâche n'est pas Terminé.

Ce pourcentage est celui du **projet**, jamais celui de la tâche. La colonne
« % Avancement projet » le rappelle sur chaque ligne de tâche, jauge à l'appui :
les trois lignes de Plateforme Renault affichent toutes 33,3 % dès qu'une de
leurs tâches est terminée. Rien n'est à additionner de tête.

Le portefeuille suit la même règle sur l'ensemble des tâches, si bien qu'un projet
de six tâches y pèse davantage qu'un projet d'une seule.

**Paramètres** — les seuils et les libellés qui pilotent tout le classeur, suivis
du guide d'utilisation, du code couleur et des hypothèses.

## Ce qui est paramétrable

Trois seuils et douze libellés, tous en cellules nommées de l'onglet Paramètres :

| Nom | Cellule | Effet |
|---|---|---|
| `SEUIL_FENETRE_J` | C6 | durée présumée quand la date de début manque (× 2) |
| `SEUIL_CRITIQUE` | C7 | part du temps restant sous laquelle l'ETA passe au rouge |
| `SEUIL_VIGILANCE` | C8 | part sous laquelle l'ETA passe à l'orange |
| `STATUTS`, `ST_*` | C11:C14 | libellés des quatre statuts |
| `PRIORITES`, `PR_*` | C17:C19 | libellés des trois priorités |
| `AL_*` | C22:C26 | libellés des cinq alertes |

Aucune formule et aucune règle de couleur ne contient de littéral : changer une de
ces cellules se répercute sur les calculs et sur les couleurs des trois onglets.

## Couleur de l'ETA

Elle mesure la part de la durée planifiée encore disponible :

```
(ETA − aujourd'hui) ÷ (ETA − date de début)
```

Vert au-dessus du seuil de vigilance, orange entre les deux seuils, rouge au seuil
critique ou en dessous, ETA dépassée comprise. Sans date de début, la durée
présumée vaut deux fois `SEUIL_FENETRE_J`.

## Ajouter une tâche ou un projet

Saisir sur la première ligne libre de la réserve, sans insérer de ligne. Un nom de
projet inédit fait apparaître le projet au tableau de bord tout seul. Au-delà de
138 tâches ou de 30 projets, il faut étendre les plages dans le script.

## Régénérer le classeur

```bash
pip install openpyxl
python3 scripts/build_suivi_projets.py
python3 recalc.py Suivi_Projets.xlsx 420
```

Régénérer **écrase toute saisie déjà faite**. Le script sert à faire évoluer la
structure, jamais à mettre à jour les données.

## Hypothèses

- Projets et tâches repris intégralement de la liste fournie, sans ajout de périmètre.
- Les dates ETA sont une proposition : aucune date n'avait été communiquée.
- Les priorités sont proposées d'après la nature de chaque tâche.
- Les dates de début ne sont pas renseignées ; tant qu'elles restent vides, la
  couleur de l'ETA s'appuie sur la fenêtre par défaut.
- Tous les statuts sont à « Non démarré », sauf « Fichier de suivi de projet ».
