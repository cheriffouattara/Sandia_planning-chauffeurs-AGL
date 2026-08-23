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
Colonnes calculées : ID, Jours restants, Écart délai, Alerte, plus une colonne
technique masquée qui numérote les projets.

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
