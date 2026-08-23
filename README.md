# Suivi des projets — planning chauffeurs (AGL / Sandia)

## Contenu

| Fichier | Rôle |
|---|---|
| `Suivi_Projets.xlsx` | Le fichier de suivi, à utiliser au quotidien |
| `scripts/build_suivi_projets.py` | Script qui régénère le fichier depuis zéro |

## Structure du classeur

1. **Tableau de bord** — entièrement automatique : 6 indicateurs clés, avancement
   par projet, répartition par statut et par priorité, bloc d'alertes.
2. **Suivi des tâches** — le tableau de saisie : 38 tâches réparties sur 19 projets.
   Seules les cellules à fond jaune clair sont à renseigner.
3. **Guide & Légende** — mode d'emploi, définitions, code couleur, hypothèses.
4. **Paramètres** — référentiels (statuts, priorités, projets).

## Régénérer le fichier

```bash
pip install openpyxl
python3 scripts/build_suivi_projets.py
python3 recalc.py Suivi_Projets.xlsx 480   # recalcul des formules
```

Attention : régénérer écrase le fichier et **efface toute saisie déjà faite**.
Le script sert à faire évoluer la structure, pas à mettre à jour les données.

## Hypothèses

- La liste des projets et des tâches reprend intégralement la liste fournie ;
  aucun périmètre n'a été ajouté.
- Les dates ETA pré-remplies sont une **proposition** de planning : aucune date
  n'avait été communiquée. Elles sont à valider et ajuster.
- Les priorités sont proposées d'après la nature de chaque tâche.
- Tous les statuts sont à « Non démarré » / 0 %, sauf « Fichier de suivi de
  projet », livré à 100 %.
