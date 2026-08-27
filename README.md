# AGL · Gestion des demandes de camions

Outil Excel de centralisation des demandes de camions des services opérationnels,
de leur traitement par le Service Matériel et du suivi de la satisfaction.
Conçu comme une base structurée, importable telle quelle dans SharePoint.

## Contenu du dépôt

| Fichier | Rôle |
|---|---|
| `AGL_Gestion_Demandes_Camions.xlsx` | L'outil opérationnel, 7 feuilles |
| `AGL_Guide_Utilisateur.xlsx` | Le mode d'emploi, classeur séparé |
| `scripts/build_workbooks.py` | Le générateur qui produit les deux classeurs |

Pour régénérer les fichiers après une évolution de structure :

```bash
pip install openpyxl
python3 scripts/build_workbooks.py
```

## Les feuilles de l'outil

- **DEMANDES** : une ligne par demande, quel que soit le nombre de camions. Numéro
  auto, listes en cascade service / sous-service, calcul automatique des taux de
  satisfaction et du statut.
- **AFFECTATIONS** : une ligne par camion affecté, donc plusieurs chauffeurs
  possibles pour une même demande. Saisie par chrono véhicule, immatriculation et
  type remontés du parc.
- **PARC_CAMIONS** : chrono, immatriculation, type, accès CIT / ATL / PAA.
- **CHAUFFEURS** : facultative, nom et prénoms plus accès.
- **SCHEMA** : l'organigramme services / sous-services qui pilote les listes en
  cascade. Ajouter une ligne suffit à mettre à jour les menus déroulants.
- **REFERENTIELS** : toutes les autres listes, plus les objectifs de satisfaction
  par service.
- **DASHBOARD** : indicateurs globaux, analyse par service et par sous-service,
  deux graphiques.

## Règles de calcul

```
Total camions affectés         = propres + sous-traités
Camions non satisfaits         = demandés − total affectés          (jamais négatif)
Satisfaction flotte propre     = propres ÷ demandés
Satisfaction sous-traitance    = sous-traités ÷ demandés
Satisfaction globale           = MIN(100 % ; (propres + sous-traités) ÷ demandés)
Taux de recours sous-traitance = sous-traités ÷ demandés
```

Statuts calculés : Nouvelle, En traitement, Affectée, Partiellement satisfaite,
Satisfaite, Annulée. L'annulation est une saisie manuelle qui prend le pas sur le calcul.

Le recours à la sous-traitance passe par une validation explicite : tant que la
colonne Q n'est pas à Oui, la saisie de camions sous-traités est refusée. Un refus
clôt la demande sur le taux obtenu avec la seule flotte propre.

Objectif de satisfaction globale DST : 85 %, paramétrable dans `REFERENTIELS`.

## Valeurs d'accès

`Oui` · `Non` · `Accès journalier`. Aucune date de validité n'est gérée.

## Charte

Bleu marine AGL en dominante, vert en accent, gris clair pour les colonnes
calculées, blanc pour les zones de saisie. Les codes hexadécimaux sont regroupés
en tête de `scripts/build_workbooks.py`.
