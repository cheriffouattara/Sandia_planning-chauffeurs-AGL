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
- **CHAUFFEURS** : matricule, nom et prénoms, numéro de téléphone, accès.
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

## Contrôles et blocages

Le processus est verrouillé en quatre points.

**Validation par le demandeur.** Une demande ne peut passer à validée que si tous les
champs obligatoires sont remplis et que le nombre de camions est supérieur ou égal à 1.
Une colonne liste nommément les champs manquants. Tant que la validation n'est pas
donnée, les colonnes du Service Matériel refusent toute saisie et la demande n'apparaît
pas dans la liste de la feuille AFFECTATIONS.

**Double affectation d'un véhicule.** Un chrono déjà porté par une ligne d'affectation
rattachée à une demande non clôturée est refusé, avec le message « Impossible, déjà
affecté ». La liste des chronos ne propose que les véhicules libres et affectables.

**Statut de véhicule bloquant.** Le référentiel des statuts porte une colonne
`Affectable ?`. Un statut marqué NON retire le véhicule de la liste et interdit son
affectation. Par défaut seul `Disponible` est affectable.

**Double affectation d'un chauffeur.** Le contrôle porte d'abord sur le matricule, puis
sur le nom et prénoms quand le matricule est vide.

La colonne `Activité clôturée ?` de la feuille DEMANDES libère les véhicules et les
chauffeurs engagés. Sans clôture, ils restent indisponibles.

## Zones de responsabilité

| Couleur | Zone |
|---|---|
| Bleu clair | Service demandeur : saisie et validation |
| Vert clair | Service Matériel : affectation, arbitrage du recours, clôture |
| Gris clair | Calculs et contrôles automatiques |
| Gris foncé | Zone technique des listes en cascade |
| Jaune | Paramètres, dont les objectifs de satisfaction |

## Valeurs d'accès

`Oui` · `Non` · `Accès journalier`. Aucune date de validité n'est gérée.

## Charte

Bleu marine AGL en dominante, vert en accent, gris clair pour les colonnes
calculées, blanc pour les zones de saisie. Les codes hexadécimaux sont regroupés
en tête de `scripts/build_workbooks.py`.
