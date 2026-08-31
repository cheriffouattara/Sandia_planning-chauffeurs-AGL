# AGL · Gestion des demandes de camions

Outil Excel de centralisation des demandes de camions des services opérationnels,
de leur traitement par le Service Matériel, du suivi de la satisfaction et de
l'imputation analytique des coûts. Conçu comme une base structurée, importable
telle quelle dans SharePoint.

## Contenu du dépôt

| Fichier | Rôle |
|---|---|
| `AGL_Gestion_Demandes_Camions.xlsx` | L'outil opérationnel, 9 feuilles |
| `AGL_Guide_Utilisateur.xlsx` | Le mode d'emploi, 7 pages, classeur séparé |
| `scripts/build_workbooks.py` | Le générateur qui produit les deux classeurs |

Pour régénérer après une évolution de structure :

```bash
pip install openpyxl
python3 scripts/build_workbooks.py
```

## Les neuf feuilles

- **DEMANDES** : une ligne par demande. Numéro auto, listes en cascade, shift,
  coût estimé, validation par le manager, satisfaction et coûts réels calculés.
- **AFFECTATIONS** : une ligne par camion affecté, donc plusieurs chauffeurs
  possibles par demande. Saisie par chrono et par matricule.
- **PARC_CAMIONS** : chrono, immatriculation, type, accès CIT / ATL / PAA, statut.
- **CHAUFFEURS** : matricule, nom et prénoms, téléphone, catégorie, accès.
- **SCHEMA** : l'organigramme services et sous-services qui pilote les cascades.
- **REFERENTIELS** : listes, statuts bloquants, motifs, centres de coût, objectifs.
- **COUTS** : grille de coûts standards et jours fériés.
- **ETAT_TRANSPORTEURS** : récapitulatif par sous-traitant, pièce justificative
  de facturation.
- **DASHBOARD** : 15 indicateurs, bloc coûts, analyse par service, par
  sous-service et par motif, deux graphiques.

## Le circuit

```
Demandeur saisit → Manager valide → Service Matériel affecte en propre
→ arbitre le recours à la sous-traitance → détaille chaque camion
→ Demandeur réceptionne → Service Matériel clôture l'activité
```

La validation par le manager conditionne toute la suite : sans elle, les
colonnes du Service Matériel refusent la saisie et la demande n'apparaît pas
dans la liste de la feuille AFFECTATIONS. La clôture libère véhicules et
chauffeurs.

## Règles de calcul

```
Total camions affectés         = propres + sous-traités
Camions non satisfaits         = demandés − affectés            (jamais négatif)
Satisfaction flotte propre     = propres ÷ demandés
Satisfaction sous-traitance    = sous-traités ÷ demandés
Satisfaction globale           = MIN(100 % ; (propres + sous-traités) ÷ demandés)
Taux de recours sous-traitance = sous-traités ÷ demandés

Coût matériel estimé      = camions demandés × coût du type sur le shift × nb shifts
Coût réel flotte propre   = camions propres × coût du type sur le shift × nb shifts
Coût réel sous-traitance  = montant facturé si renseigné, sinon coût standard
Coût main d'œuvre         = somme des lignes d'affectation (catégorie × jour férié × nb shifts)
Écart coût matériel       = coût réel matériel − coût estimé
```

Le coût des racs et remorques est porté par le tracteur : les lignes Rac de la
grille restent à zéro. Tant que la grille de `COUTS` est vide, les coûts valent
zéro et le reste de l'outil fonctionne normalement.

Statuts calculés : Nouvelle, En traitement, Affectée, Partiellement satisfaite,
Satisfaite, Annulée. L'annulation est une saisie manuelle prioritaire.

Objectif de satisfaction globale DST : 85 %, paramétrable dans `REFERENTIELS`.

## Contrôles

**Bloquants.** Une demande incomplète ne peut pas être validée. Une demande non
validée ne reçoit aucune affectation. Un chrono déjà porté par une activité non
clôturée est refusé. Un statut de véhicule marqué non affectable retire le
véhicule de la liste. Un chauffeur déjà engagé est refusé, contrôle par
matricule puis par nom et prénoms.

**Signalés, non bloquants.** Une saisie postérieure à la date du besoin est
acceptée et marquée comme régularisation. Ce choix est délibéré : l'application
qui a précédé cet outil fermait la saisie au démarrage du shift, les agents ont
cessé d'enregistrer, et un mois d'utilisation réelle a été perdu pour le
contrôle de gestion. Le tableau de bord suit le taux de régularisation comme
indicateur de discipline de saisie.

Un motif de non-satisfaction devient obligatoire dès qu'il manque un camion, et
alimente l'analyse du tableau de bord.

## Zones de responsabilité

| Couleur | Zone |
|---|---|
| Bleu clair | Service demandeur : saisie et validation par son manager |
| Vert clair | Service Matériel : affectation, arbitrage, clôture |
| Ocre | Réception : contrôle quantitatif et qualitatif par le demandeur |
| Gris clair | Calculs, coûts et contrôles automatiques |
| Gris foncé | Zone technique des listes en cascade |
| Jaune | Paramètres : grille de coûts et objectifs de satisfaction |

## Valeurs d'accès

`Oui` · `Non` · `Accès journalier`. Aucune date de validité n'est gérée.

## Origine des choix de conception

La version 3 intègre l'analyse de l'application POOL MATÉRIEL qui a précédé cet
outil, à partir de la transcription de sa présentation et de la cartographie du
processus : maille shift, coûts standards et imputation analytique, validation
par le manager de l'exploitation, motif de non-satisfaction, contrôle à la
réception, et clôture d'activité reprise de la « fin d'opération ».
