# Créer vous-même le formulaire d'inventaire (version Microsoft 365)

## 1. Ce que le formulaire fait (la logique à reproduire)

| Étape | Règle |
|---|---|
| 1 | Premier champ : **Réalisé par** (liste : Koné Moussa, Kouassi Grâce, Cissé Allassane Bacongo, N'Guessan Beugré Médard, ABAKA, ou autre nom). |
| 2 | **Type** : Tracteur ou Remorque. Le type décide de la feuille lue et de la liste de pièces. |
| 3 | **Chrono** : on tape au moins 2 chiffres. L'écran propose seulement les chronos de la base qui **commencent** par ces chiffres (8 maximum). Il faut en choisir un. Aucune saisie libre. |
| 4 | Au choix du chrono, on **relit la ligne** dans la base. Une pièce est « déjà renseignée » si sa cellule contient X ou +. Seules les autres pièces sont affichées. |
| 5 | Pour chaque pièce affichée : **Oui** (enregistré X) ou **Non** (enregistré +). |
| 6 | **Commentaire** facultatif, **Site** (Vridi ou Yopougon). |
| 7 | **Enregistrer** : on relit encore la ligne, on écrit seulement les pièces encore vides, le commentaire (ajouté à l'existant, séparé par « ; »), le site choisi (il remplace l'ancien) et le nom (ajouté s'il n'y est pas déjà, séparé par « / »). |

Pièces par type :
- **Tracteur** : carte de stationnement, carte grise, carte de transport, vignette, assurance, récépissé, autorisation de circuler.
- **Remorque** : les mêmes, plus la **patente** en premier.

## 2. Comment j'ai fait la version actuelle

- Une page web (HTML et JavaScript) qui lit et écrit dans un **Google Sheet** contenant la Base, avec le connecteur Google Sheets de la personne qui ouvre la page.
- La Base a été téléversée dans Drive et convertie en Google Sheet. Les deux onglets TRACTEUR et REMORQUE gardent les mêmes colonnes. Les colonnes COMMENTAIRE, RÉALISÉ PAR et SITE sont à la fin.
- **Lecture :** une seule demande par type, de A1 à P400. Je garde les lignes dont la colonne C (chrono) ne contient que des chiffres. Cela écarte les en-têtes répétés au milieu du tableau.
- **Écriture :** une demande par cellule modifiée, jamais une ligne entière, pour ne pas écraser les autres colonnes.
- **Piège du signe +** : un « + » seul est lu comme une formule et donne #ERROR!. Il faut l'écrire avec une apostrophe devant (`'+`), qui n'est pas stockée.
- **Pièges de la Base :** le chrono est un nombre dans le fichier mais du texte pour l'écran. Les cellules peuvent contenir des espaces (« + »), donc on compare après avoir retiré les espaces.

Cette version ne convient pas à vos agents : elle exige un compte Claude avec le connecteur Google Sheets. D'où la version Microsoft ci-dessous.

## 3. Ce que Microsoft Forms seul ne sait pas faire

Microsoft Forms n'a ni suggestion de réponse tirée d'une base, ni questions qui dépendent d'une ligne d'un tableau. Il ne peut donc pas :
- proposer les chronos de la base pendant la frappe ;
- n'afficher que les pièces manquantes.

Le plus proche avec Forms seul : un formulaire où le chrono est du texte libre et où chaque pièce a 3 réponses (Oui, Non, Déjà renseignée), avec un flux Power Automate qui écrit dans le tableau et vérifie le chrono après coup. C'est possible, mais ce n'est pas ce que vous avez décrit.

**Pour obtenir exactement votre formulaire, utilisez Power Apps** (inclus dans la plupart des licences Microsoft 365, avec les connecteurs SharePoint et Excel). Si Power Apps n'est pas disponible chez vous, demandez à votre service informatique avant de commencer.

## 4. Création de A à Z avec Power Apps et une liste SharePoint

Je n'ai pas pu tester ces étapes dans votre environnement Microsoft 365. Les noms de menus peuvent varier un peu. Les formules sont écrites en Power Fx et sont à adapter aux noms exacts de vos colonnes.

### 4.1 Préparer les données (sur votre ordinateur)

1. Faites une **copie** de BASE_INVENTAIRE_mis_a_jour.xlsx pour la saisie. Gardez la Base d'origine intacte.
2. Dans la copie, pour chaque feuille : supprimez les lignes d'en-tête répétées au milieu des données. Renommez les colonnes sans accents ni espaces :
   - Tracteur : `N, Marque, Chronos, Immat, Type, CS, CG, CT, Vignette, Assurance, Recepisse, Autorisation, Commentaire, RealisePar, Site`
   - Remorque : même liste, avec `Patente` avant `CS`.
3. Sélectionnez les données, puis **Insérer > Tableau** (cochez « Mon tableau comporte des en-têtes »). Nommez les tableaux `tblTracteur` et `tblRemorque` (onglet Création de tableau).
4. Dans chaque tableau, **Création de tableau > Exporter > Exporter la table vers une liste SharePoint**. Collez l'adresse de votre site SharePoint et nommez les listes `Tracteur` et `Remorque`.
5. Dans chaque liste, vérifiez que toutes les colonnes de pièces sont du type **Ligne de texte unique**. Cela évite le problème du signe + : SharePoint enregistre le texte tel quel.

### 4.2 Créer l'application

1. Allez sur make.powerapps.com, **Créer > Application canevas vide**, format **Téléphone**.
2. **Données > Ajouter des données > SharePoint** : ajoutez les listes Tracteur et Remorque.
3. **Paramètres > Fonctionnalités à venir ou Général** : portez la « limite de lignes de données » à 2000.

### 4.3 L'écran

Contrôles, de haut en bas :

| Contrôle | Nom | Réglage |
|---|---|---|
| Liste déroulante | `ddQui` | `Items = ["Koné Moussa";"Kouassi Grâce";"Cissé Allassane Bacongo";"N'Guessan Beugré Médard";"ABAKA"]` |
| Boutons radio | `rdType` | `Items = ["Tracteur";"Remorque"]` |
| Zone de texte | `txtChrono` | indice : « 4119… » |
| Galerie verticale | `galSugg` | voir ci-dessous |
| Galerie verticale | `galPieces` | voir ci-dessous |
| Zone de texte (multiligne) | `txtCom` | commentaire |
| Boutons radio | `rdSite` | `Items = ["Vridi";"Yopougon"]` |
| Bouton | `btnSave` | « Enregistrer » |

**OnChange de `rdType`** (charge les chronos du bon type dans une seule collection) :
```
ClearCollect(colVeh,
  If(rdType.Selected.Value="Tracteur",
     ShowColumns(Tracteur,"ID","Chronos","Immat","Marque"),
     ShowColumns(Remorque,"ID","Chronos","Immat","Marque")));
Reset(txtChrono); Set(varVeh, Blank())
```

**Items de `galSugg`** (suggestions) :
```
If(Len(txtChrono.Text)>=2,
   FirstN(Filter(colVeh, StartsWith(Text(Chronos), txtChrono.Text)), 8))
```
Dans la galerie, une étiquette affiche `ThisItem.Chronos` et une autre `ThisItem.Immat`.

**OnSelect de la galerie** (relit la ligne et calcule les pièces restantes) :
```
Set(varVeh, LookUp(If(rdType.Selected.Value="Tracteur", Tracteur, Remorque), ID = ThisItem.ID));
ClearCollect(colPieces,
  Filter(
    Table(
      {Col:"Patente", Nom:"Patente", Val: If(rdType.Selected.Value="Remorque", varVeh.Patente, "X")},
      {Col:"CS", Nom:"Carte de stationnement", Val: varVeh.CS},
      {Col:"CG", Nom:"Carte grise", Val: varVeh.CG},
      {Col:"CT", Nom:"Carte de transport", Val: varVeh.CT},
      {Col:"Vignette", Nom:"Vignette", Val: varVeh.Vignette},
      {Col:"Assurance", Nom:"Assurance", Val: varVeh.Assurance},
      {Col:"Recepisse", Nom:"Récépissé d'immatriculation", Val: varVeh.Recepisse},
      {Col:"Autorisation", Nom:"Autorisation de circuler", Val: varVeh.Autorisation}
    ),
    Not(Upper(Trim(Val)) in ["X";"+"])
  ))
```
La ligne Patente vaut « X » pour un tracteur : elle est considérée comme déjà renseignée et n'apparaît donc jamais pour un tracteur. Si Power Apps signale une erreur de type sur `varVeh.Patente` quand le type est Tracteur, remplacez-la par `"X"` et traitez la Patente avec une galerie séparée visible seulement pour Remorque.

**Items de `galPieces`** : `colPieces`. Dans chaque ligne : une étiquette `ThisItem.Nom` et un contrôle **Radio** `rdYN` avec `Items = ["Oui";"Non"]`, sans valeur par défaut.

**Visible des blocs Commentaire, Site et Enregistrer** : `!IsBlank(varVeh)`. Ajoutez une étiquette « Toutes les pièces sont déjà renseignées. » visible si `!IsBlank(varVeh) && CountRows(colPieces)=0`.

**DisplayMode de `btnSave`** :
```
If(!IsBlank(ddQui.Selected) && !IsBlank(rdSite.Selected) && !IsBlank(varVeh) && CountRows(colPieces)>0
   && CountRows(Filter(galPieces.AllItems, IsBlank(rdYN.Selected))) = 0,
   DisplayMode.Edit, DisplayMode.Disabled)
```

**OnSelect de `btnSave`** (relit, puis écrit seulement ce qui est encore vide) :
```
Set(varFresh, LookUp(If(rdType.Selected.Value="Tracteur", Tracteur, Remorque), ID = varVeh.ID));
ClearCollect(colRep, ForAll(galPieces.AllItems, {Col: Col, Val: If(rdYN.Selected.Value="Oui","X","+")}));
// exemple pour le tracteur (répétez le motif pour chaque colonne ; pour la remorque, ajoutez Patente)
Patch(Tracteur, varFresh, {
  CS: If(Upper(Trim(varFresh.CS)) in ["X";"+"], varFresh.CS, Coalesce(LookUp(colRep, Col="CS").Val, varFresh.CS)),
  CG: If(Upper(Trim(varFresh.CG)) in ["X";"+"], varFresh.CG, Coalesce(LookUp(colRep, Col="CG").Val, varFresh.CG)),
  /* ... CT, Vignette, Assurance, Recepisse, Autorisation de la même façon ... */
  Commentaire: If(IsBlank(txtCom.Text), varFresh.Commentaire, If(IsBlank(varFresh.Commentaire), txtCom.Text, varFresh.Commentaire & " ; " & txtCom.Text)),
  Site: rdSite.Selected.Value,
  RealisePar: If(IsBlank(varFresh.RealisePar), ddQui.Selected.Value,
                 If(ddQui.Selected.Value in varFresh.RealisePar, varFresh.RealisePar, varFresh.RealisePar & " / " & ddQui.Selected.Value))
});
Notify("Enregistré pour " & varVeh.Chronos, NotificationType.Success);
Set(varVeh, Blank()); Reset(txtChrono); Reset(txtCom)
```
Remplacez `Tracteur` par `Remorque` dans une branche `If(rdType...)` ou faites deux boutons visibles selon le type.

### 4.4 Publier et partager

1. **Enregistrer, puis Publier**.
2. **Partager** : ajoutez vos agents (ou un groupe de sécurité) comme utilisateurs de l'application.
3. Donnez-leur aussi les droits **Contribution** sur les deux listes SharePoint.
4. Ils ouvrent l'application depuis l'application mobile Power Apps ou depuis un navigateur.

### 4.5 Retrouver un fichier Excel à jour

Sur chaque liste SharePoint : **Exporter > Exporter vers Excel**. Pour retrouver la mise en forme exacte de la Base, copiez les valeurs dans la copie d'origine par chronos.

## 5. Contrôles à faire après la création

1. Choisir un chrono dont toutes les pièces sont renseignées : l'écran doit afficher le message « rien à saisir ».
2. Choisir un chrono avec 2 pièces manquantes : seules ces 2 pièces apparaissent.
3. Répondre Non : la cellule doit contenir un simple +, pas une erreur.
4. Enregistrer depuis deux téléphones à la fois sur le même véhicule : la pièce déjà saisie ne doit pas être écrasée.
5. Vérifier que la colonne Site reçoit exactement le site choisi.
