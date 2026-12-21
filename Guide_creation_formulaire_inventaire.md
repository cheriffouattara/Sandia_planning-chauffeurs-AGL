# Formulaire d'inventaire avec Power Apps, pas à pas (première fois)

Ce guide remplace la version précédente. Il est plus simple : **une seule liste SharePoint** pour les tracteurs et les remorques, et **Power Apps seul**. Power Automate n'est pas nécessaire : l'application écrit elle-même dans la liste.

Je n'ai pas pu tester ces étapes dans votre environnement Microsoft 365. Les noms de menus peuvent légèrement différer chez vous. Si une formule affiche une erreur, c'est presque toujours un nom de colonne : cliquez sur le nom dans le panneau Données et utilisez celui que Power Apps affiche.

## Étape 0 : vérifier que vous avez Power Apps (2 minutes)

1. Ouvrez https://make.powerapps.com et connectez-vous avec votre compte AGL.
2. Si la page s'ouvre avec « Créer » dans le menu de gauche, vous pouvez continuer.
3. Sinon, demandez à votre service informatique l'accès à Power Apps et à SharePoint.

## Étape 1 : préparer le fichier Excel (sur votre ordinateur)

1. Faites une **copie** de `BASE_INVENTAIRE_mis_a_jour.xlsx`. Ne touchez pas à l'original.
2. Dans la copie, créez une **nouvelle feuille** appelée `Inventaire`.
3. Dans la ligne 1, écrivez exactement ces en-têtes, sans accents ni espaces :

   `Type | Chronos | Immat | Marque | Patente | CS | CG | CT | Vignette | Assurance | Recepisse | Autorisation | Commentaire | RealisePar | Site`

4. Copiez les lignes des deux feuilles d'origine dans `Inventaire` :
   - Tracteurs : `Type` = Tracteur. Laissez `Patente` vide. Les autres colonnes se recopient dans l'ordre : chrono, immatriculation, marque, CS à Autorisation, commentaire, réalisé par, site.
   - Remorques : `Type` = Remorque, avec la patente.
   - **N'importez pas les lignes d'en-tête répétées** (celles où la colonne Chronos contient « CHRONOS »).
5. Sélectionnez la colonne **Chronos** et mettez-la au **format Texte** (Accueil, menu des formats). Cela évite que Power Apps l'affiche avec un séparateur de milliers. Retapez les chronos si Excel les a déjà convertis en nombres.
6. Sélectionnez toutes les données (en-têtes inclus), **Insertion > Tableau**, cochez « Mon tableau comporte des en-têtes ». Notez le nom du tableau (Création de tableau, en haut à gauche).

## Étape 2 : créer la liste SharePoint

1. Onglet **Création de tableau > Exporter > Exporter la table vers une liste SharePoint**.
2. Collez l'adresse de votre site SharePoint, par exemple `https://agl.sharepoint.com/sites/flotte`. Demandez-la à votre service informatique si vous ne l'avez pas.
3. Nommez la liste `Inventaire`, puis terminez.
4. Ouvrez la liste dans SharePoint et vérifiez qu'elle contient toutes les lignes (environ 470 véhicules). Toutes les colonnes de pièces doivent être du type **Ligne de texte unique**. SharePoint ajoute une colonne « Titre » : ignorez-la.

## Étape 3 : créer l'application

1. Sur make.powerapps.com : **Créer > Application canevas vide**, format **Téléphone**, nom `Inventaire AGL`.
2. Dans le menu de gauche, **Données > Ajouter des données > SharePoint**. Collez l'adresse du site, cochez la liste `Inventaire`, puis Connecter.
3. **Paramètres > Général** : mettez « Limite de lignes de données » à **2000**.

## Étape 4 : les contrôles (Insertion dans le menu du haut)

Pour chaque contrôle : insérez-le, renommez-le dans l'arbre de gauche, puis collez la formule dans la propriété indiquée (barre de formule, en haut). Placez-les dans cet ordre, de haut en bas.

| Contrôle | Nom | Propriété | Formule |
|---|---|---|---|
| Liste déroulante | `ddQui` | `Items` | `["Koné Moussa";"Kouassi Grâce";"Cissé Allassane Bacongo";"N'Guessan Beugré Médard";"ABAKA"]` |
| Boutons radio | `rdType` | `Items` | `["Tracteur";"Remorque"]` |
| Boutons radio | `rdType` | `Default` | `""` |
| Boutons radio | `rdType` | `OnChange` | `Set(varVeh, Blank()); Clear(colPieces); Reset(txtChrono)` |
| Zone de texte | `txtChrono` | `HintText` | `"Tapez les premiers chiffres"` |
| Zone de texte | `txtChrono` | `Visible` | `IsBlank(varVeh)` |
| Galerie verticale vide | `galSugg` | `Items` | voir bloc 1 |
| Galerie verticale vide | `galSugg` | `Visible` | `IsBlank(varVeh)` |
| Étiquette (dans galSugg) | | `Text` | `ThisItem.Chronos & "  " & ThisItem.Immat` |
| Étiquette | `lblVeh` | `Text` | `varVeh.Chronos & "  " & varVeh.Immat` |
| Étiquette | `lblVeh` | `Visible` | `!IsBlank(varVeh)` |
| Bouton | `btnChange` | `Text` / `Visible` | `"Changer"` / `!IsBlank(varVeh)` |
| Bouton | `btnChange` | `OnSelect` | `Set(varVeh, Blank()); Clear(colPieces); Reset(txtChrono)` |
| Galerie verticale vide | `galPieces` | `Items` | `colPieces` |
| Galerie verticale vide | `galPieces` | `Visible` | `!IsBlank(varVeh)` |
| Étiquette (dans galPieces) | | `Text` | `ThisItem.Nom` |
| Boutons radio (dans galPieces) | `rdYN` | `Items` / `Default` | `["Oui";"Non"]` / `""` |
| Étiquette | `lblRien` | `Text` | `"Toutes les pièces sont déjà renseignées. Rien à saisir."` |
| Étiquette | `lblRien` | `Visible` | `!IsBlank(varVeh) && CountRows(colPieces)=0` |
| Zone de texte | `txtCom` | `HintText` | `"Commentaire (facultatif)"` |
| Boutons radio | `rdSite` | `Items` / `Default` | `["Vridi";"Yopougon"]` / `""` |
| Bouton | `btnSave` | `Text` | `"Enregistrer"` |

`txtCom`, `rdSite` et `btnSave` ont aussi `Visible = !IsBlank(varVeh) && CountRows(colPieces)>0`.

**Chargement au démarrage.** Cliquez sur **App** dans l'arbre, propriété `OnStart` :
```
ClearCollect(colVeh, ShowColumns(Inventaire, "ID", "Type", "Chronos", "Immat", "Marque"));
Set(varVeh, Blank())
```
Cliquez ensuite sur les trois points de App > **Exécuter OnStart** pour le lancer une fois dans l'éditeur.

**Bloc 1, `Items` de `galSugg` (suggestions de chrono)** :
```
If(Len(txtChrono.Text) >= 2,
   FirstN(Filter(colVeh, Type = rdType.Selected.Value, StartsWith(Text(Chronos), txtChrono.Text)), 8))
```

**Bloc 2, `OnSelect` de l'étiquette dans `galSugg` (relit le véhicule et calcule les pièces restantes)** :
```
Set(varVeh, LookUp(Inventaire, ID = ThisItem.ID));
ClearCollect(colPieces,
  Filter(
    Table(
      {Col:"Patente",      Nom:"Patente",                      Val: varVeh.Patente},
      {Col:"CS",           Nom:"Carte de stationnement",       Val: varVeh.CS},
      {Col:"CG",           Nom:"Carte grise",                  Val: varVeh.CG},
      {Col:"CT",           Nom:"Carte de transport",           Val: varVeh.CT},
      {Col:"Vignette",     Nom:"Vignette",                     Val: varVeh.Vignette},
      {Col:"Assurance",    Nom:"Assurance",                    Val: varVeh.Assurance},
      {Col:"Recepisse",    Nom:"Récépissé d'immatriculation",  Val: varVeh.Recepisse},
      {Col:"Autorisation", Nom:"Autorisation de circuler",     Val: varVeh.Autorisation}
    ),
    !(Upper(Trim(Val)) in ["X"; "+"]) && (Col <> "Patente" || varVeh.Type = "Remorque")
  ));
Reset(txtCom)
```
La patente n'est jamais proposée pour un tracteur.

**Bloc 3, `DisplayMode` de `btnSave`** (le bouton reste grisé tant que tout n'est pas rempli) :
```
If(!IsBlank(ddQui.Selected.Value) && !IsBlank(rdSite.Selected.Value) && !IsBlank(varVeh)
   && CountRows(colPieces) > 0
   && CountRows(Filter(galPieces.AllItems, IsBlank(rdYN.Selected.Value))) = 0,
   DisplayMode.Edit, DisplayMode.Disabled)
```

**Bloc 4, `OnSelect` de `btnSave`** (relit la ligne, n'écrit que les pièces encore vides) :
```
Set(varFresh, LookUp(Inventaire, ID = varVeh.ID));
ClearCollect(colRep, ForAll(galPieces.AllItems, {Col: Col, Val: If(rdYN.Selected.Value = "Oui", "X", "+")}));
Patch(Inventaire, varFresh, {
  Patente:      If(Upper(Trim(varFresh.Patente)) in ["X";"+"],      varFresh.Patente,      Coalesce(LookUp(colRep, Col="Patente").Val,      varFresh.Patente)),
  CS:           If(Upper(Trim(varFresh.CS)) in ["X";"+"],           varFresh.CS,           Coalesce(LookUp(colRep, Col="CS").Val,           varFresh.CS)),
  CG:           If(Upper(Trim(varFresh.CG)) in ["X";"+"],           varFresh.CG,           Coalesce(LookUp(colRep, Col="CG").Val,           varFresh.CG)),
  CT:           If(Upper(Trim(varFresh.CT)) in ["X";"+"],           varFresh.CT,           Coalesce(LookUp(colRep, Col="CT").Val,           varFresh.CT)),
  Vignette:     If(Upper(Trim(varFresh.Vignette)) in ["X";"+"],     varFresh.Vignette,     Coalesce(LookUp(colRep, Col="Vignette").Val,     varFresh.Vignette)),
  Assurance:    If(Upper(Trim(varFresh.Assurance)) in ["X";"+"],    varFresh.Assurance,    Coalesce(LookUp(colRep, Col="Assurance").Val,    varFresh.Assurance)),
  Recepisse:    If(Upper(Trim(varFresh.Recepisse)) in ["X";"+"],    varFresh.Recepisse,    Coalesce(LookUp(colRep, Col="Recepisse").Val,    varFresh.Recepisse)),
  Autorisation: If(Upper(Trim(varFresh.Autorisation)) in ["X";"+"], varFresh.Autorisation, Coalesce(LookUp(colRep, Col="Autorisation").Val, varFresh.Autorisation)),
  Commentaire:  If(IsBlank(txtCom.Text), varFresh.Commentaire,
                   If(IsBlank(varFresh.Commentaire), txtCom.Text, varFresh.Commentaire & " ; " & txtCom.Text)),
  Site:         rdSite.Selected.Value,
  RealisePar:   If(IsBlank(varFresh.RealisePar), ddQui.Selected.Value,
                   If(ddQui.Selected.Value in varFresh.RealisePar, varFresh.RealisePar,
                      varFresh.RealisePar & " / " & ddQui.Selected.Value))
});
Notify("Enregistré pour " & varVeh.Chronos, NotificationType.Success);
Set(varVeh, Blank()); Clear(colPieces); Reset(txtChrono); Reset(txtCom)
```

## Étape 5 : tester dans l'éditeur

Appuyez sur F5 (aperçu) et vérifiez :
1. Tapez « 4119 » après avoir choisi Tracteur : les chronos de la liste apparaissent.
2. Choisissez-en un dont certaines pièces sont déjà à X : elles ne sont pas proposées.
3. Répondez Oui à une pièce et Non à une autre, choisissez un site et enregistrez.
4. Ouvrez la liste SharePoint : la pièce Oui contient `X`, la pièce Non contient `+`, et Site, RealisePar et Commentaire sont remplis.
5. Choisissez un véhicule complet : vous voyez « rien à saisir ».

## Étape 6 : publier et partager

1. **Fichier > Enregistrer**, puis **Publier**.
2. **Partager** (en haut à droite) : ajoutez vos agents ou un groupe. Ce sont des comptes de votre organisation.
3. Dans SharePoint, donnez à ces mêmes personnes le droit **Contribution** sur la liste `Inventaire` (Paramètres de la liste, Autorisations). Sans cela, l'application s'ouvre mais l'enregistrement échoue.
4. Vos agents installent l'application Power Apps sur leur téléphone (ou ouvrent le lien dans un navigateur) et se connectent avec leur compte AGL.

## Étape 7 : récupérer un Excel à jour

Dans la liste SharePoint : **Exporter > Exporter vers Excel**. Le fichier obtenu est à plat, une ligne par véhicule. Pour retrouver la mise en forme de votre Base, copiez les valeurs par chrono dans une copie de la Base.

## Ce que cette version ne fait pas

- Elle demande un **compte AGL** pour se connecter. Il n'existe pas de lien ouvert sans identification avec Power Apps.
- Si deux agents enregistrent le même véhicule exactement au même moment, le dernier enregistrement gagne sur les cases de commentaire et de site.
