# -*- coding: utf-8 -*-
"""
Generateur des classeurs AGL - Gestion des demandes de camions.

Produit deux fichiers :
  - AGL_Gestion_Demandes_Camions.xlsx      (outil operationnel)
  - AGL_Guide_Utilisateur.xlsx             (guide utilisateur, classeur separe)

Tout est pilote par ce script : pour faire evoluer la structure, modifier ici
puis relancer `python3 scripts/build_workbooks.py`.
"""

import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.protection import SheetProtection

# --------------------------------------------------------------------------
# Charte graphique AGL
# --------------------------------------------------------------------------
BLEU_AGL      = "003057"   # bleu marine dominant
BLEU_CLAIR    = "1B5E8C"   # bleu secondaire (sous-titres de bloc)
VERT_AGL      = "78BE20"   # vert d'accent
VERT_PALE     = "EAF6D9"
GRIS_CALC     = "EEF2F6"   # colonnes calculees
GRIS_BORD     = "B8C4CF"
GRIS_TECH     = "DCE3EA"   # zone technique
BLANC         = "FFFFFF"
ROUGE_PALE    = "FBE3E3"
ORANGE_PALE   = "FDF0DA"
JAUNE_PARAM   = "FFF6CC"   # cellules de parametrage a remplir

POLICE = "Arial"

F_TITRE   = Font(name=POLICE, size=14, bold=True, color=BLANC)
F_SOUS    = Font(name=POLICE, size=10, italic=True, color="44586B")
F_ENTETE  = Font(name=POLICE, size=9,  bold=True, color=BLANC)
F_BLOC    = Font(name=POLICE, size=11, bold=True, color=BLANC)
F_CORPS   = Font(name=POLICE, size=10, color="1A1A1A")
F_CALC    = Font(name=POLICE, size=10, color="1A1A1A")
F_TECH    = Font(name=POLICE, size=8,  color="7A8896")
F_LABEL   = Font(name=POLICE, size=10, bold=True, color="1A1A1A")

FILL_TITRE = PatternFill("solid", fgColor=BLEU_AGL)
FILL_BLOC  = PatternFill("solid", fgColor=BLEU_CLAIR)
FILL_ENT   = PatternFill("solid", fgColor=BLEU_AGL)
FILL_ENTC  = PatternFill("solid", fgColor=BLEU_CLAIR)   # entete de colonne calculee
FILL_CALC  = PatternFill("solid", fgColor=GRIS_CALC)
FILL_SAISIE= PatternFill("solid", fgColor=BLANC)
FILL_TECH  = PatternFill("solid", fgColor=GRIS_TECH)
FILL_VERT  = PatternFill("solid", fgColor=VERT_PALE)
FILL_PARAM = PatternFill("solid", fgColor=JAUNE_PARAM)

_bord = Side(style="thin", color=GRIS_BORD)
BORDURE = Border(left=_bord, right=_bord, top=_bord, bottom=_bord)

ALIGN_ENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_C   = Alignment(horizontal="center", vertical="center")
ALIGN_L   = Alignment(horizontal="left", vertical="center")

LIBRE   = Protection(locked=False)
VERROU  = Protection(locked=True)

PREMIERE_LIGNE = 4          # premiere ligne de donnees
NB_LIGNES      = int(os.environ.get("AGL_NB_LIGNES", "500"))
DERNIERE_LIGNE = PREMIERE_LIGNE + NB_LIGNES - 1   # 503
NB_REF         = 100        # lignes des referentiels
DERNIERE_REF   = PREMIERE_LIGNE + NB_REF - 1      # 103


# --------------------------------------------------------------------------
# Aides de mise en forme
# --------------------------------------------------------------------------
def bandeau(ws, texte, derniere_col, sous_titre=None):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=derniere_col)
    c = ws.cell(row=1, column=1, value=texte)
    c.font, c.fill, c.alignment = F_TITRE, FILL_TITRE, ALIGN_L
    ws.row_dimensions[1].height = 28
    if sous_titre:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=derniere_col)
        c = ws.cell(row=2, column=2 - 1, value=sous_titre)
        c.font, c.alignment = F_SOUS, ALIGN_L
        ws.row_dimensions[2].height = 18


def entetes(ws, ligne, colonnes, calculees=(), techniques=()):
    """colonnes : liste de (libelle, largeur). calculees/techniques : index 1-based."""
    for i, (libelle, largeur) in enumerate(colonnes, start=1):
        c = ws.cell(row=ligne, column=i, value=libelle)
        if i in techniques:
            c.fill = PatternFill("solid", fgColor="7A8896")
        elif i in calculees:
            c.fill = FILL_ENTC
        else:
            c.fill = FILL_ENT
        c.font, c.alignment, c.border = F_ENTETE, ALIGN_ENT, BORDURE
        ws.column_dimensions[get_column_letter(i)].width = largeur
    ws.row_dimensions[ligne].height = 46


def corps(ws, colonnes, calculees=(), techniques=(), fmt=None, centrees=()):
    """Applique le style des lignes de donnees."""
    fmt = fmt or {}
    for r in range(PREMIERE_LIGNE, DERNIERE_LIGNE + 1):
        for i in range(1, len(colonnes) + 1):
            c = ws.cell(row=r, column=i)
            c.border = BORDURE
            if i in techniques:
                c.fill, c.font, c.protection = FILL_TECH, F_TECH, VERROU
            elif i in calculees:
                c.fill, c.font, c.protection = FILL_CALC, F_CALC, VERROU
            else:
                c.fill, c.font, c.protection = FILL_SAISIE, F_CORPS, LIBRE
            c.alignment = ALIGN_C if i in centrees else ALIGN_L
            if i in fmt:
                c.number_format = fmt[i]
        ws.row_dimensions[r].height = 16


def dv(ws, formule, plage, titre, message, style="stop"):
    v = DataValidation(type="list", formula1=formule, allow_blank=True,
                       showDropDown=False, errorStyle=style)
    v.error = message
    v.errorTitle = titre
    v.showErrorMessage = True
    ws.add_data_validation(v)
    v.add(plage)
    return v


def liste_ref(colonne):
    """Liste dynamique sur une colonne du referentiel : s'etend des qu'on ajoute une ligne."""
    return ('OFFSET(REFERENTIELS!${c}${d},0,0,MAX(1,COUNTIF(REFERENTIELS!${c}${d}:${c}${f},"?*")),1)'
            .format(c=colonne, d=PREMIERE_LIGNE, f=DERNIERE_REF))


# ==========================================================================
#  CLASSEUR PRINCIPAL
# ==========================================================================
wb = Workbook()

ws_dem = wb.active
ws_dem.title = "DEMANDES"
ws_aff = wb.create_sheet("AFFECTATIONS")
ws_par = wb.create_sheet("PARC_CAMIONS")
ws_chf = wb.create_sheet("CHAUFFEURS")
ws_sch = wb.create_sheet("SCHEMA")
ws_ref = wb.create_sheet("REFERENTIELS")
ws_dsh = wb.create_sheet("DASHBOARD")


# --------------------------------------------------------------------------
# 1. REFERENTIELS
# --------------------------------------------------------------------------
REF_COLS = [
    ("Type de véhicule", 22), ("Tracteur ?\n(OUI / NON)", 12), ("Type de rac", 18),
    ("Priorité", 14), ("Type de besoin", 20), ("Mode d'affectation", 18),
    ("Statut d'accès", 16), ("Statut du véhicule\n(facultatif)", 18),
    ("Transporteur sous-traitant", 26), ("Destination", 22),
    ("Validation du recours", 20), ("Statut de la demande\n(référence)", 20),
    ("", 3), ("Service", 20), ("Objectif de satisfaction globale", 26),
]
bandeau(ws_sch, "AGL · GESTION DES DEMANDES DE CAMIONS", 24)
bandeau(ws_ref, "RÉFÉRENTIELS · listes déroulantes de l'outil", 15)
ws_ref.cell(row=2, column=1,
            value="Chaque colonne alimente une liste déroulante. Ajoutez une ligne sous la dernière valeur "
                  "et elle apparaît immédiatement dans les menus. Ne laissez pas de ligne vide au milieu d'une liste.")
ws_ref.cell(row=2, column=1).font = F_SOUS

entetes(ws_ref, 3, REF_COLS, calculees=(13,))
for r in range(PREMIERE_LIGNE, DERNIERE_REF + 1):
    for i in range(1, len(REF_COLS) + 1):
        c = ws_ref.cell(row=r, column=i)
        c.border, c.font, c.alignment = BORDURE, F_CORPS, ALIGN_L
        c.fill = FILL_PARAM if i in (14, 15) else FILL_SAISIE
        c.protection = LIBRE
        if i == 15:
            c.number_format = "0.0%"
            c.alignment = ALIGN_C

DONNEES_REF = {
    1:  ["Benne", "Tracteur 4x2", "Tracteur 6x4", "Rac 20 pieds", "Rac 40 pieds", "VL", "Heliconia"],
    2:  ["NON", "OUI", "OUI", "NON", "NON", "NON", "NON"],
    3:  ["Rac 20 pieds", "Rac 40 pieds"],
    4:  ["Normale", "Urgente", "Critique"],
    5:  ["Import", "Export", "Mise à disposition", "Transfert interne", "Autre"],
    6:  ["Flotte propre", "Sous-traitance"],
    7:  ["Oui", "Non", "Accès journalier"],
    8:  ["Disponible", "En mission", "En panne", "En maintenance", "Immobilisé"],
    9:  [],
    10: ["CIT", "ATL", "PAA", "Vridi", "Yopougon", "Abidjan (autre)", "Intérieur du pays"],
    11: ["Oui", "Non", "En attente", "Sans objet"],
    12: ["Nouvelle", "En traitement", "Affectée", "Partiellement satisfaite", "Satisfaite", "Annulée"],
    14: ["DST"],
}
for col, valeurs in DONNEES_REF.items():
    for k, v in enumerate(valeurs):
        ws_ref.cell(row=PREMIERE_LIGNE + k, column=col, value=v)
ws_ref.cell(row=PREMIERE_LIGNE, column=15, value=0.85)

ws_ref.cell(row=DERNIERE_REF + 2, column=1,
            value="Colonne « Tracteur ? » : mettre OUI uniquement pour les types qui peuvent être attelés à une rac. "
                  "C'est cette colonne qui déclenche la question de l'attelage dans la feuille DEMANDES.").font = F_SOUS
ws_ref.cell(row=DERNIERE_REF + 3, column=1,
            value="Colonnes jaunes « Service » / « Objectif » : objectif de satisfaction globale suivi dans le DASHBOARD. "
                  "L'objectif DST à 85 % est celui fixé par la direction ; les autres services peuvent rester vides.").font = F_SOUS
ws_ref.freeze_panes = "A4"


# --------------------------------------------------------------------------
# 2. SCHEMA (organigramme + zone technique des listes en cascade)
# --------------------------------------------------------------------------
ws_sch.cell(row=1, column=1, value="SCHÉMA D'ORGANISATION · services et sous-services")
ws_sch.cell(row=2, column=1,
            value="Modifiez librement les colonnes A et B. Une ligne ajoutée ici met à jour immédiatement "
                  "les listes déroulantes « Service demandeur » et « Sous-service » de la feuille DEMANDES.").font = F_SOUS

SCH_COLS = [("Service demandeur", 24), ("Sous-service", 24),
            ("Clé technique (auto)", 20), ("N° service (auto)", 16)]
entetes(ws_sch, 3, SCH_COLS, calculees=(3, 4))
for r in range(PREMIERE_LIGNE, DERNIERE_REF + 1):
    for i in (1, 2, 3, 4):
        c = ws_sch.cell(row=r, column=i)
        c.border, c.font, c.alignment = BORDURE, F_CORPS, ALIGN_L
        if i in (3, 4):
            c.fill, c.font, c.protection = FILL_CALC, F_TECH, VERROU
        else:
            c.fill, c.protection = FILL_SAISIE, LIBRE

ORGANIGRAMME = [
    ("DST", "Import"), ("DST", "Export"),
    ("Conventionnel", "Import"), ("Conventionnel", "Export"), ("Conventionnel", "TOP"),
    ("Manutention", "MANU Sucre"), ("Manutention", "MANU Cacao"),
    ("Mission", "Général"),
    ("Oil & Gaz", "Général"),
]
for k, (svc, sous) in enumerate(ORGANIGRAMME):
    ws_sch.cell(row=PREMIERE_LIGNE + k, column=1, value=svc)
    ws_sch.cell(row=PREMIERE_LIGNE + k, column=2, value=sous)

for r in range(PREMIERE_LIGNE, DERNIERE_REF + 1):
    ws_sch.cell(row=r, column=3, value='=IF($A{r}="","",$A{r}&"#"&COUNTIF($A${p}:$A{r},$A{r}))'
                .format(r=r, p=PREMIERE_LIGNE))
    ws_sch.cell(row=r, column=4,
                value='=IF($A{r}="","",IF(COUNTIF($A${p}:$A{r},$A{r})=1,MAX($D$3:D{pr})+1,""))'
                .format(r=r, p=PREMIERE_LIGNE, pr=r - 1))

# --- zone technique -------------------------------------------------------
NB_SERVICES = 12      # colonnes F..Q
NB_SOUS     = 20      # lignes 6..25
COL_S0 = 6            # F

c = ws_sch.cell(row=2, column=COL_S0,
                value="ZONE TECHNIQUE · générée automatiquement · ne rien saisir dans les colonnes F à X")
c.font = Font(name=POLICE, size=9, bold=True, color="7A8896")

for j in range(NB_SERVICES):
    col = get_column_letter(COL_S0 + j)
    ws_sch.cell(row=3, column=COL_S0 + j, value=j + 1)
    ws_sch.cell(row=4, column=COL_S0 + j,
                value='=IFERROR(INDEX($A${p}:$A${f},MATCH({c}$3,$D${p}:$D${f},0)),"")'
                .format(p=PREMIERE_LIGNE, f=DERNIERE_REF, c=col))
    ws_sch.cell(row=5, column=COL_S0 + j,
                value='=IF({c}$4="",1,MAX(1,COUNTIF($A${p}:$A${f},{c}$4)))'
                .format(c=col, p=PREMIERE_LIGNE, f=DERNIERE_REF))
    for k in range(NB_SOUS):
        ws_sch.cell(row=6 + k, column=COL_S0 + j,
                    value='=IFERROR(INDEX($B${p}:$B${f},MATCH({c}$4&"#"&ROW()-5,$C${p}:$C${f},0)),"")'
                    .format(p=PREMIERE_LIGNE, f=DERNIERE_REF, c=col))

# matrice attelage (S..T = 19..20)
COL_AT = 19
ws_sch.cell(row=4, column=COL_AT,     value="OUI")
ws_sch.cell(row=4, column=COL_AT + 1, value="NON")
ws_sch.cell(row=5, column=COL_AT,     value=2)
ws_sch.cell(row=5, column=COL_AT + 1, value=1)
ws_sch.cell(row=6, column=COL_AT,     value="Oui")
ws_sch.cell(row=7, column=COL_AT,     value="Non")
ws_sch.cell(row=6, column=COL_AT + 1, value="Sans objet")

# matrice rac (V..X = 22..24)
COL_RC = 22
ws_sch.cell(row=4, column=COL_RC,     value="Oui")
ws_sch.cell(row=4, column=COL_RC + 1, value="Non")
ws_sch.cell(row=4, column=COL_RC + 2, value="Sans objet")
ws_sch.cell(row=5, column=COL_RC,
            value='=MAX(1,COUNTIF(REFERENTIELS!$C${p}:$C${f},"?*"))'.format(p=PREMIERE_LIGNE, f=DERNIERE_REF))
ws_sch.cell(row=5, column=COL_RC + 1, value=1)
ws_sch.cell(row=5, column=COL_RC + 2, value=1)
for k in range(NB_SOUS):
    ws_sch.cell(row=6 + k, column=COL_RC,
                value='=IFERROR(INDEX(REFERENTIELS!$C${p}:$C${f},ROW()-5),"")'
                .format(p=PREMIERE_LIGNE, f=DERNIERE_REF))
ws_sch.cell(row=6, column=COL_RC + 1, value="Sans objet")
ws_sch.cell(row=6, column=COL_RC + 2, value="Sans objet")

for col in range(COL_S0, COL_RC + 3):
    ws_sch.column_dimensions[get_column_letter(col)].width = 15
    for r in range(3, 6 + NB_SOUS):
        c = ws_sch.cell(row=r, column=col)
        c.fill, c.font, c.border, c.protection = FILL_TECH, F_TECH, BORDURE, VERROU
        c.alignment = ALIGN_C

dv(ws_sch, liste_ref("A"), "A4:A{}".format(DERNIERE_REF), "Service",
   "Vous pouvez saisir librement un nouveau service ici.", style="warning")
ws_sch.freeze_panes = "A4"


# --------------------------------------------------------------------------
# 3. PARC_CAMIONS
# --------------------------------------------------------------------------
PARC_COLS = [("Chrono", 14), ("Immatriculation", 20), ("Type de véhicule", 22),
             ("Accès CIT", 14), ("Accès ATL", 14), ("Accès PAA", 14),
             ("Statut du véhicule\n(facultatif)", 18), ("Observation", 34)]
bandeau(ws_par, "PARC CAMIONS · référentiel des véhicules AGL", len(PARC_COLS))
ws_par.cell(row=2, column=1,
            value="Le chrono est le code interne qui identifie le véhicule. C'est lui qui sera saisi dans la feuille "
                  "AFFECTATIONS ; l'immatriculation et le type remontent automatiquement.").font = F_SOUS
entetes(ws_par, 3, PARC_COLS)
corps(ws_par, PARC_COLS, centrees=(1, 4, 5, 6, 7))
EXEMPLES_PARC = [
    ("CH-0142", "1234 AB 01", "Tracteur 6x4", "Oui", "Oui", "Accès journalier", "Disponible", "Ligne d'exemple, à effacer"),
    ("CH-0207", "5678 CD 01", "Benne",        "Oui", "Non", "Non",              "Disponible", "Ligne d'exemple, à effacer"),
    ("RC-0311", "9012 EF 01", "Rac 40 pieds", "Oui", "Oui", "Oui",              "Disponible", "Ligne d'exemple, à effacer"),
]
for k, ligne in enumerate(EXEMPLES_PARC):
    for i, v in enumerate(ligne, start=1):
        ws_par.cell(row=PREMIERE_LIGNE + k, column=i, value=v)

dv(ws_par, liste_ref("A"), "C4:C{}".format(DERNIERE_LIGNE), "Type de véhicule",
   "Choisissez un type de la feuille REFERENTIELS, ou ajoutez-le d'abord dans cette feuille.")
for col in ("D", "E", "F"):
    dv(ws_par, liste_ref("G"), "{c}4:{c}{f}".format(c=col, f=DERNIERE_LIGNE), "Accès",
       "Valeurs autorisées : Oui, Non, Accès journalier.")
dv(ws_par, liste_ref("H"), "G4:G{}".format(DERNIERE_LIGNE), "Statut du véhicule",
   "Colonne facultative. Valeurs proposées dans la feuille REFERENTIELS.", style="warning")
for col in ("D", "E", "F"):
    rng = "{c}4:{c}{f}".format(c=col, f=DERNIERE_LIGNE)
    ws_par.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Non"'],
                                                      fill=PatternFill("solid", fgColor=ROUGE_PALE)))
    ws_par.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Accès journalier"'],
                                                      fill=PatternFill("solid", fgColor=ORANGE_PALE)))
ws_par.freeze_panes = "C4"
ws_par.auto_filter.ref = "A3:H{}".format(DERNIERE_LIGNE)


# --------------------------------------------------------------------------
# 4. CHAUFFEURS
# --------------------------------------------------------------------------
CHF_COLS = [("Nom et prénoms", 34), ("Accès CIT", 14), ("Accès ATL", 14), ("Accès PAA", 14)]
bandeau(ws_chf, "CHAUFFEURS · référentiel facultatif", len(CHF_COLS))
ws_chf.cell(row=2, column=1,
            value="Feuille facultative. Elle peut rester vide : dans la feuille AFFECTATIONS, le nom du chauffeur "
                  "se saisit librement et n'est pas contrôlé.").font = F_SOUS
entetes(ws_chf, 3, CHF_COLS)
corps(ws_chf, CHF_COLS, centrees=(2, 3, 4))
for i, v in enumerate(("KOUAME Yao Bernard", "Oui", "Oui", "Accès journalier"), start=1):
    ws_chf.cell(row=PREMIERE_LIGNE, column=i, value=v)
ws_chf.cell(row=PREMIERE_LIGNE, column=1).comment = None
for col in ("B", "C", "D"):
    dv(ws_chf, liste_ref("G"), "{c}4:{c}{f}".format(c=col, f=DERNIERE_LIGNE), "Accès",
       "Valeurs autorisées : Oui, Non, Accès journalier.")
    rng = "{c}4:{c}{f}".format(c=col, f=DERNIERE_LIGNE)
    ws_chf.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Non"'],
                                                      fill=PatternFill("solid", fgColor=ROUGE_PALE)))
    ws_chf.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Accès journalier"'],
                                                      fill=PatternFill("solid", fgColor=ORANGE_PALE)))
ws_chf.freeze_panes = "A4"
ws_chf.auto_filter.ref = "A3:D{}".format(DERNIERE_LIGNE)


# --------------------------------------------------------------------------
# 5. DEMANDES
# --------------------------------------------------------------------------
DEM_COLS = [
    ("N° de demande\n(auto)", 18), ("Date de la demande", 15), ("Service demandeur", 18),
    ("Sous-service", 17), ("Nom du demandeur", 24), ("Date du besoin", 15),
    ("Heure du besoin", 13), ("Destination", 18), ("Priorité", 12),
    ("Type de besoin", 18), ("Type de véhicule demandé", 20), ("Attelage rac ?", 14),
    ("Type de rac", 16), ("Camions\ndemandés", 11), ("Camions propres\naffectés", 13),
    ("Recours sous-traitance\nnécessaire ?\n(auto)", 15), ("Recours sous-traitance\nvalidé ?", 15),
    ("Camions\nsous-traités", 12), ("Total camions\naffectés\n(auto)", 12),
    ("Camions non\nsatisfaits\n(auto)", 12), ("Satisfaction\nflotte propre\n(auto)", 13),
    ("Satisfaction\nsous-traitance\n(auto)", 13), ("Satisfaction\nglobale\n(auto)", 13),
    ("Taux de recours\nsous-traitance\n(auto)", 14), ("Demande\nannulée ?", 12),
    ("Statut de la demande\n(auto)", 21), ("Commentaires du Service Matériel", 40),
    ("", 3), ("Tracteur ?\n(technique)", 12), ("Clé rac\n(technique)", 12),
    ("Lignes d'affectation\nsaisies (technique)", 14),
]
DEM_CALC = {1, 16, 19, 20, 21, 22, 23, 24, 26}
DEM_TECH = {28, 29, 30, 31}
DEM_FMT = {2: "DD/MM/YYYY", 6: "DD/MM/YYYY", 7: "HH:MM",
           14: "0", 15: "0", 18: "0", 19: "0", 20: "0",
           21: "0.0%", 22: "0.0%", 23: "0.0%", 24: "0.0%"}
DEM_CENTRE = {1, 2, 6, 7, 9, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 29, 30, 31}

bandeau(ws_dem, "DEMANDES DE CAMIONS · base de saisie des services demandeurs", len(DEM_COLS))
ws_dem.cell(row=2, column=1,
            value="Fond blanc = à saisir  ·  fond gris = calculé automatiquement, ne rien écrire dedans  ·  "
                  "les trois colonnes grisées de droite servent au fonctionnement des listes, laissez-les en place.")
ws_dem.cell(row=2, column=1).font = F_SOUS
entetes(ws_dem, 3, DEM_COLS, calculees=DEM_CALC, techniques=DEM_TECH)
corps(ws_dem, DEM_COLS, calculees=DEM_CALC, techniques=DEM_TECH, fmt=DEM_FMT, centrees=DEM_CENTRE)

P, F = PREMIERE_LIGNE, DERNIERE_LIGNE
for r in range(P, F + 1):
    ws_dem["A%d" % r] = ('=IF($B{r}="","","DEM-"&TEXT(YEAR($B{r}),"0000")&"-"&TEXT(ROW()-3,"0000"))'.format(r=r))
    ws_dem["P%d" % r] = '=IF($N{r}="","",IF($O{r}>=$N{r},"Non","Oui"))'.format(r=r)
    ws_dem["S%d" % r] = '=IF($N{r}="","",$O{r}+$R{r})'.format(r=r)
    ws_dem["T%d" % r] = '=IF($N{r}="","",MAX(0,$N{r}-$S{r}))'.format(r=r)
    ws_dem["U%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",$O{r}/$N{r})'.format(r=r)
    ws_dem["V%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",$R{r}/$N{r})'.format(r=r)
    ws_dem["W%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",MIN(1,($O{r}+$R{r})/$N{r}))'.format(r=r)
    ws_dem["X%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",$R{r}/$N{r})'.format(r=r)
    ws_dem["Z%d" % r] = (
        '=IF($N{r}="","",IF($Y{r}="Oui","Annulée",'
        'IF(AND($O{r}="",$R{r}="",$Q{r}=""),"Nouvelle",'
        'IF($S{r}>=$N{r},"Satisfaite",'
        'IF($Q{r}="En attente",IF($S{r}>0,"Affectée","En traitement"),'
        'IF($S{r}=0,"En traitement","Partiellement satisfaite"))))))'.format(r=r))
    ws_dem["AC%d" % r] = ('=IF($K{r}="","NON",IFERROR(INDEX(REFERENTIELS!$B${p}:$B${q},'
                          'MATCH($K{r},REFERENTIELS!$A${p}:$A${q},0)),"NON"))'
                          .format(r=r, p=P, q=DERNIERE_REF))
    ws_dem["AD%d" % r] = '=IF($L{r}="","Sans objet",$L{r})'.format(r=r)
    ws_dem["AE%d" % r] = ('=IF($A{r}="","",COUNTIF(AFFECTATIONS!$A${p}:$A${f},$A{r}))'
                          .format(r=r, p=P, f=F))

# listes deroulantes
SVC_LIST = 'OFFSET(SCHEMA!$F$4,0,0,1,MAX(1,COUNTIF(SCHEMA!$F$4:$Q$4,"?*")))'
SOUS_LIST = ('OFFSET(SCHEMA!$F$6,0,MATCH($C4,SCHEMA!$F$4:$Q$4,0)-1,'
             'INDEX(SCHEMA!$F$5:$Q$5,MATCH($C4,SCHEMA!$F$4:$Q$4,0)),1)')
ATT_LIST = ('OFFSET(SCHEMA!$S$6,0,MATCH($AC4,SCHEMA!$S$4:$T$4,0)-1,'
            'INDEX(SCHEMA!$S$5:$T$5,MATCH($AC4,SCHEMA!$S$4:$T$4,0)),1)')
RAC_LIST = ('OFFSET(SCHEMA!$V$6,0,MATCH($AD4,SCHEMA!$V$4:$X$4,0)-1,'
            'INDEX(SCHEMA!$V$5:$X$5,MATCH($AD4,SCHEMA!$V$4:$X$4,0)),1)')

dv(ws_dem, SVC_LIST, "C4:C%d" % F, "Service demandeur",
   "Choisissez un service du schéma d'organisation (feuille SCHEMA).")
dv(ws_dem, SOUS_LIST, "D4:D%d" % F, "Sous-service",
   "Renseignez d'abord le service demandeur en colonne C. La liste des sous-services en dépend.")
dv(ws_dem, liste_ref("J"), "H4:H%d" % F, "Destination",
   "Destination absente de la liste ? Ajoutez-la dans la feuille REFERENTIELS.", style="warning")
dv(ws_dem, liste_ref("D"), "I4:I%d" % F, "Priorité", "Choisissez une priorité de la feuille REFERENTIELS.")
dv(ws_dem, liste_ref("E"), "J4:J%d" % F, "Type de besoin", "Choisissez un type de besoin de la feuille REFERENTIELS.")
dv(ws_dem, liste_ref("A"), "K4:K%d" % F, "Type de véhicule", "Choisissez un type de la feuille REFERENTIELS.")
dv(ws_dem, ATT_LIST, "L4:L%d" % F, "Attelage rac",
   "La question ne se pose que pour un tracteur. Renseignez d'abord le type de véhicule en colonne K.")
dv(ws_dem, RAC_LIST, "M4:M%d" % F, "Type de rac",
   "Renseignez d'abord la colonne « Attelage rac ? ». Le type de rac ne s'applique qu'à un tracteur attelé.")
dv(ws_dem, liste_ref("K"), "Q4:Q%d" % F, "Validation du recours",
   "Valeurs autorisées : Oui, Non, En attente, Sans objet.")
dv(ws_dem, '"Oui,Non"', "Y4:Y%d" % F, "Annulation", "Valeurs autorisées : Oui ou Non.")

v_ent = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
v_ent.errorTitle, v_ent.error = "Nombre de camions", "Saisissez un nombre entier positif."
v_ent.showErrorMessage = True
ws_dem.add_data_validation(v_ent)
v_ent.add("N4:N%d" % F); v_ent.add("O4:O%d" % F)

v_st = DataValidation(type="custom", formula1='OR($Q4="Oui",$R4=0)', allow_blank=True)
v_st.errorTitle = "Recours non validé"
v_st.error = ("Vous ne pouvez pas affecter de camions sous-traités tant que la colonne Q "
              "« Recours sous-traitance validé ? » n'est pas à Oui. Si le recours est refusé, "
              "laissez 0 : la demande se clôt et la satisfaction est calculée sur la seule flotte propre.")
v_st.showErrorMessage = True
ws_dem.add_data_validation(v_st)
v_st.add("R4:R%d" % F)

# mises en forme conditionnelles
rouge = PatternFill("solid", fgColor=ROUGE_PALE)
orange = PatternFill("solid", fgColor=ORANGE_PALE)
vert = PatternFill("solid", fgColor=VERT_PALE)
ws_dem.conditional_formatting.add("P4:P%d" % F, CellIsRule(operator="equal", formula=['"Oui"'], fill=orange))
ws_dem.conditional_formatting.add("Q4:Q%d" % F, CellIsRule(operator="equal", formula=['"En attente"'], fill=orange))
ws_dem.conditional_formatting.add("T4:T%d" % F, CellIsRule(operator="greaterThan", formula=["0"], fill=rouge))
ws_dem.conditional_formatting.add("W4:W%d" % F, CellIsRule(operator="greaterThanOrEqual", formula=["1"], fill=vert))
ws_dem.conditional_formatting.add("W4:W%d" % F, CellIsRule(operator="equal", formula=["0"], fill=rouge))
ws_dem.conditional_formatting.add("W4:W%d" % F, CellIsRule(operator="between", formula=["0.0001", "0.9999"], fill=orange))
ws_dem.conditional_formatting.add("Z4:Z%d" % F, CellIsRule(operator="equal", formula=['"Satisfaite"'], fill=vert))
ws_dem.conditional_formatting.add("Z4:Z%d" % F, CellIsRule(operator="equal", formula=['"Partiellement satisfaite"'], fill=orange))
ws_dem.conditional_formatting.add("Z4:Z%d" % F, CellIsRule(operator="equal", formula=['"Annulée"'],
                                  fill=PatternFill("solid", fgColor="E4E7EA")))
ws_dem.conditional_formatting.add("AE4:AE%d" % F,
                                  FormulaRule(formula=['AND($A4<>"",$AE4<>$S4)'], fill=rouge))

EXEMPLES_DEM = [
    (None, "2026-08-25", "DST", "Import", "N'GUESSAN Aya", "2026-08-26", "08:00", "PAA", "Urgente",
     "Import", "Tracteur 6x4", "Oui", "Rac 40 pieds", 5, 3, None, "Oui", 2, None, None, None, None,
     None, None, "Non", None, "Ligne d'exemple, à effacer"),
    (None, "2026-08-25", "Conventionnel", "Export", "TRAORE Salif", "2026-08-27", "06:30", "ATL", "Normale",
     "Export", "Benne", "Sans objet", "Sans objet", 4, 2, None, "Non", 0, None, None, None, None,
     None, None, "Non", None, "Recours refusé, ligne d'exemple"),
    (None, "2026-08-26", "Manutention", "MANU Cacao", "KONE Fatoumata", "2026-08-28", "07:00", "CIT", "Critique",
     "Mise à disposition", "VL", "Sans objet", "Sans objet", 3, 0, None, "En attente", 0, None, None, None,
     None, None, None, "Non", None, "En attente d'arbitrage, ligne d'exemple"),
]
import datetime
for k, ligne in enumerate(EXEMPLES_DEM):
    r = P + k
    for i, v in enumerate(ligne, start=1):
        if v is None:
            continue
        if i in (2, 6):
            v = datetime.datetime.strptime(v, "%Y-%m-%d").date()
        if i == 7:
            v = datetime.datetime.strptime(v, "%H:%M").time()
        ws_dem.cell(row=r, column=i, value=v)

ws_dem.freeze_panes = "C4"
ws_dem.auto_filter.ref = "A3:AA%d" % F
ws_dem.protection.sheet = True
for attr in ("formatCells", "formatColumns", "formatRows", "insertRows",
             "deleteRows", "sort", "autoFilter", "selectLockedCells", "selectUnlockedCells"):
    setattr(ws_dem.protection, attr, False)


# --------------------------------------------------------------------------
# 6. AFFECTATIONS
# --------------------------------------------------------------------------
AFF_COLS = [
    ("N° de demande", 18), ("Service demandeur\n(auto)", 18), ("Date du besoin\n(auto)", 14),
    ("Chrono du véhicule", 16), ("Immatriculation\n(auto)", 18), ("Type de véhicule\n(auto)", 20),
    ("Mode d'affectation", 18), ("Transporteur sous-traitant", 26), ("Nom du chauffeur", 28),
    ("Accès CIT", 13), ("Accès ATL", 13), ("Accès PAA", 13), ("Observation", 38),
]
AFF_CALC = {2, 3, 5, 6}
AFF_FMT = {3: "DD/MM/YYYY"}
AFF_CENTRE = {1, 3, 4, 5, 7, 10, 11, 12}

bandeau(ws_aff, "AFFECTATIONS · une ligne par camion affecté (Service Matériel)", len(AFF_COLS))
ws_aff.cell(row=2, column=1,
            value="Une demande peut porter plusieurs camions : créez autant de lignes que de véhicules affectés, "
                  "avec le même n° de demande. Saisissez le chrono du véhicule, pas l'immatriculation.")
ws_aff.cell(row=2, column=1).font = F_SOUS
entetes(ws_aff, 3, AFF_COLS, calculees=AFF_CALC)
corps(ws_aff, AFF_COLS, calculees=AFF_CALC, fmt=AFF_FMT, centrees=AFF_CENTRE)

for r in range(P, F + 1):
    ws_aff["B%d" % r] = ('=IF($A{r}="","",IFERROR(INDEX(DEMANDES!$C${p}:$C${f},'
                         'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),""))'.format(r=r, p=P, f=F))
    ws_aff["C%d" % r] = ('=IF($A{r}="","",IFERROR(INDEX(DEMANDES!$F${p}:$F${f},'
                         'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),""))'.format(r=r, p=P, f=F))
    ws_aff["E%d" % r] = ('=IF($D{r}="","",IFERROR(INDEX(PARC_CAMIONS!$B${p}:$B${f},'
                         'MATCH($D{r},PARC_CAMIONS!$A${p}:$A${f},0)),"Hors parc"))'.format(r=r, p=P, f=F))
    ws_aff["F%d" % r] = ('=IF($D{r}="","",IFERROR(INDEX(PARC_CAMIONS!$C${p}:$C${f},'
                         'MATCH($D{r},PARC_CAMIONS!$A${p}:$A${f},0)),"Hors parc"))'.format(r=r, p=P, f=F))

dv(ws_aff, 'OFFSET(DEMANDES!$A$4,0,0,MAX(1,COUNTIF(DEMANDES!$A$4:$A$%d,"?*")),1)' % F,
   "A4:A%d" % F, "N° de demande", "Sélectionnez un n° existant dans la feuille DEMANDES.")
dv(ws_aff, 'OFFSET(PARC_CAMIONS!$A$4,0,0,MAX(1,COUNTIF(PARC_CAMIONS!$A$4:$A$%d,"?*")),1)' % F,
   "D4:D%d" % F, "Chrono du véhicule",
   "Ce chrono n'est pas au parc AGL. C'est normal pour un véhicule sous-traité : validez pour continuer.",
   style="warning")
dv(ws_aff, liste_ref("F"), "G4:G%d" % F, "Mode d'affectation", "Valeurs autorisées : Flotte propre ou Sous-traitance.")
dv(ws_aff, liste_ref("I"), "H4:H%d" % F, "Transporteur",
   "Transporteur absent de la liste ? Ajoutez-le dans la feuille REFERENTIELS.", style="warning")
for col in ("J", "K", "L"):
    dv(ws_aff, liste_ref("G"), "{c}4:{c}{f}".format(c=col, f=F), "Accès",
       "Valeurs autorisées : Oui, Non, Accès journalier.")
    rng = "{c}4:{c}{f}".format(c=col, f=F)
    ws_aff.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Non"'], fill=rouge))
    ws_aff.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=orange))
ws_aff.conditional_formatting.add("E4:F%d" % F, CellIsRule(operator="equal", formula=['"Hors parc"'], fill=orange))
ws_aff.conditional_formatting.add("G4:G%d" % F, CellIsRule(operator="equal", formula=['"Sous-traitance"'], fill=orange))

EXEMPLES_AFF = [
    ("DEM-2026-0001", None, None, "CH-0142", None, None, "Flotte propre", None, "KOUAME Yao Bernard",
     "Oui", "Oui", "Accès journalier", "Ligne d'exemple, à effacer"),
    ("DEM-2026-0001", None, None, "ST-A-01", None, None, "Sous-traitance", "Transporteur à renseigner",
     "Chauffeur du sous-traitant", "Oui", "Non", "Accès journalier", "Véhicule hors parc AGL"),
]
for k, ligne in enumerate(EXEMPLES_AFF):
    for i, v in enumerate(ligne, start=1):
        if v is not None:
            ws_aff.cell(row=P + k, column=i, value=v)

ws_aff.freeze_panes = "B4"
ws_aff.auto_filter.ref = "A3:M%d" % F
ws_aff.protection.sheet = True
for attr in ("formatCells", "formatColumns", "formatRows", "insertRows",
             "deleteRows", "sort", "autoFilter", "selectLockedCells", "selectUnlockedCells"):
    setattr(ws_aff.protection, attr, False)


# --------------------------------------------------------------------------
# 7. DASHBOARD
# --------------------------------------------------------------------------
LARGEURS_DSH = {1: 3, 2: 40, 3: 17, 4: 17, 5: 17, 6: 17, 7: 17, 8: 17,
                9: 15, 10: 15, 11: 15, 12: 13, 13: 15, 14: 16}
for col, w in LARGEURS_DSH.items():
    ws_dsh.column_dimensions[get_column_letter(col)].width = w

bandeau(ws_dsh, "DASHBOARD · pilotage des demandes de camions", 14)
ws_dsh.cell(row=2, column=2,
            value="Tout se recalcule à partir des feuilles DEMANDES et SCHEMA. Aucune saisie sur cette feuille.").font = F_SOUS


def bloc(ws, ligne, texte, col_deb=2, col_fin=14):
    ws.merge_cells(start_row=ligne, start_column=col_deb, end_row=ligne, end_column=col_fin)
    c = ws.cell(row=ligne, column=col_deb, value=texte)
    c.font, c.fill, c.alignment = F_BLOC, FILL_BLOC, ALIGN_L
    ws.row_dimensions[ligne].height = 22


def entete_ligne(ws, ligne, libelles, col_deb=2):
    for i, lib in enumerate(libelles):
        c = ws.cell(row=ligne, column=col_deb + i, value=lib)
        c.font, c.fill, c.alignment, c.border = F_ENTETE, FILL_ENT, ALIGN_ENT, BORDURE
    ws.row_dimensions[ligne].height = 42


# --- bloc 1 : synthese globale -------------------------------------------
bloc(ws_dsh, 4, "SYNTHÈSE GLOBALE", 2, 3)
entete_ligne(ws_dsh, 5, ["Indicateur", "Valeur"])
KPI = [
    ("Nombre total de demandes", '=COUNTIF(DEMANDES!$A${p}:$A${f},"?*")', "0"),
    ("dont demandes annulées", '=COUNTIF(DEMANDES!$Z${p}:$Z${f},"Annulée")', "0"),
    ("Nombre total de camions demandés", '=SUM(DEMANDES!$N${p}:$N${f})', "0"),
    ("Nombre total de camions propres affectés", '=SUM(DEMANDES!$O${p}:$O${f})', "0"),
    ("Nombre total de camions sous-traités", '=SUM(DEMANDES!$R${p}:$R${f})', "0"),
    ("Nombre total de camions affectés", '=SUM(DEMANDES!$S${p}:$S${f})', "0"),
    ("Nombre total de camions non satisfaits", '=SUM(DEMANDES!$T${p}:$T${f})', "0"),
    ("Taux de satisfaction flotte propre", '=IF($C$8=0,"",$C$9/$C$8)', "0.0%"),
    ("Taux de recours à la sous-traitance", '=IF($C$8=0,"",$C$10/$C$8)', "0.0%"),
    ("Taux de satisfaction globale", '=IF($C$8=0,"",MIN(1,$C$11/$C$8))', "0.0%"),
]
for k, (lib, formule, nf) in enumerate(KPI):
    r = 6 + k
    c = ws_dsh.cell(row=r, column=2, value=lib)
    c.font, c.border, c.alignment = F_LABEL, BORDURE, ALIGN_L
    c.fill = FILL_CALC
    c = ws_dsh.cell(row=r, column=3, value=formule.format(p=P, f=F))
    c.font, c.border, c.alignment, c.number_format = F_CORPS, BORDURE, ALIGN_C, nf
    c.fill = FILL_VERT if k >= 7 else FILL_CALC
    ws_dsh.row_dimensions[r].height = 18

ws_dsh.cell(row=17, column=2,
            value="Objectif de satisfaction globale DST : 85 %, paramétrable dans la feuille "
                  "REFERENTIELS (colonnes jaunes Service / Objectif).").font = F_SOUS

# --- bloc 2 : par service -------------------------------------------------
bloc(ws_dsh, 19, "ANALYSE PAR SERVICE DEMANDEUR")
entete_ligne(ws_dsh, 20, [
    "Service demandeur", "Nb de demandes", "Camions demandés", "Camions propres affectés",
    "Camions sous-traités", "Total camions affectés", "Camions non satisfaits",
    "Taux satisfaction propre", "Taux de recours sous-traitance", "Taux satisfaction globale",
    "Objectif", "Écart à l'objectif", "Statut objectif"])

L1, L2 = 21, 21 + NB_SERVICES - 1     # 21..32
for r in range(L1, L2 + 1):
    idx = r - L1 + 1
    ws_dsh["B%d" % r] = ('=IF(INDEX(SCHEMA!$F$4:$Q$4,{i})="","",INDEX(SCHEMA!$F$4:$Q$4,{i}))'.format(i=idx))
    ws_dsh["C%d" % r] = ('=IF($B{r}="","",COUNTIFS(DEMANDES!$C${p}:$C${f},$B{r},'
                         'DEMANDES!$A${p}:$A${f},"?*"))'.format(r=r, p=P, f=F))
    for col, src in (("D", "N"), ("E", "O"), ("F", "R"), ("G", "S"), ("H", "T")):
        ws_dsh["%s%d" % (col, r)] = ('=IF($B{r}="","",SUMIF(DEMANDES!$C${p}:$C${f},$B{r},'
                                     'DEMANDES!${s}${p}:${s}${f}))'.format(r=r, p=P, f=F, s=src))
    ws_dsh["I%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",$E{r}/$D{r})'.format(r=r)
    ws_dsh["J%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",$F{r}/$D{r})'.format(r=r)
    ws_dsh["K%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",MIN(1,$G{r}/$D{r}))'.format(r=r)
    ws_dsh["L%d" % r] = ('=IF($B{r}="","",IFERROR(INDEX(REFERENTIELS!$O${p}:$O${q},'
                         'MATCH($B{r},REFERENTIELS!$N${p}:$N${q},0)),""))'.format(r=r, p=P, q=DERNIERE_REF))
    ws_dsh["M%d" % r] = '=IF(OR($K{r}="",$L{r}=""),"",$K{r}-$L{r})'.format(r=r)
    ws_dsh["N%d" % r] = ('=IF(OR($K{r}="",$L{r}=""),"",IF($K{r}>=$L{r},"Atteint","Non atteint"))'.format(r=r))
    for i in range(2, 15):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, FILL_CALC
        c.alignment = ALIGN_L if i == 2 else ALIGN_C
        if i in (3, 4, 5, 6, 7, 8):
            c.number_format = "0"
        elif i in (9, 10, 11, 12, 13):
            c.number_format = "0.0%"

ws_dsh.conditional_formatting.add("N%d:N%d" % (L1, L2),
                                  CellIsRule(operator="equal", formula=['"Atteint"'], fill=vert))
ws_dsh.conditional_formatting.add("N%d:N%d" % (L1, L2),
                                  CellIsRule(operator="equal", formula=['"Non atteint"'], fill=rouge))
ws_dsh.conditional_formatting.add("M%d:M%d" % (L1, L2),
                                  CellIsRule(operator="lessThan", formula=["0"], fill=rouge))

# --- bloc 3 : par sous-service -------------------------------------------
bloc(ws_dsh, 35, "ANALYSE PAR SOUS-SERVICE", 2, 10)
entete_ligne(ws_dsh, 36, ["Service", "Sous-service", "Nb de demandes", "Camions demandés",
                          "Camions propres affectés", "Camions sous-traités",
                          "Taux satisfaction propre", "Taux satisfaction globale"])
L3, L4 = 37, 76        # 40 lignes -> lignes 4..43 du schema
for r in range(L3, L4 + 1):
    src = PREMIERE_LIGNE + (r - L3)
    ws_dsh["B%d" % r] = '=IF(SCHEMA!$A{s}="","",SCHEMA!$A{s})'.format(s=src)
    ws_dsh["C%d" % r] = '=IF(SCHEMA!$B{s}="","",SCHEMA!$B{s})'.format(s=src)
    ws_dsh["D%d" % r] = ('=IF($C{r}="","",COUNTIFS(DEMANDES!$C${p}:$C${f},$B{r},'
                         'DEMANDES!$D${p}:$D${f},$C{r},DEMANDES!$A${p}:$A${f},"?*"))'.format(r=r, p=P, f=F))
    for col, s in (("E", "N"), ("F", "O"), ("G", "R")):
        ws_dsh["%s%d" % (col, r)] = ('=IF($C{r}="","",SUMIFS(DEMANDES!${s}${p}:${s}${f},'
                                     'DEMANDES!$C${p}:$C${f},$B{r},DEMANDES!$D${p}:$D${f},$C{r}))'
                                     .format(r=r, p=P, f=F, s=s))
    ws_dsh["H%d" % r] = '=IF(OR($C{r}="",$E{r}=0),"",$F{r}/$E{r})'.format(r=r)
    ws_dsh["I%d" % r] = '=IF(OR($C{r}="",$E{r}=0),"",MIN(1,($F{r}+$G{r})/$E{r}))'.format(r=r)
    for i in range(2, 10):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, FILL_CALC
        c.alignment = ALIGN_L if i in (2, 3) else ALIGN_C
        if i in (4, 5, 6, 7):
            c.number_format = "0"
        elif i in (8, 9):
            c.number_format = "0.0%"

# --- graphiques -----------------------------------------------------------
bloc(ws_dsh, 79, "COMPARAISON DEMANDES / AFFECTATIONS PAR SERVICE", 2, 14)
NB_GRAPH = 8
g1 = BarChart()
g1.type, g1.style, g1.grouping = "col", 10, "clustered"
g1.title = "Camions demandés, affectés en propre et sous-traités"
g1.y_axis.title = "Nombre de camions"
g1.height, g1.width = 9.5, 19
g1.add_data(Reference(ws_dsh, min_col=4, max_col=6, min_row=20, max_row=20 + NB_GRAPH), titles_from_data=True)
g1.set_categories(Reference(ws_dsh, min_col=2, min_row=21, max_row=20 + NB_GRAPH))
ws_dsh.add_chart(g1, "B81")

g2 = BarChart()
g2.type, g2.style, g2.grouping = "col", 10, "clustered"
g2.title = "Taux de satisfaction globale et objectif par service"
g2.y_axis.title = "Taux"
g2.height, g2.width = 9.5, 19
g2.add_data(Reference(ws_dsh, min_col=11, max_col=12, min_row=20, max_row=20 + NB_GRAPH), titles_from_data=True)
g2.set_categories(Reference(ws_dsh, min_col=2, min_row=21, max_row=20 + NB_GRAPH))
ws_dsh.add_chart(g2, "J81")

ws_dsh.sheet_view.showGridLines = False
ws_dsh.freeze_panes = "B6"

wb.properties.title = "AGL - Gestion des demandes de camions"
wb.properties.creator = "Service Materiel AGL"

RACINE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CHEMIN_OUTIL = os.path.join(RACINE, os.environ.get("AGL_SORTIE",
                                                    "AGL_Gestion_Demandes_Camions.xlsx"))
wb.save(CHEMIN_OUTIL)
print("Classeur outil ecrit :", CHEMIN_OUTIL)


# ==========================================================================
#  CLASSEUR GUIDE UTILISATEUR (fichier separe)
# ==========================================================================
gd = Workbook()

F_G_TITRE = Font(name=POLICE, size=15, bold=True, color=BLANC)
F_G_H1    = Font(name=POLICE, size=12, bold=True, color=BLANC)
F_G_H2    = Font(name=POLICE, size=11, bold=True, color=BLEU_AGL)
F_G_P     = Font(name=POLICE, size=10, color="1A1A1A")
F_G_LI    = Font(name=POLICE, size=10, color="1A1A1A")
F_G_CODE  = Font(name=POLICE, size=10, bold=True, color=BLEU_CLAIR)


def page(nom, titre, contenu):
    ws = gd.create_sheet(nom)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 118
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:B1")
    c = ws.cell(row=1, column=1, value=titre)
    c.font, c.fill, c.alignment = F_G_TITRE, FILL_TITRE, Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 34
    r = 3
    for genre, texte in contenu:
        if genre == "h1":
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            c = ws.cell(row=r, column=1, value=texte)
            c.font, c.fill = F_G_H1, FILL_BLOC
            c.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[r].height = 24
            r += 2
        elif genre == "h2":
            c = ws.cell(row=r, column=2, value=texte)
            c.font, c.alignment = F_G_H2, Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[r].height = 20
            r += 1
        elif genre == "code":
            c = ws.cell(row=r, column=2, value=texte)
            c.font, c.fill = F_G_CODE, FILL_CALC
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c.border = BORDURE
            ws.row_dimensions[r].height = 18
            r += 1
        elif genre == "vide":
            r += 1
        else:
            prefixe = "•  " if genre == "li" else ""
            c = ws.cell(row=r, column=2, value=prefixe + texte)
            c.font = F_G_LI if genre == "li" else F_G_P
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            lignes = max(1, (len(texte) // 108) + 1)
            ws.row_dimensions[r].height = 15 * lignes
            r += 1
    return ws


gd.remove(gd.active)

page("À LIRE D'ABORD", "GUIDE UTILISATEUR · outil de gestion des demandes de camions", [
    ("p", "Ce classeur accompagne le fichier AGL_Gestion_Demandes_Camions.xlsx. Gardez les deux dans le même dossier, "
          "mais ne les fusionnez pas : l'outil doit rester une base de données propre pour pouvoir être basculé vers "
          "SharePoint plus tard."),
    ("vide", ""),
    ("h1", "CE QUE FAIT L'OUTIL"),
    ("p", "Un service qui a besoin d'un ou plusieurs camions crée une ligne dans la feuille DEMANDES. Le Service "
          "Matériel la traite, affecte ce qu'il peut sur la flotte propre, puis fait valider ou refuser un recours à "
          "la sous-traitance pour le reliquat. Chaque camion réellement affecté est ensuite détaillé dans la feuille "
          "AFFECTATIONS, une ligne par véhicule. Les taux de satisfaction et le statut de la demande se calculent tout "
          "seuls, et le DASHBOARD agrège l'ensemble."),
    ("vide", ""),
    ("h1", "LES SEPT FEUILLES"),
    ("li", "DEMANDES : la base de saisie des services demandeurs. Une ligne par demande, quel que soit le nombre de camions."),
    ("li", "AFFECTATIONS : le détail du Service Matériel. Une ligne par camion affecté, donc plusieurs lignes et plusieurs chauffeurs possibles pour une même demande."),
    ("li", "PARC_CAMIONS : la liste des véhicules AGL, identifiés par leur chrono."),
    ("li", "CHAUFFEURS : facultative pour le moment. Elle peut rester vide sans rien casser."),
    ("li", "SCHEMA : l'organigramme services / sous-services. C'est lui qui pilote les listes déroulantes en cascade."),
    ("li", "REFERENTIELS : toutes les autres listes déroulantes, plus les objectifs de satisfaction par service."),
    ("li", "DASHBOARD : les indicateurs et les graphiques. Aucune saisie."),
    ("vide", ""),
    ("h1", "LE CODE COULEUR"),
    ("li", "Fond blanc : vous saisissez."),
    ("li", "Fond gris clair : la cellule est calculée. N'écrivez rien dedans, vous détruiriez la formule."),
    ("li", "Fond jaune : paramètre à régler une fois, comme l'objectif de satisfaction."),
    ("li", "Fond orange ou rouge : une alerte. Un accès manquant, un camion non satisfait, un objectif raté."),
    ("vide", ""),
    ("h1", "PROTECTION DES FEUILLES"),
    ("p", "DEMANDES et AFFECTATIONS sont protégées sans mot de passe : les colonnes calculées sont verrouillées, tout "
          "le reste s'édite normalement. Vous pouvez trier, filtrer, insérer et supprimer des lignes. Si vous avez "
          "besoin de toucher à une colonne calculée, passez par Révision puis Ôter la protection de la feuille, et "
          "remettez la protection ensuite."),
])

page("PAS À PAS", "COMMENT SAISIR UNE DEMANDE", [
    ("h1", "CÔTÉ SERVICE DEMANDEUR"),
    ("p", "Ouvrez la feuille DEMANDES et placez-vous sur la première ligne vide."),
    ("li", "Saisissez la date de la demande en colonne B. Le numéro de demande apparaît tout seul en colonne A, au format DEM-2026-0001."),
    ("li", "Choisissez votre service en colonne C. La liste vient du schéma d'organisation."),
    ("li", "Choisissez votre sous-service en colonne D. La liste s'adapte au service que vous venez de sélectionner : DST propose Import et Export, Conventionnel propose Import, Export et TOP, Manutention propose MANU Sucre et MANU Cacao."),
    ("li", "Renseignez le demandeur, la date et l'heure du besoin, la destination, la priorité et le type de besoin."),
    ("li", "Choisissez le type de véhicule en colonne K."),
    ("li", "Colonne L, la question de l'attelage. Si vous avez choisi un tracteur, la liste propose Oui ou Non. Sinon elle propose Sans objet, et c'est normal."),
    ("li", "Colonne M, le type de rac. Elle ne propose une vraie liste que si vous avez répondu Oui à l'attelage."),
    ("li", "Colonne N, le nombre de camions demandés. C'est tout ce que vous avez à remplir. Le reste appartient au Service Matériel."),
    ("vide", ""),
    ("h1", "CÔTÉ SERVICE MATÉRIEL"),
    ("li", "Colonne O, le nombre de camions que vous couvrez sur la flotte propre."),
    ("li", "Colonne P, l'outil vous répond tout seul : recours à la sous-traitance nécessaire, oui ou non. La case passe en orange quand la flotte propre ne suffit pas."),
    ("li", "Colonne Q, vous tranchez : Oui, Non, En attente ou Sans objet."),
    ("li", "Colonne R, le nombre de camions sous-traités. Tant que la colonne Q n'est pas à Oui, la saisie est bloquée avec un message explicite. Si le recours est refusé, laissez zéro : la demande se clôt en l'état et les taux se calculent sur la seule flotte propre."),
    ("li", "Colonnes S à X, tout est automatique."),
    ("li", "Colonne Y, une annulation éventuelle. Elle prend le pas sur tout le reste."),
    ("li", "Colonne AA, vos commentaires."),
    ("vide", ""),
    ("h1", "DÉTAILLER LES AFFECTATIONS"),
    ("p", "Dans la feuille AFFECTATIONS, créez une ligne par camion affecté. Trois camions sur une demande, trois lignes portant le même numéro de demande."),
    ("li", "Colonne A, le numéro de demande, choisi dans la liste."),
    ("li", "Colonne D, le chrono du véhicule. L'immatriculation et le type remontent seuls du parc. Un chrono absent du parc affiche Hors parc en orange, ce qui est le cas normal d'un véhicule sous-traité."),
    ("li", "Colonne G, flotte propre ou sous-traitance. Colonne H, le transporteur si c'est de la sous-traitance."),
    ("li", "Colonne I, le nom du chauffeur, en saisie libre. Rien n'est contrôlé ici pour le moment."),
    ("li", "Colonnes J, K et L, les accès CIT, ATL et PAA. Trois valeurs possibles : Oui, Non, Accès journalier. Un Non passe en rouge, un accès journalier en orange."),
    ("vide", ""),
    ("h1", "LE CONTRÔLE DE COHÉRENCE"),
    ("p", "Tout à droite de la feuille DEMANDES, une colonne grisée compte les lignes d'affectation réellement saisies "
          "pour chaque demande. Elle passe en rouge quand ce compte ne correspond pas au total de camions affectés "
          "déclaré. C'est le garde-fou contre les affectations oubliées."),
])

page("LISTES ET RÉFÉRENTIELS", "FAIRE ÉVOLUER LES LISTES", [
    ("h1", "AJOUTER UN SERVICE OU UN SOUS-SERVICE"),
    ("p", "Tout se passe dans la feuille SCHEMA, colonnes A et B. Une ligne par couple service / sous-service. Ajoutez "
          "votre ligne à la suite des autres, sans laisser de trou, et les listes déroulantes de la feuille DEMANDES "
          "se mettent à jour immédiatement. Les colonnes C et D de cette feuille se remplissent seules, ainsi que "
          "toute la zone grisée à partir de la colonne F : ne touchez ni à l'une ni à l'autre."),
    ("p", "Un service sans sous-service, comme Mission ou Oil & Gaz, prend la valeur Général en colonne B. Renommez-la "
          "si vous préférez autre chose."),
    ("p", "L'outil gère jusqu'à douze services et vingt sous-services par service. Au-delà, il faut étendre la zone technique."),
    ("vide", ""),
    ("h1", "AJOUTER UN TYPE DE VÉHICULE"),
    ("p", "Feuille REFERENTIELS, colonne A. Écrivez le libellé à la suite, puis renseignez OUI ou NON en colonne B "
          "selon que ce type peut être attelé à une rac. C'est cette colonne B qui déclenche la question de "
          "l'attelage dans la feuille DEMANDES : un type marqué NON n'ouvrira jamais la liste des racs."),
    ("vide", ""),
    ("h1", "LES AUTRES LISTES"),
    ("p", "Toujours dans REFERENTIELS, chaque colonne alimente une liste déroulante et s'étend dès que vous ajoutez "
          "une ligne. Types de rac, priorités, types de besoin, modes d'affectation, statuts d'accès, statuts de "
          "véhicule, transporteurs sous-traitants, destinations. La seule règle est de ne pas laisser de ligne vide "
          "au milieu d'une liste, sinon elle s'arrête là."),
    ("p", "Les statuts d'accès sont volontairement limités à trois valeurs : Oui, Non, Accès journalier. Aucune date "
          "de validité n'est gérée, ni pour les camions ni pour les chauffeurs."),
    ("vide", ""),
    ("h1", "LES OBJECTIFS DE SATISFACTION"),
    ("p", "Colonnes N et O de la feuille REFERENTIELS, sur fond jaune. Une ligne par service, avec le taux visé. La "
          "DST y figure déjà à 85 %. Le DASHBOARD reprend ces valeurs, calcule l'écart et affiche Atteint ou Non "
          "atteint. Un service sans objectif renseigné n'est simplement pas noté."),
    ("vide", ""),
    ("h1", "LA COLONNE STATUT DU VÉHICULE"),
    ("p", "Elle est facultative et vit uniquement dans PARC_CAMIONS. Elle sert à savoir si un camion est disponible, "
          "en mission, en panne, en maintenance ou immobilisé, pour éviter d'affecter un véhicule qui n'est pas là. "
          "Elle n'entre dans aucun calcul. Si vous n'en voulez pas, laissez-la vide ou supprimez la colonne."),
])

page("RÈGLES DE CALCUL", "CE QUE L'OUTIL CALCULE, ET COMMENT", [
    ("h1", "LES SIX FORMULES DE SATISFACTION"),
    ("code", "Total camions affectés  =  camions propres affectés + camions sous-traités"),
    ("code", "Camions non satisfaits  =  camions demandés − total camions affectés   (jamais négatif)"),
    ("code", "Satisfaction flotte propre  =  camions propres affectés ÷ camions demandés"),
    ("code", "Satisfaction sous-traitance  =  camions sous-traités ÷ camions demandés"),
    ("code", "Satisfaction globale  =  MIN(100 % ; (propres + sous-traités) ÷ camions demandés)"),
    ("code", "Taux de recours sous-traitance  =  camions sous-traités ÷ camions demandés"),
    ("vide", ""),
    ("p", "Seule la satisfaction globale est plafonnée à 100 %, conformément à la règle retenue. Les autres taux "
          "restent bruts, ce qui permet de voir une sur-affectation si elle se produit."),
    ("p", "Satisfaction sous-traitance et taux de recours partagent la même formule, puisque tous deux rapportent les "
          "camions sous-traités au nombre demandé. Les deux colonnes sont conservées parce qu'elles ne se lisent pas "
          "de la même façon : l'une mesure ce que la sous-traitance a permis de sauver, l'autre mesure la dépendance "
          "du service à cette sous-traitance."),
    ("p", "Une demande sans nombre de camions renseigné ne calcule rien et reste neutre dans le dashboard. Aucune "
          "division par zéro ne peut se produire."),
    ("vide", ""),
    ("h1", "LE STATUT AUTOMATIQUE"),
    ("li", "Annulée : la colonne Y est à Oui. Ce cas passe avant tous les autres."),
    ("li", "Nouvelle : rien n'a encore été saisi côté Service Matériel."),
    ("li", "En traitement : le dossier est ouvert mais aucun camion n'est encore affecté, ou le recours est en attente d'arbitrage."),
    ("li", "Affectée : des camions sont affectés et l'arbitrage sur la sous-traitance n'est pas encore rendu."),
    ("li", "Partiellement satisfaite : des camions sont affectés, le dossier est clos, mais le compte n'y est pas."),
    ("li", "Satisfaite : le total affecté couvre au moins le nombre demandé."),
    ("vide", ""),
    ("h1", "LE CIRCUIT DU RECOURS À LA SOUS-TRAITANCE"),
    ("p", "Quand la flotte propre ne couvre pas la demande, la colonne P bascule sur Oui et se colore. Le Service "
          "Matériel répond en colonne Q. Tant que la réponse n'est pas Oui, la colonne R refuse toute valeur "
          "supérieure à zéro et affiche un message d'explication. Un refus arrête le circuit : la demande garde le "
          "taux de satisfaction obtenu avec la seule flotte propre, et son statut devient Partiellement satisfaite "
          "sans autre intervention."),
])

page("VERS SHAREPOINT", "PRÉPARER LA BASCULE SHAREPOINT, POWER AUTOMATE ET POWER BI", [
    ("h1", "POURQUOI CE FICHIER EST IMPORTABLE"),
    ("li", "Chaque feuille de données a un en-tête unique sur une seule ligne, sans cellule fusionnée."),
    ("li", "Une donnée par colonne, un type par colonne, aucune ligne de sous-total au milieu des données."),
    ("li", "La clé qui relie DEMANDES et AFFECTATIONS est le numéro de demande, explicite et stable."),
    ("li", "Les listes déroulantes correspondent une à une à de futures colonnes de choix SharePoint."),
    ("li", "Le schéma d'organisation et les référentiels sont isolés dans leurs propres feuilles, donc convertibles en listes SharePoint indépendantes."),
    ("vide", ""),
    ("h1", "LA CIBLE"),
    ("p", "Six listes SharePoint : Demandes, Affectations, Parc camions, Chauffeurs, Schéma d'organisation, "
          "Référentiels. La liste Affectations porte une colonne de recherche vers Demandes, ce qui remplace la "
          "formule de rapprochement actuelle."),
    ("p", "Power Automate prend en charge ce qui est aujourd'hui manuel : notification au Service Matériel à la "
          "création d'une demande, demande d'approbation du recours à la sous-traitance envoyée au bon responsable, "
          "relance quand une demande reste en attente, alerte au demandeur au changement de statut."),
    ("p", "Power BI remplace la feuille DASHBOARD et ajoute ce qu'Excel fait mal : l'historique, les tendances "
          "mensuelles, le filtrage croisé par service, période et transporteur."),
    ("vide", ""),
    ("h1", "CE QUI DEVRA CHANGER À LA MIGRATION"),
    ("li", "Les colonnes calculées deviennent des colonnes calculées SharePoint ou des champs Power Automate. Les formules Excel ne se transposent pas telles quelles."),
    ("li", "Le numéro de demande sera généré par SharePoint, pas par une formule de position de ligne."),
    ("li", "Les listes en cascade se refont côté Power Apps, avec un filtre sur la liste Schéma d'organisation. La zone technique de la feuille SCHEMA n'a plus lieu d'être."),
    ("li", "La validation du recours à la sous-traitance devient un vrai flux d'approbation, avec traçabilité de l'approbateur et horodatage."),
    ("vide", ""),
    ("h1", "LIMITES DE LA VERSION EXCEL"),
    ("li", "Cinq cents lignes de demandes et cinq cents lignes d'affectations sont préformatées. Au-delà, il faut recopier les formules vers le bas."),
    ("li", "Pas de gestion des accès simultanés : deux personnes ne peuvent pas saisir en même temps sans passer par Excel Online ou SharePoint."),
    ("li", "Pas d'historique des modifications, pas de trace de qui a validé quoi."),
    ("li", "Le nom du chauffeur est en saisie libre et les accès de la feuille AFFECTATIONS ne sont pas rapprochés du référentiel. C'est un choix assumé tant que la partie chauffeurs reste facultative."),
])

CHEMIN_GUIDE = os.path.join(RACINE, "AGL_Guide_Utilisateur.xlsx")
gd.save(CHEMIN_GUIDE)
print("Classeur guide ecrit :", CHEMIN_GUIDE)
