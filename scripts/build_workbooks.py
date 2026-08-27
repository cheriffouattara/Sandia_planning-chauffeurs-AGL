# -*- coding: utf-8 -*-
"""
Generateur des classeurs AGL - Gestion des demandes de camions.

Produit deux fichiers :
  - AGL_Gestion_Demandes_Camions.xlsx      (outil operationnel)
  - AGL_Guide_Utilisateur.xlsx             (guide utilisateur, classeur separe)

Pour faire evoluer la structure, modifier ce script puis relancer
    python3 scripts/build_workbooks.py
"""

import os
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Charte graphique AGL et couleurs de zones
# --------------------------------------------------------------------------
BLEU_AGL   = "003057"   # bleu marine dominant
BLEU_CLAIR = "1B5E8C"
VERT_AGL   = "78BE20"
VERT_FONCE = "4A7C1F"
GRIS_ARDO  = "5A6B7B"
GRIS_TECH_ENT = "7A8896"

DEM_SAISIE = "E8F1F8"   # zone demandeur, cellule a remplir
DEM_CALC   = "D3E4EF"   # zone demandeur, cellule calculee
SM_SAISIE  = "EDF7E0"   # zone service materiel, cellule a remplir
SM_CALC    = "DCEDC6"   # zone service materiel, cellule calculee
RES_CALC   = "EEF2F6"   # zone resultats
TECH_CALC  = "DCE3EA"   # zone technique
JAUNE_PARAM = "FFF6CC"
BLANC = "FFFFFF"
VERT_PALE = "EAF6D9"
ROUGE_PALE = "FBE3E3"
ORANGE_PALE = "FDF0DA"
GRIS_BORD = "B8C4CF"

POLICE = "Arial"

F_TITRE  = Font(name=POLICE, size=14, bold=True, color=BLANC)
F_SOUS   = Font(name=POLICE, size=9, italic=True, color="44586B")
F_ENTETE = Font(name=POLICE, size=9, bold=True, color=BLANC)
F_BANDE  = Font(name=POLICE, size=10, bold=True, color=BLANC)
F_BLOC   = Font(name=POLICE, size=11, bold=True, color=BLANC)
F_CORPS  = Font(name=POLICE, size=10, color="1A1A1A")
F_TECH   = Font(name=POLICE, size=8, color="7A8896")
F_LABEL  = Font(name=POLICE, size=10, bold=True, color="1A1A1A")

FILL_TITRE = PatternFill("solid", fgColor=BLEU_AGL)
FILL_BLOC  = PatternFill("solid", fgColor=BLEU_CLAIR)
FILL_PARAM = PatternFill("solid", fgColor=JAUNE_PARAM)
FILL_BLANC = PatternFill("solid", fgColor=BLANC)
FILL_VERTP = PatternFill("solid", fgColor=VERT_PALE)
ROUGE  = PatternFill("solid", fgColor=ROUGE_PALE)
ORANGE = PatternFill("solid", fgColor=ORANGE_PALE)
VERT   = PatternFill("solid", fgColor=VERT_PALE)

_b = Side(style="thin", color=GRIS_BORD)
BORDURE = Border(left=_b, right=_b, top=_b, bottom=_b)
ALIGN_ENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_L = Alignment(horizontal="left", vertical="center")

LIBRE = Protection(locked=False)
VERROU = Protection(locked=True)

LIGNE_BANDE    = 3
LIGNE_ENTETE   = 4
PREMIERE_LIGNE = 5
NB_LIGNES      = int(os.environ.get("AGL_NB_LIGNES", "500"))
DERNIERE_LIGNE = PREMIERE_LIGNE + NB_LIGNES - 1
NB_REF         = 100
DERNIERE_REF   = PREMIERE_LIGNE + NB_REF - 1
P, F, R = PREMIERE_LIGNE, DERNIERE_LIGNE, DERNIERE_REF


# --------------------------------------------------------------------------
# Aides de mise en forme
# --------------------------------------------------------------------------
def bandeau(ws, titre, derniere_col, legende):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=derniere_col)
    c = ws.cell(row=1, column=1, value=titre)
    c.font, c.fill, c.alignment = F_TITRE, FILL_TITRE, ALIGN_L
    ws.row_dimensions[1].height = 28
    c = ws.cell(row=2, column=1, value=legende)
    c.font, c.alignment = F_SOUS, ALIGN_L
    ws.row_dimensions[2].height = 16


def bande_zone(ws, debut, fin, texte, couleur):
    if fin > debut:
        ws.merge_cells(start_row=LIGNE_BANDE, start_column=debut, end_row=LIGNE_BANDE, end_column=fin)
    c = ws.cell(row=LIGNE_BANDE, column=debut, value=texte)
    c.font, c.fill, c.alignment = F_BANDE, PatternFill("solid", fgColor=couleur), ALIGN_C
    for i in range(debut, fin + 1):
        ws.cell(row=LIGNE_BANDE, column=i).border = BORDURE
    ws.row_dimensions[LIGNE_BANDE].height = 20


def entetes(ws, colonnes, couleurs_entete):
    for i, (libelle, largeur) in enumerate(colonnes, start=1):
        c = ws.cell(row=LIGNE_ENTETE, column=i, value=libelle)
        c.fill = PatternFill("solid", fgColor=couleurs_entete(i))
        c.font, c.alignment, c.border = F_ENTETE, ALIGN_ENT, BORDURE
        ws.column_dimensions[get_column_letter(i)].width = largeur
    ws.row_dimensions[LIGNE_ENTETE].height = 50


def corps(ws, nb_col, style_col, fmt=None, centrees=(), derniere=None):
    """style_col(i) -> (couleur_fond, calculee)"""
    fmt = fmt or {}
    derniere = derniere or DERNIERE_LIGNE
    for r in range(PREMIERE_LIGNE, derniere + 1):
        for i in range(1, nb_col + 1):
            fond, calc = style_col(i)
            c = ws.cell(row=r, column=i)
            c.border = BORDURE
            c.fill = PatternFill("solid", fgColor=fond)
            c.font = F_TECH if calc == "tech" else F_CORPS
            c.protection = VERROU if calc else LIBRE
            c.alignment = ALIGN_C if i in centrees else ALIGN_L
            if i in fmt:
                c.number_format = fmt[i]
        ws.row_dimensions[r].height = 16


def dv_liste(ws, formule, plage, titre, message, style="stop"):
    v = DataValidation(type="list", formula1=formule, allow_blank=True,
                       showDropDown=False, errorStyle=style)
    v.errorTitle, v.error, v.showErrorMessage = titre, message, True
    ws.add_data_validation(v)
    v.add(plage)


def dv_perso(ws, formule, plage, titre, message, style="stop"):
    v = DataValidation(type="custom", formula1=formule, allow_blank=True, errorStyle=style)
    v.errorTitle, v.error, v.showErrorMessage = titre, message, True
    ws.add_data_validation(v)
    v.add(plage)


def liste_ref(colonne):
    return ('OFFSET(REFERENTIELS!${c}${d},0,0,MAX(1,COUNTIF(REFERENTIELS!${c}${d}:${c}${f},"?*")),1)'
            .format(c=colonne, d=P, f=R))


def liste_auto(feuille, colonne):
    return ('OFFSET({s}!${c}${d},0,0,MAX(1,COUNTIF({s}!${c}${d}:${c}${f},"?*")),1)'
            .format(s=feuille, c=colonne, d=P, f=F))


def protege(ws):
    ws.protection.sheet = True
    for attr in ("formatCells", "formatColumns", "formatRows", "insertRows",
                 "deleteRows", "sort", "autoFilter", "selectLockedCells", "selectUnlockedCells"):
        setattr(ws.protection, attr, False)


wb = Workbook()
ws_dem = wb.active
ws_dem.title = "DEMANDES"
ws_aff = wb.create_sheet("AFFECTATIONS")
ws_par = wb.create_sheet("PARC_CAMIONS")
ws_chf = wb.create_sheet("CHAUFFEURS")
ws_sch = wb.create_sheet("SCHEMA")
ws_ref = wb.create_sheet("REFERENTIELS")
ws_dsh = wb.create_sheet("DASHBOARD")


# ==========================================================================
# 1. REFERENTIELS
# ==========================================================================
REF_COLS = [
    ("Type de véhicule", 22), ("Tracteur ?\n(OUI / NON)", 12), ("Type de rac", 18),
    ("Priorité", 14), ("Type de besoin", 20), ("Mode d'affectation", 18),
    ("Statut d'accès", 15), ("Statut du véhicule", 18), ("Affectable ?\n(OUI / NON)", 13),
    ("Transporteur sous-traitant", 26), ("Destination", 20),
    ("Validation du recours", 19), ("Statut de la demande\n(référence)", 20),
    ("", 3), ("Service", 20), ("Objectif de satisfaction globale", 24),
]
bandeau(ws_ref, "RÉFÉRENTIELS · listes déroulantes de l'outil", len(REF_COLS),
        "Chaque colonne alimente une liste déroulante et s'étend dès que vous ajoutez une ligne. "
        "Ne laissez pas de ligne vide au milieu d'une liste.")
bande_zone(ws_ref, 1, 13, "LISTES DÉROULANTES · modifiables librement", BLEU_AGL)
bande_zone(ws_ref, 14, 16, "OBJECTIFS", VERT_FONCE)
entetes(ws_ref, REF_COLS, lambda i: VERT_FONCE if i >= 14 else BLEU_AGL)
for r in range(P, R + 1):
    for i in range(1, len(REF_COLS) + 1):
        c = ws_ref.cell(row=r, column=i)
        c.border, c.font, c.alignment, c.protection = BORDURE, F_CORPS, ALIGN_L, LIBRE
        c.fill = FILL_PARAM if i in (15, 16) else FILL_BLANC
        if i == 16:
            c.number_format, c.alignment = "0.0%", ALIGN_C
        if i in (2, 9):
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
    9:  ["OUI", "NON", "NON", "NON", "NON"],
    10: ["Transporteur A (à renommer)"],
    11: ["CIT", "ATL", "PAA", "Vridi", "Yopougon", "Abidjan (autre)", "Intérieur du pays"],
    12: ["Oui", "Non", "En attente", "Sans objet"],
    13: ["Nouvelle", "En traitement", "Affectée", "Partiellement satisfaite", "Satisfaite", "Annulée"],
    15: ["DST"],
}
for col, valeurs in DONNEES_REF.items():
    for k, v in enumerate(valeurs):
        ws_ref.cell(row=P + k, column=col, value=v)
ws_ref.cell(row=P, column=16, value=0.85)

for txt, dy in (
    ("Colonne « Tracteur ? » : OUI uniquement pour les types attelables à une rac. C'est elle qui déclenche "
     "la question de l'attelage dans la feuille DEMANDES.", 2),
    ("Colonne « Affectable ? » : NON interdit l'affectation d'un véhicule portant ce statut. Le véhicule "
     "disparaît alors de la liste des chronos proposés dans AFFECTATIONS.", 3),
    ("Colonnes jaunes : objectif de satisfaction globale par service, suivi dans le DASHBOARD. "
     "L'objectif DST à 85 % est celui fixé par la direction.", 4)):
    ws_ref.cell(row=R + dy, column=1, value=txt).font = F_SOUS
ws_ref.freeze_panes = "A5"


# ==========================================================================
# 2. SCHEMA
# ==========================================================================
SCH_COLS = [("Service demandeur", 24), ("Sous-service", 24),
            ("Clé technique (auto)", 18), ("N° service (auto)", 15)]
bandeau(ws_sch, "SCHÉMA D'ORGANISATION · services et sous-services", 30,
        "Modifiez les colonnes A et B. Une ligne ajoutée ici met à jour immédiatement les listes "
        "déroulantes de la feuille DEMANDES. Ne touchez pas aux colonnes C, D ni à la zone à partir de F.")
bande_zone(ws_sch, 1, 2, "ORGANIGRAMME · à modifier", BLEU_AGL)
bande_zone(ws_sch, 3, 4, "AUTO", GRIS_ARDO)
bande_zone(ws_sch, 6, 30, "ZONE TECHNIQUE · générée automatiquement · ne rien saisir", GRIS_TECH_ENT)
entetes(ws_sch, SCH_COLS, lambda i: GRIS_ARDO if i in (3, 4) else BLEU_AGL)
for r in range(P, R + 1):
    for i in (1, 2, 3, 4):
        c = ws_sch.cell(row=r, column=i)
        c.border, c.font, c.alignment = BORDURE, F_CORPS, ALIGN_L
        if i in (3, 4):
            c.fill, c.font, c.protection = PatternFill("solid", fgColor=TECH_CALC), F_TECH, VERROU
        else:
            c.fill, c.protection = FILL_BLANC, LIBRE

ORGANIGRAMME = [
    ("DST", "Import"), ("DST", "Export"),
    ("Conventionnel", "Import"), ("Conventionnel", "Export"), ("Conventionnel", "TOP"),
    ("Manutention", "MANU Sucre"), ("Manutention", "MANU Cacao"),
    ("Mission", "Général"), ("Oil & Gaz", "Général"),
]
for k, (svc, sous) in enumerate(ORGANIGRAMME):
    ws_sch.cell(row=P + k, column=1, value=svc)
    ws_sch.cell(row=P + k, column=2, value=sous)
for r in range(P, R + 1):
    ws_sch.cell(row=r, column=3,
                value='=IF($A{r}="","",$A{r}&"#"&COUNTIF($A${p}:$A{r},$A{r}))'.format(r=r, p=P))
    ws_sch.cell(row=r, column=4,
                value='=IF($A{r}="","",IF(COUNTIF($A${p}:$A{r},$A{r})=1,MAX($D${e}:D{pr})+1,""))'
                .format(r=r, p=P, e=LIGNE_ENTETE, pr=r - 1))

NB_SERVICES, NB_SOUS, COL_S0 = 12, 20, 6
for j in range(NB_SERVICES):
    col = get_column_letter(COL_S0 + j)
    ws_sch.cell(row=4, column=COL_S0 + j, value=j + 1)
    ws_sch.cell(row=5, column=COL_S0 + j,
                value='=IFERROR(INDEX($A${p}:$A${f},MATCH({c}$4,$D${p}:$D${f},0)),"")'.format(p=P, f=R, c=col))
    ws_sch.cell(row=6, column=COL_S0 + j,
                value='=IF({c}$5="",1,MAX(1,COUNTIF($A${p}:$A${f},{c}$5)))'.format(c=col, p=P, f=R))
    for k in range(NB_SOUS):
        ws_sch.cell(row=7 + k, column=COL_S0 + j,
                    value='=IFERROR(INDEX($B${p}:$B${f},MATCH({c}$5&"#"&ROW()-6,$C${p}:$C${f},0)),"")'
                    .format(p=P, f=R, c=col))


def matrice(col0, entetes_m, colonnes_valeurs, compteurs):
    """Ecrit une matrice technique : ligne 5 entetes, ligne 6 comptes, lignes 7+ valeurs."""
    for j, tete in enumerate(entetes_m):
        ws_sch.cell(row=5, column=col0 + j, value=tete)
        ws_sch.cell(row=6, column=col0 + j, value=compteurs[j])
        for k, v in enumerate(colonnes_valeurs[j]):
            ws_sch.cell(row=7 + k, column=col0 + j, value=v)


COL_AT, COL_RC, COL_VD, COL_RE = 19, 22, 26, 29
matrice(COL_AT, ["OUI", "NON"], [["Oui", "Non"], ["Sans objet"]], [2, 1])
matrice(COL_RC, ["Oui", "Non", "Sans objet"],
        [['=IFERROR(INDEX(REFERENTIELS!$C${p}:$C${f},ROW()-6),"")'.format(p=P, f=R)] * NB_SOUS,
         ["Sans objet"], ["Sans objet"]],
        ['=MAX(1,COUNTIF(REFERENTIELS!$C${p}:$C${f},"?*"))'.format(p=P, f=R), 1, 1])
matrice(COL_VD, ["OUI", "NON"], [["Oui", "Non"], ["Non"]], [2, 1])
matrice(COL_RE, ["OK", "BLOQUE"],
        [['=IFERROR(INDEX(REFERENTIELS!$L${p}:$L${f},ROW()-6),"")'.format(p=P, f=R)] * NB_SOUS,
         ["Demande non validée"]],
        ['=MAX(1,COUNTIF(REFERENTIELS!$L${p}:$L${f},"?*"))'.format(p=P, f=R), 1])

for col in range(COL_S0, COL_RE + 2):
    ws_sch.column_dimensions[get_column_letter(col)].width = 14
    for r in range(4, 7 + NB_SOUS):
        c = ws_sch.cell(row=r, column=col)
        c.fill = PatternFill("solid", fgColor=TECH_CALC)
        c.font, c.border, c.alignment, c.protection = F_TECH, BORDURE, ALIGN_C, VERROU

dv_liste(ws_sch, liste_ref("A"), "A%d:A%d" % (P, R), "Service",
         "Vous pouvez saisir librement un nouveau service ici.", style="warning")
ws_sch.freeze_panes = "A5"


# ==========================================================================
# 3. PARC_CAMIONS
# ==========================================================================
PARC_COLS = [
    ("Chrono", 14), ("Immatriculation", 18), ("Type de véhicule", 20),
    ("Accès CIT", 13), ("Accès ATL", 13), ("Accès PAA", 13),
    ("Statut du véhicule", 17), ("Observation", 30),
    ("Affectable ?\n(auto)", 12), ("Engagé\nactuellement ?\n(auto)", 13),
    ("Rang dispo\n(auto)", 11), ("Chronos disponibles\n(auto)", 18),
]
bandeau(ws_par, "PARC CAMIONS · référentiel des véhicules", len(PARC_COLS),
        "Le chrono identifie le véhicule et c'est lui qui se saisit dans AFFECTATIONS. Enregistrez ici "
        "aussi les véhicules de sous-traitance récurrents, sinon ils seront refusés à l'affectation.")
bande_zone(ws_par, 1, 8, "PARC · à remplir", BLEU_AGL)
bande_zone(ws_par, 9, 12, "CONTRÔLES AUTOMATIQUES", GRIS_TECH_ENT)
entetes(ws_par, PARC_COLS, lambda i: GRIS_TECH_ENT if i >= 9 else BLEU_AGL)
corps(ws_par, len(PARC_COLS),
      lambda i: (TECH_CALC, "tech") if i >= 9 else (BLANC, False),
      centrees=(1, 4, 5, 6, 7, 9, 10, 11, 12))

for r in range(P, F + 1):
    ws_par["I%d" % r] = ('=IF($A{r}="","",IF(IFERROR(INDEX(REFERENTIELS!$I${p}:$I${q},'
                         'MATCH($G{r},REFERENTIELS!$H${p}:$H${q},0)),"OUI")="NON","NON","OUI"))'
                         .format(r=r, p=P, q=R))
    ws_par["J%d" % r] = ('=IF($A{r}="","",IF(COUNTIFS(AFFECTATIONS!$D${p}:$D${f},$A{r},'
                         'AFFECTATIONS!$V${p}:$V${f},"Non")>0,"OUI","NON"))'.format(r=r, p=P, f=F))
    ws_par["K%d" % r] = ('=IF(AND($A{r}<>"",$I{r}="OUI",$J{r}="NON"),MAX($K${e}:K{pr})+1,"")'
                         .format(r=r, e=LIGNE_ENTETE, pr=r - 1))
    ws_par["L%d" % r] = ('=IFERROR(INDEX($A${p}:$A${f},MATCH(ROW()-{d},$K${p}:$K${f},0)),"")'
                         .format(p=P, f=F, d=P - 1))

EXEMPLES_PARC = [
    ("CH-0142", "1234 AB 01", "Tracteur 6x4", "Oui", "Oui", "Accès journalier", "Disponible", "Exemple, à effacer"),
    ("CH-0207", "5678 CD 01", "Benne", "Oui", "Non", "Non", "Disponible", "Exemple, à effacer"),
    ("CH-0512", "1122 KL 01", "Tracteur 4x2", "Oui", "Oui", "Oui", "Disponible", "Exemple, à effacer"),
    ("RC-0311", "9012 EF 01", "Rac 40 pieds", "Oui", "Oui", "Oui", "Disponible", "Exemple, à effacer"),
    ("CH-0450", "3456 GH 01", "Tracteur 4x2", "Oui", "Oui", "Oui", "En maintenance",
     "Exemple de véhicule bloqué par son statut"),
    ("ST-A-01", "7890 IJ 01", "Benne", "Oui", "Non", "Accès journalier", "Disponible",
     "Véhicule de sous-traitance, à enregistrer ici pour pouvoir l'affecter"),
]
for k, ligne in enumerate(EXEMPLES_PARC):
    for i, v in enumerate(ligne, start=1):
        ws_par.cell(row=P + k, column=i, value=v)

dv_liste(ws_par, liste_ref("A"), "C%d:C%d" % (P, F), "Type de véhicule",
         "Choisissez un type de la feuille REFERENTIELS, ou ajoutez-le d'abord dans cette feuille.")
for col in ("D", "E", "F"):
    dv_liste(ws_par, liste_ref("G"), "%s%d:%s%d" % (col, P, col, F), "Accès",
             "Valeurs autorisées : Oui, Non, Accès journalier.")
    rng = "%s%d:%s%d" % (col, P, col, F)
    ws_par.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Non"'], fill=ROUGE))
    ws_par.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=ORANGE))
dv_liste(ws_par, liste_ref("H"), "G%d:G%d" % (P, F), "Statut du véhicule",
         "Statut absent de la liste ? Ajoutez-le dans REFERENTIELS avec sa valeur « Affectable ? ».")
ws_par.conditional_formatting.add("I%d:J%d" % (P, F),
                                  CellIsRule(operator="equal", formula=['"NON"'], fill=ORANGE))
ws_par.freeze_panes = "C5"
ws_par.auto_filter.ref = "A4:H%d" % F


# ==========================================================================
# 4. CHAUFFEURS
# ==========================================================================
CHF_COLS = [
    ("Matricule", 15), ("Nom et prénoms", 30), ("Numéro de téléphone", 20),
    ("Accès CIT", 13), ("Accès ATL", 13), ("Accès PAA", 13),
    ("Engagé\nactuellement ?\n(auto)", 13), ("Rang dispo\n(auto)", 11),
    ("Matricules disponibles\n(auto)", 20),
]
bandeau(ws_chf, "CHAUFFEURS · référentiel", len(CHF_COLS),
        "Le matricule identifie le chauffeur et c'est lui qui se saisit dans AFFECTATIONS. Un chauffeur "
        "engagé sur une demande non clôturée disparaît de la liste jusqu'à la clôture de l'activité.")
bande_zone(ws_chf, 1, 6, "CHAUFFEURS · à remplir", BLEU_AGL)
bande_zone(ws_chf, 7, 9, "CONTRÔLES AUTOMATIQUES", GRIS_TECH_ENT)
entetes(ws_chf, CHF_COLS, lambda i: GRIS_TECH_ENT if i >= 7 else BLEU_AGL)
corps(ws_chf, len(CHF_COLS),
      lambda i: (TECH_CALC, "tech") if i >= 7 else (BLANC, False),
      centrees=(1, 3, 4, 5, 6, 7, 8, 9))

for r in range(P, F + 1):
    ws_chf["G%d" % r] = ('=IF($A{r}="","",IF(COUNTIFS(AFFECTATIONS!$J${p}:$J${f},$A{r},'
                         'AFFECTATIONS!$V${p}:$V${f},"Non")>0,"OUI","NON"))'.format(r=r, p=P, f=F))
    ws_chf["H%d" % r] = ('=IF(AND($A{r}<>"",$G{r}="NON"),MAX($H${e}:H{pr})+1,"")'
                         .format(r=r, e=LIGNE_ENTETE, pr=r - 1))
    ws_chf["I%d" % r] = ('=IFERROR(INDEX($A${p}:$A${f},MATCH(ROW()-{d},$H${p}:$H${f},0)),"")'
                         .format(p=P, f=F, d=P - 1))

EXEMPLES_CHF = [
    ("MAT-1024", "KOUAME Yao Bernard", "07 00 00 00 01", "Oui", "Oui", "Accès journalier"),
    ("MAT-1077", "DIABATE Moussa", "07 00 00 00 02", "Oui", "Non", "Oui"),
    ("MAT-1132", "ASSAMOI Kouadio Serge", "07 00 00 00 03", "Oui", "Oui", "Oui"),
]
for k, ligne in enumerate(EXEMPLES_CHF):
    for i, v in enumerate(ligne, start=1):
        ws_chf.cell(row=P + k, column=i, value=v)

for col in ("D", "E", "F"):
    dv_liste(ws_chf, liste_ref("G"), "%s%d:%s%d" % (col, P, col, F), "Accès",
             "Valeurs autorisées : Oui, Non, Accès journalier.")
    rng = "%s%d:%s%d" % (col, P, col, F)
    ws_chf.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Non"'], fill=ROUGE))
    ws_chf.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=ORANGE))
ws_chf.conditional_formatting.add("G%d:G%d" % (P, F),
                                  CellIsRule(operator="equal", formula=['"OUI"'], fill=ORANGE))
ws_chf.freeze_panes = "C5"
ws_chf.auto_filter.ref = "A4:F%d" % F


# ==========================================================================
# 5. DEMANDES
# ==========================================================================
DEM_COLS = [
    ("N° de demande\n(auto)", 17), ("Date de la\ndemande", 13), ("Service\ndemandeur", 16),
    ("Sous-service", 15), ("Nom du demandeur", 22), ("Date du besoin", 13),
    ("Heure du\nbesoin", 11), ("Destination", 16), ("Priorité", 11),
    ("Type de besoin", 17), ("Type de véhicule\ndemandé", 18), ("Attelage\nrac ?", 12),
    ("Type de rac", 15), ("Camions\ndemandés", 10),
    ("Demande\ncomplète ?\n(auto)", 12), ("Champs manquants\n(auto)", 34),
    ("Demande validée\npar le demandeur ?", 16),
    ("Camions propres\naffectés", 13), ("Recours sous-traitance\nnécessaire ?\n(auto)", 15),
    ("Recours sous-traitance\nvalidé ?", 15), ("Camions\nsous-traités", 12),
    ("Demande\nannulée ?", 11), ("Activité\nclôturée ?", 11),
    ("Commentaires du Service Matériel", 34),
    ("Total camions\naffectés", 12), ("Camions non\nsatisfaits", 12),
    ("Satisfaction\nflotte propre", 12), ("Satisfaction\nsous-traitance", 12),
    ("Satisfaction\nglobale", 12), ("Taux de recours\nsous-traitance", 13),
    ("Statut de la demande", 20), ("Contrôle des affectations", 34),
    ("", 3), ("Tracteur ?", 11), ("Clé rac", 11), ("Lignes aff.", 10),
    ("Clé recours", 11), ("Rang validé", 11), ("Demandes validées", 17),
]
DEM_CALC_DEMANDEUR = {1, 15, 16}
DEM_CALC_SM = {19}


def style_dem(i):
    if i <= 17:
        return (DEM_CALC, True) if i in DEM_CALC_DEMANDEUR else (DEM_SAISIE, False)
    if i <= 24:
        return (SM_CALC, True) if i in DEM_CALC_SM else (SM_SAISIE, False)
    if i <= 32:
        return (RES_CALC, True)
    return (TECH_CALC, "tech")


def entete_dem(i):
    if i <= 17:
        return BLEU_AGL
    if i <= 24:
        return VERT_FONCE
    if i <= 32:
        return GRIS_ARDO
    return GRIS_TECH_ENT


bandeau(ws_dem, "DEMANDES DE CAMIONS", len(DEM_COLS),
        "Bleu = le service demandeur remplit et valide. Vert = le Service Matériel affecte. "
        "Gris = calculé automatiquement. Les affectations ne peuvent démarrer qu'une fois la demande validée.")
bande_zone(ws_dem, 1, 17, "ZONE DEMANDEUR · à remplir et à valider par le service demandeur", BLEU_AGL)
bande_zone(ws_dem, 18, 24, "ZONE SERVICE MATÉRIEL · affectation et traitement", VERT_FONCE)
bande_zone(ws_dem, 25, 32, "ZONE RÉSULTATS · calculs et contrôles automatiques", GRIS_ARDO)
bande_zone(ws_dem, 33, 39, "TECHNIQUE", GRIS_TECH_ENT)
entetes(ws_dem, DEM_COLS, entete_dem)
DEM_FMT = {2: "DD/MM/YYYY", 6: "DD/MM/YYYY", 7: "HH:MM", 14: "0", 18: "0", 21: "0",
           25: "0", 26: "0", 27: "0.0%", 28: "0.0%", 29: "0.0%", 30: "0.0%"}
DEM_CENTRE = set([1, 2, 6, 7, 9, 12, 14, 15, 17, 18, 19, 20, 21, 22, 23, 25, 26, 27, 28, 29, 30, 31]) | set(range(34, 40))
corps(ws_dem, len(DEM_COLS), style_dem, fmt=DEM_FMT, centrees=DEM_CENTRE)

CHAMPS = [("B", "Date demande"), ("C", "Service"), ("D", "Sous-service"), ("E", "Demandeur"),
          ("F", "Date besoin"), ("G", "Heure besoin"), ("H", "Destination"), ("I", "Priorité"),
          ("J", "Type de besoin"), ("K", "Type de véhicule"), ("L", "Attelage rac")]

for r in range(P, F + 1):
    ws_dem["A%d" % r] = ('=IF($B{r}="","","DEM-"&TEXT(YEAR($B{r}),"0000")&"-"&TEXT(ROW()-{d},"0000"))'
                         .format(r=r, d=P - 1))
    conditions = "".join('$%s%d<>"",' % (c, r) for c, _ in CHAMPS)
    ws_dem["O%d" % r] = ('=IF(AND({cond}AND(ISNUMBER($N{r}),$N{r}>=1),'
                         'OR($L{r}<>"Oui",$M{r}<>"")),"OUI","NON")'.format(cond=conditions, r=r))
    manquants = "".join('IF($%s%d="","%s; ","")&' % (c, r, lib) for c, lib in CHAMPS)
    ws_dem["P%d" % r] = ('=IF(COUNTA($B{r}:$N{r})=0,"",IF($O{r}="OUI","",TRIM({m}'
                         'IF(NOT(AND(ISNUMBER($N{r}),$N{r}>=1)),"Nb camions (min 1); ","")&'
                         'IF(AND($L{r}="Oui",$M{r}=""),"Type de rac; ",""))))'.format(r=r, m=manquants))
    ws_dem["S%d" % r] = '=IF($N{r}="","",IF($R{r}>=$N{r},"Non","Oui"))'.format(r=r)
    ws_dem["Y%d" % r] = '=IF($N{r}="","",$R{r}+$U{r})'.format(r=r)
    ws_dem["Z%d" % r] = '=IF($N{r}="","",MAX(0,$N{r}-$Y{r}))'.format(r=r)
    ws_dem["AA%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",$R{r}/$N{r})'.format(r=r)
    ws_dem["AB%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",$U{r}/$N{r})'.format(r=r)
    ws_dem["AC%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",MIN(1,($R{r}+$U{r})/$N{r}))'.format(r=r)
    ws_dem["AD%d" % r] = '=IF(OR($N{r}="",$N{r}=0),"",$U{r}/$N{r})'.format(r=r)
    ws_dem["AE%d" % r] = (
        '=IF($N{r}="","",IF($V{r}="Oui","Annulée",IF($Q{r}<>"Oui","Nouvelle",'
        'IF(AND($R{r}="",$U{r}="",$T{r}=""),"Nouvelle",IF($Y{r}>=$N{r},"Satisfaite",'
        'IF($T{r}="En attente",IF($Y{r}>0,"Affectée","En traitement"),'
        'IF($Y{r}=0,"En traitement","Partiellement satisfaite")))))))'.format(r=r))
    ws_dem["AF%d" % r] = ('=IF($A{r}="","",IF($AJ{r}=$Y{r},"OK","Écart : "&$AJ{r}&'
                          '" ligne(s) d\'affectation pour "&$Y{r}&" camion(s) déclaré(s)"))'.format(r=r))
    ws_dem["AH%d" % r] = ('=IF($K{r}="","NON",IFERROR(INDEX(REFERENTIELS!$B${p}:$B${q},'
                          'MATCH($K{r},REFERENTIELS!$A${p}:$A${q},0)),"NON"))'.format(r=r, p=P, q=R))
    ws_dem["AI%d" % r] = '=IF($L{r}="","Sans objet",$L{r})'.format(r=r)
    ws_dem["AJ%d" % r] = ('=IF($A{r}="","",COUNTIF(AFFECTATIONS!$A${p}:$A${f},$A{r}))'.format(r=r, p=P, f=F))
    ws_dem["AK%d" % r] = '=IF($Q{r}="Oui","OK","BLOQUE")'.format(r=r)
    ws_dem["AL%d" % r] = ('=IF(AND($A{r}<>"",$Q{r}="Oui"),MAX($AL${e}:AL{pr})+1,"")'
                          .format(r=r, e=LIGNE_ENTETE, pr=r - 1))
    ws_dem["AM%d" % r] = ('=IFERROR(INDEX($A${p}:$A${f},MATCH(ROW()-{d},$AL${p}:$AL${f},0)),"")'
                          .format(p=P, f=F, d=P - 1))

# --- listes deroulantes ---------------------------------------------------
SVC = 'OFFSET(SCHEMA!$F$5,0,0,1,MAX(1,COUNTIF(SCHEMA!$F$5:$Q$5,"?*")))'
SOUS = ('OFFSET(SCHEMA!$F$7,0,MATCH($C{p},SCHEMA!$F$5:$Q$5,0)-1,'
        'INDEX(SCHEMA!$F$6:$Q$6,MATCH($C{p},SCHEMA!$F$5:$Q$5,0)),1)').format(p=P)
ATT = ('OFFSET(SCHEMA!$S$7,0,MATCH($AH{p},SCHEMA!$S$5:$T$5,0)-1,'
       'INDEX(SCHEMA!$S$6:$T$6,MATCH($AH{p},SCHEMA!$S$5:$T$5,0)),1)').format(p=P)
RAC = ('OFFSET(SCHEMA!$V$7,0,MATCH($AI{p},SCHEMA!$V$5:$X$5,0)-1,'
       'INDEX(SCHEMA!$V$6:$X$6,MATCH($AI{p},SCHEMA!$V$5:$X$5,0)),1)').format(p=P)
VAL = ('OFFSET(SCHEMA!$Z$7,0,MATCH($O{p},SCHEMA!$Z$5:$AA$5,0)-1,'
       'INDEX(SCHEMA!$Z$6:$AA$6,MATCH($O{p},SCHEMA!$Z$5:$AA$5,0)),1)').format(p=P)
REC = ('OFFSET(SCHEMA!$AC$7,0,MATCH($AK{p},SCHEMA!$AC$5:$AD$5,0)-1,'
       'INDEX(SCHEMA!$AC$6:$AD$6,MATCH($AK{p},SCHEMA!$AC$5:$AD$5,0)),1)').format(p=P)


def pl(col):
    return "%s%d:%s%d" % (col, P, col, F)


dv_liste(ws_dem, SVC, pl("C"), "Service demandeur", "Choisissez un service du schéma d'organisation.")
dv_liste(ws_dem, SOUS, pl("D"), "Sous-service",
         "Renseignez d'abord le service demandeur en colonne C. La liste des sous-services en dépend.")
dv_liste(ws_dem, liste_ref("K"), pl("H"), "Destination",
         "Destination absente ? Ajoutez-la dans REFERENTIELS.", style="warning")
dv_liste(ws_dem, liste_ref("D"), pl("I"), "Priorité", "Choisissez une priorité de la feuille REFERENTIELS.")
dv_liste(ws_dem, liste_ref("E"), pl("J"), "Type de besoin", "Choisissez un type de la feuille REFERENTIELS.")
dv_liste(ws_dem, liste_ref("A"), pl("K"), "Type de véhicule", "Choisissez un type de la feuille REFERENTIELS.")
dv_liste(ws_dem, ATT, pl("L"), "Attelage rac",
         "La question ne se pose que pour un tracteur. Renseignez d'abord le type de véhicule en colonne K.")
dv_liste(ws_dem, RAC, pl("M"), "Type de rac",
         "Renseignez d'abord la colonne « Attelage rac ? ». Le type de rac ne concerne qu'un tracteur attelé.")
dv_liste(ws_dem, VAL, pl("Q"), "Demande incomplète",
         "Impossible de valider : il manque des informations. La colonne « Champs manquants » vous dit lesquelles.")
dv_liste(ws_dem, REC, pl("T"), "Demande non validée",
         "La demande doit d'abord être validée par le demandeur en colonne Q.")
dv_liste(ws_dem, '"Oui,Non"', pl("V"), "Annulation", "Valeurs autorisées : Oui ou Non.")
dv_liste(ws_dem, '"Oui,Non"', pl("W"), "Clôture de l'activité",
         "Valeurs autorisées : Oui ou Non. La clôture libère les véhicules et les chauffeurs engagés.")

v = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1", allow_blank=True)
v.errorTitle, v.showErrorMessage = "Nombre de camions", True
v.error = "Une demande doit porter sur au moins un camion. Saisissez un entier supérieur ou égal à 1."
ws_dem.add_data_validation(v)
v.add(pl("N"))

dv_perso(ws_dem, '=AND($Q{p}="Oui",ISNUMBER($R{p}),$R{p}>=0,$R{p}=INT($R{p}))'.format(p=P), pl("R"),
         "Demande non validée",
         "Aucune affectation tant que la demande n'est pas validée par le demandeur en colonne Q. "
         "Saisissez ensuite un nombre entier positif.")
dv_perso(ws_dem, ('=AND($Q{p}="Oui",ISNUMBER($U{p}),$U{p}>=0,$U{p}=INT($U{p}),'
                  'OR($T{p}="Oui",$U{p}=0))').format(p=P), pl("U"),
         "Recours non validé",
         "Deux conditions : la demande doit être validée par le demandeur, et le recours à la sous-traitance "
         "doit être à Oui en colonne T. Si le recours est refusé, laissez 0 : la demande se clôt et la "
         "satisfaction est calculée sur la seule flotte propre.")

# --- mises en forme conditionnelles --------------------------------------
ws_dem.conditional_formatting.add(pl("O"), CellIsRule(operator="equal", formula=['"NON"'], fill=ORANGE))
ws_dem.conditional_formatting.add(pl("O"), CellIsRule(operator="equal", formula=['"OUI"'], fill=VERT))
ws_dem.conditional_formatting.add(pl("P"), FormulaRule(formula=['$P%d<>""' % P], fill=ORANGE))
ws_dem.conditional_formatting.add(pl("Q"), CellIsRule(operator="equal", formula=['"Oui"'], fill=VERT))
ws_dem.conditional_formatting.add(pl("S"), CellIsRule(operator="equal", formula=['"Oui"'], fill=ORANGE))
ws_dem.conditional_formatting.add(pl("T"), CellIsRule(operator="equal", formula=['"En attente"'], fill=ORANGE))
ws_dem.conditional_formatting.add(pl("Z"), CellIsRule(operator="greaterThan", formula=["0"], fill=ROUGE))
ws_dem.conditional_formatting.add(pl("AC"), CellIsRule(operator="greaterThanOrEqual", formula=["1"], fill=VERT))
ws_dem.conditional_formatting.add(pl("AC"), CellIsRule(operator="equal", formula=["0"], fill=ROUGE))
ws_dem.conditional_formatting.add(pl("AC"), CellIsRule(operator="between", formula=["0.0001", "0.9999"], fill=ORANGE))
ws_dem.conditional_formatting.add(pl("AE"), CellIsRule(operator="equal", formula=['"Satisfaite"'], fill=VERT))
ws_dem.conditional_formatting.add(pl("AE"), CellIsRule(operator="equal", formula=['"Partiellement satisfaite"'], fill=ORANGE))
ws_dem.conditional_formatting.add(pl("AE"), CellIsRule(operator="equal", formula=['"Annulée"'],
                                  fill=PatternFill("solid", fgColor="E4E7EA")))
ws_dem.conditional_formatting.add(pl("AF"), FormulaRule(formula=['AND($AF%d<>"",$AF%d<>"OK")' % (P, P)], fill=ROUGE))
ws_dem.conditional_formatting.add(pl("W"), CellIsRule(operator="equal", formula=['"Oui"'],
                                  fill=PatternFill("solid", fgColor="E4E7EA")))

EXEMPLES_DEM = [
    {2: "2026-08-25", 3: "DST", 4: "Import", 5: "N'GUESSAN Aya", 6: "2026-08-26", 7: "08:00",
     8: "PAA", 9: "Urgente", 10: "Import", 11: "Tracteur 6x4", 12: "Oui", 13: "Rac 40 pieds",
     14: 2, 17: "Oui", 18: 1, 20: "Oui", 21: 1, 22: "Non", 23: "Non",
     24: "Exemple satisfait à 100 %, activité en cours : les moyens restent engagés"},
    {2: "2026-08-25", 3: "Conventionnel", 4: "Export", 5: "TRAORE Salif", 6: "2026-08-27", 7: "06:30",
     8: "ATL", 9: "Normale", 10: "Export", 11: "Benne", 12: "Sans objet", 13: "Sans objet",
     14: 4, 17: "Oui", 18: 2, 20: "Non", 21: 0, 22: "Non", 23: "Oui",
     24: "Recours refusé, activité clôturée : les moyens sont libérés"},
    {2: "2026-08-26", 3: "Manutention", 4: "MANU Cacao", 5: "KONE Fatoumata", 6: "2026-08-28", 7: "07:00",
     8: "CIT", 9: "Critique", 10: "Mise à disposition", 11: "VL", 12: "Sans objet", 13: "Sans objet",
     14: 3, 17: "Oui", 18: 0, 20: "En attente", 21: 0, 22: "Non", 23: "Non",
     24: "En attente d'arbitrage sur le recours à la sous-traitance"},
]
for k, ligne in enumerate(EXEMPLES_DEM):
    for i, val in ligne.items():
        if i in (2, 6):
            val = datetime.datetime.strptime(val, "%Y-%m-%d").date()
        elif i == 7:
            val = datetime.datetime.strptime(val, "%H:%M").time()
        ws_dem.cell(row=P + k, column=i, value=val)

ws_dem.freeze_panes = "C5"
ws_dem.auto_filter.ref = "A4:AF%d" % F
protege(ws_dem)


# ==========================================================================
# 6. AFFECTATIONS
# ==========================================================================
AFF_COLS = [
    ("N° de demande", 17), ("Service demandeur\n(auto)", 17), ("Date du besoin\n(auto)", 13),
    ("Chrono du véhicule", 16), ("Immatriculation\n(auto)", 16), ("Type de véhicule\n(auto)", 18),
    ("Statut du véhicule\n(auto)", 16), ("Mode d'affectation", 17),
    ("Transporteur sous-traitant", 24),
    ("Matricule chauffeur", 16), ("Nom et prénoms\n(auto)", 26), ("Téléphone\n(auto)", 15),
    ("Chauffeur hors référentiel\nnom et prénoms", 26), ("Chauffeur hors référentiel\ntéléphone", 16),
    ("Accès CIT", 12), ("Accès ATL", 12), ("Accès PAA", 12), ("Observation", 30),
    ("Contrôle de l'affectation", 42),
    ("", 3), ("Chauffeur retenu", 18), ("Activité clôturée ?", 14),
]
AFF_AUTO = {2, 3, 5, 6, 7, 11, 12, 19}


def style_aff(i):
    if i >= 20:
        return (TECH_CALC, "tech")
    if i == 19:
        return (RES_CALC, True)
    return (SM_CALC, True) if i in AFF_AUTO else (SM_SAISIE, False)


bandeau(ws_aff, "AFFECTATIONS · une ligne par camion affecté", len(AFF_COLS),
        "Vert clair = saisie du Service Matériel. Vert foncé = remonté automatiquement. "
        "Une demande peut porter plusieurs camions et plusieurs chauffeurs : créez autant de lignes.")
bande_zone(ws_aff, 1, 18, "ZONE SERVICE MATÉRIEL · saisie des affectations", VERT_FONCE)
bande_zone(ws_aff, 19, 19, "CONTRÔLE", GRIS_ARDO)
bande_zone(ws_aff, 20, 22, "TECHNIQUE", GRIS_TECH_ENT)
entetes(ws_aff, AFF_COLS,
        lambda i: GRIS_TECH_ENT if i >= 20 else (GRIS_ARDO if i == 19 else VERT_FONCE))
corps(ws_aff, len(AFF_COLS), style_aff, fmt={3: "DD/MM/YYYY"},
      centrees={1, 3, 4, 5, 7, 10, 12, 14, 15, 16, 17, 21, 22})

for r in range(P, F + 1):
    for col, src in (("B", "C"), ("C", "F")):
        ws_aff["%s%d" % (col, r)] = ('=IF($A{r}="","",IFERROR(INDEX(DEMANDES!${s}${p}:${s}${f},'
                                     'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),""))'
                                     .format(r=r, p=P, f=F, s=src))
    for col, src in (("E", "B"), ("F", "C"), ("G", "G")):
        ws_aff["%s%d" % (col, r)] = ('=IF($D{r}="","",IFERROR(INDEX(PARC_CAMIONS!${s}${p}:${s}${f},'
                                     'MATCH($D{r},PARC_CAMIONS!$A${p}:$A${f},0)),"Hors parc"))'
                                     .format(r=r, p=P, f=F, s=src))
    ws_aff["K%d" % r] = ('=IF($J{r}="","",IFERROR(INDEX(CHAUFFEURS!$B${p}:$B${f},'
                         'MATCH($J{r},CHAUFFEURS!$A${p}:$A${f},0)),"Matricule inconnu"))'.format(r=r, p=P, f=F))
    ws_aff["L%d" % r] = ('=IF($J{r}="","",IFERROR(INDEX(CHAUFFEURS!$C${p}:$C${f},'
                         'MATCH($J{r},CHAUFFEURS!$A${p}:$A${f},0)),""))'.format(r=r, p=P, f=F))
    ws_aff["U%d" % r] = '=IF($J{r}<>"",$J{r},IF($M{r}<>"",$M{r},""))'.format(r=r)
    ws_aff["V%d" % r] = ('=IF($A{r}="","Non",IF(IFERROR(INDEX(DEMANDES!$W${p}:$W${f},'
                         'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),"Non")="Oui","Oui","Non"))'
                         .format(r=r, p=P, f=F))
    ws_aff["S%d" % r] = (
        '=IF($D{r}="","",'
        'IF($E{r}="Hors parc","Impossible, véhicule absent du parc : enregistrez-le dans PARC_CAMIONS",'
        'IF(IFERROR(INDEX(REFERENTIELS!$I${p}:$I${q},MATCH($G{r},REFERENTIELS!$H${p}:$H${q},0)),"OUI")="NON",'
        '"Impossible, statut véhicule bloquant : "&$G{r},'
        'IF(COUNTIFS($D${a}:$D${b},$D{r},$V${a}:$V${b},"Non")>1,'
        '"Impossible, déjà affecté sur une demande non clôturée",'
        'IF(AND($U{r}<>"",COUNTIFS($U${a}:$U${b},$U{r},$V${a}:$V${b},"Non")>1),'
        '"Impossible, chauffeur déjà affecté sur une demande non clôturée","OK")))))'
        .format(r=r, p=P, q=R, a=P, b=F))

dv_liste(ws_aff, liste_auto("DEMANDES", "AM"), pl("A"), "Demande non validée",
         "Seules les demandes validées par le demandeur peuvent recevoir des affectations. "
         "Faites d'abord passer la colonne Q de la feuille DEMANDES à Oui.")
dv_liste(ws_aff, liste_auto("PARC_CAMIONS", "L"), pl("D"), "Impossible, déjà affecté",
         "Impossible. Ce véhicule est déjà affecté sur une demande non clôturée, ou son statut interdit "
         "l'affectation, ou son chrono n'existe pas au parc. L'activité en cours doit être clôturée "
         "avant de le réaffecter. La colonne « Contrôle de l'affectation » précise la raison.")
dv_liste(ws_aff, liste_ref("F"), pl("H"), "Mode d'affectation",
         "Valeurs autorisées : Flotte propre ou Sous-traitance.")
dv_liste(ws_aff, liste_ref("J"), pl("I"), "Transporteur",
         "Transporteur absent ? Ajoutez-le dans REFERENTIELS.", style="warning")
dv_liste(ws_aff, liste_auto("CHAUFFEURS", "I"), pl("J"), "Impossible, chauffeur déjà affecté",
         "Impossible. Ce chauffeur est déjà affecté sur une demande non clôturée, ou son matricule n'existe "
         "pas au référentiel. Pour un chauffeur de sous-traitance, laissez cette colonne vide et utilisez "
         "les colonnes « Chauffeur hors référentiel ».")
dv_perso(ws_aff, '=OR($M{p}="",COUNTIFS($M${p}:$M${f},$M{p},$V${p}:$V${f},"Non")<=1)'.format(p=P, f=F),
         pl("M"), "Impossible, chauffeur déjà affecté",
         "Ce chauffeur est déjà affecté sur une demande non clôturée. Clôturez l'activité en cours avant "
         "de le réaffecter.")
for col in ("O", "P", "Q"):
    dv_liste(ws_aff, liste_ref("G"), pl(col), "Accès", "Valeurs autorisées : Oui, Non, Accès journalier.")
    ws_aff.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Non"'], fill=ROUGE))
    ws_aff.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=ORANGE))
ws_aff.conditional_formatting.add("E%d:G%d" % (P, F), CellIsRule(operator="equal", formula=['"Hors parc"'], fill=ROUGE))
ws_aff.conditional_formatting.add(pl("K"), CellIsRule(operator="equal", formula=['"Matricule inconnu"'], fill=ROUGE))
ws_aff.conditional_formatting.add(pl("H"), CellIsRule(operator="equal", formula=['"Sous-traitance"'], fill=ORANGE))
ws_aff.conditional_formatting.add(pl("S"), FormulaRule(formula=['AND($S%d<>"",$S%d<>"OK")' % (P, P)], fill=ROUGE))
ws_aff.conditional_formatting.add(pl("S"), CellIsRule(operator="equal", formula=['"OK"'], fill=VERT))

EXEMPLES_AFF = [
    {1: "DEM-2026-0001", 4: "CH-0142", 8: "Flotte propre", 10: "MAT-1024",
     15: "Oui", 16: "Oui", 17: "Accès journalier", 18: "Exemple, à effacer"},
    {1: "DEM-2026-0001", 4: "ST-A-01", 8: "Sous-traitance", 9: "Transporteur A (à renommer)",
     13: "Chauffeur du sous-traitant", 14: "07 00 00 00 09",
     15: "Oui", 16: "Non", 17: "Accès journalier", 18: "Véhicule et chauffeur de sous-traitance"},
    {1: "DEM-2026-0002", 4: "CH-0207", 8: "Flotte propre", 10: "MAT-1077",
     15: "Oui", 16: "Non", 17: "Non", 18: "Demande clôturée : le véhicule est de nouveau disponible"},
    {1: "DEM-2026-0002", 4: "CH-0512", 8: "Flotte propre", 10: "MAT-1132",
     15: "Oui", 16: "Oui", 17: "Oui", 18: "Demande clôturée : le véhicule est de nouveau disponible"},
]
for k, ligne in enumerate(EXEMPLES_AFF):
    for i, val in ligne.items():
        ws_aff.cell(row=P + k, column=i, value=val)

ws_aff.freeze_panes = "B5"
ws_aff.auto_filter.ref = "A4:S%d" % F
protege(ws_aff)


# ==========================================================================
# 7. DASHBOARD
# ==========================================================================
for col, w in {1: 3, 2: 42, 3: 17, 4: 17, 5: 17, 6: 17, 7: 17, 8: 17,
               9: 15, 10: 15, 11: 15, 12: 13, 13: 15, 14: 16}.items():
    ws_dsh.column_dimensions[get_column_letter(col)].width = w
bandeau(ws_dsh, "DASHBOARD · pilotage des demandes de camions", 14,
        "Tout se recalcule à partir des feuilles DEMANDES et SCHEMA. Aucune saisie sur cette feuille.")


def bloc(ligne, texte, col_deb=2, col_fin=14):
    ws_dsh.merge_cells(start_row=ligne, start_column=col_deb, end_row=ligne, end_column=col_fin)
    c = ws_dsh.cell(row=ligne, column=col_deb, value=texte)
    c.font, c.fill, c.alignment = F_BLOC, FILL_BLOC, ALIGN_L
    ws_dsh.row_dimensions[ligne].height = 22


def entete_ligne(ligne, libelles, col_deb=2):
    for i, lib in enumerate(libelles):
        c = ws_dsh.cell(row=ligne, column=col_deb + i, value=lib)
        c.font, c.fill, c.alignment, c.border = F_ENTETE, PatternFill("solid", fgColor=BLEU_AGL), ALIGN_ENT, BORDURE
    ws_dsh.row_dimensions[ligne].height = 42


bloc(4, "SYNTHÈSE GLOBALE", 2, 3)
entete_ligne(5, ["Indicateur", "Valeur"])
KPI = [
    ("Nombre total de demandes", '=COUNTIF(DEMANDES!$A${p}:$A${f},"?*")', "0"),
    ("dont demandes validées par le demandeur", '=COUNTIFS(DEMANDES!$A${p}:$A${f},"?*",DEMANDES!$Q${p}:$Q${f},"Oui")', "0"),
    ("dont demandes annulées", '=COUNTIF(DEMANDES!$AE${p}:$AE${f},"Annulée")', "0"),
    ("Activités non clôturées", '=COUNTIFS(DEMANDES!$A${p}:$A${f},"?*",DEMANDES!$W${p}:$W${f},"<>Oui")', "0"),
    ("Nombre total de camions demandés", '=SUM(DEMANDES!$N${p}:$N${f})', "0"),
    ("Nombre total de camions propres affectés", '=SUM(DEMANDES!$R${p}:$R${f})', "0"),
    ("Nombre total de camions sous-traités", '=SUM(DEMANDES!$U${p}:$U${f})', "0"),
    ("Nombre total de camions affectés", '=SUM(DEMANDES!$Y${p}:$Y${f})', "0"),
    ("Nombre total de camions non satisfaits", '=SUM(DEMANDES!$Z${p}:$Z${f})', "0"),
    ("Taux de satisfaction flotte propre", '=IF($C$10=0,"",$C$11/$C$10)', "0.0%"),
    ("Taux de recours à la sous-traitance", '=IF($C$10=0,"",$C$12/$C$10)', "0.0%"),
    ("Taux de satisfaction globale", '=IF($C$10=0,"",MIN(1,$C$13/$C$10))', "0.0%"),
]
for k, (lib, formule, nf) in enumerate(KPI):
    r = 6 + k
    c = ws_dsh.cell(row=r, column=2, value=lib)
    c.font, c.border, c.alignment, c.fill = F_LABEL, BORDURE, ALIGN_L, PatternFill("solid", fgColor=RES_CALC)
    c = ws_dsh.cell(row=r, column=3, value=formule.format(p=P, f=F))
    c.font, c.border, c.alignment, c.number_format = F_CORPS, BORDURE, ALIGN_C, nf
    c.fill = FILL_VERTP if k >= 9 else PatternFill("solid", fgColor=RES_CALC)
    ws_dsh.row_dimensions[r].height = 18

ws_dsh.cell(row=19, column=2,
            value="Objectif de satisfaction globale DST : 85 %, paramétrable dans REFERENTIELS "
                  "(colonnes jaunes Service / Objectif).").font = F_SOUS

bloc(21, "ANALYSE PAR SERVICE DEMANDEUR")
entete_ligne(22, ["Service demandeur", "Nb de demandes", "Camions demandés", "Camions propres affectés",
                  "Camions sous-traités", "Total camions affectés", "Camions non satisfaits",
                  "Taux satisfaction propre", "Taux de recours sous-traitance", "Taux satisfaction globale",
                  "Objectif", "Écart à l'objectif", "Statut objectif"])
L1, L2 = 23, 23 + NB_SERVICES - 1
for r in range(L1, L2 + 1):
    idx = r - L1 + 1
    ws_dsh["B%d" % r] = '=IF(INDEX(SCHEMA!$F$5:$Q$5,{i})="","",INDEX(SCHEMA!$F$5:$Q$5,{i}))'.format(i=idx)
    ws_dsh["C%d" % r] = ('=IF($B{r}="","",COUNTIFS(DEMANDES!$C${p}:$C${f},$B{r},'
                         'DEMANDES!$A${p}:$A${f},"?*"))'.format(r=r, p=P, f=F))
    for col, src in (("D", "N"), ("E", "R"), ("F", "U"), ("G", "Y"), ("H", "Z")):
        ws_dsh["%s%d" % (col, r)] = ('=IF($B{r}="","",SUMIF(DEMANDES!$C${p}:$C${f},$B{r},'
                                     'DEMANDES!${s}${p}:${s}${f}))'.format(r=r, p=P, f=F, s=src))
    ws_dsh["I%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",$E{r}/$D{r})'.format(r=r)
    ws_dsh["J%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",$F{r}/$D{r})'.format(r=r)
    ws_dsh["K%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",MIN(1,$G{r}/$D{r}))'.format(r=r)
    ws_dsh["L%d" % r] = ('=IF($B{r}="","",IFERROR(INDEX(REFERENTIELS!$P${p}:$P${q},'
                         'MATCH($B{r},REFERENTIELS!$O${p}:$O${q},0)),""))'.format(r=r, p=P, q=R))
    ws_dsh["M%d" % r] = '=IF(OR($K{r}="",$L{r}=""),"",$K{r}-$L{r})'.format(r=r)
    ws_dsh["N%d" % r] = '=IF(OR($K{r}="",$L{r}=""),"",IF($K{r}>=$L{r},"Atteint","Non atteint"))'.format(r=r)
    for i in range(2, 15):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, PatternFill("solid", fgColor=RES_CALC)
        c.alignment = ALIGN_L if i == 2 else ALIGN_C
        c.number_format = "0" if i in (3, 4, 5, 6, 7, 8) else ("0.0%" if i in (9, 10, 11, 12, 13) else "General")

ws_dsh.conditional_formatting.add("N%d:N%d" % (L1, L2), CellIsRule(operator="equal", formula=['"Atteint"'], fill=VERT))
ws_dsh.conditional_formatting.add("N%d:N%d" % (L1, L2), CellIsRule(operator="equal", formula=['"Non atteint"'], fill=ROUGE))
ws_dsh.conditional_formatting.add("M%d:M%d" % (L1, L2), CellIsRule(operator="lessThan", formula=["0"], fill=ROUGE))

bloc(37, "ANALYSE PAR SOUS-SERVICE", 2, 10)
entete_ligne(38, ["Service", "Sous-service", "Nb de demandes", "Camions demandés",
                  "Camions propres affectés", "Camions sous-traités",
                  "Taux satisfaction propre", "Taux satisfaction globale"])
L3, L4 = 39, 78
for r in range(L3, L4 + 1):
    src = P + (r - L3)
    ws_dsh["B%d" % r] = '=IF(SCHEMA!$A{s}="","",SCHEMA!$A{s})'.format(s=src)
    ws_dsh["C%d" % r] = '=IF(SCHEMA!$B{s}="","",SCHEMA!$B{s})'.format(s=src)
    ws_dsh["D%d" % r] = ('=IF($C{r}="","",COUNTIFS(DEMANDES!$C${p}:$C${f},$B{r},'
                         'DEMANDES!$D${p}:$D${f},$C{r},DEMANDES!$A${p}:$A${f},"?*"))'.format(r=r, p=P, f=F))
    for col, s in (("E", "N"), ("F", "R"), ("G", "U")):
        ws_dsh["%s%d" % (col, r)] = ('=IF($C{r}="","",SUMIFS(DEMANDES!${s}${p}:${s}${f},'
                                     'DEMANDES!$C${p}:$C${f},$B{r},DEMANDES!$D${p}:$D${f},$C{r}))'
                                     .format(r=r, p=P, f=F, s=s))
    ws_dsh["H%d" % r] = '=IF(OR($C{r}="",$E{r}=0),"",$F{r}/$E{r})'.format(r=r)
    ws_dsh["I%d" % r] = '=IF(OR($C{r}="",$E{r}=0),"",MIN(1,($F{r}+$G{r})/$E{r}))'.format(r=r)
    for i in range(2, 10):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, PatternFill("solid", fgColor=RES_CALC)
        c.alignment = ALIGN_L if i in (2, 3) else ALIGN_C
        c.number_format = "0" if i in (4, 5, 6, 7) else ("0.0%" if i in (8, 9) else "General")

bloc(81, "COMPARAISON DEMANDES / AFFECTATIONS PAR SERVICE", 2, 14)
NB_G = 8
g1 = BarChart()
g1.type, g1.style, g1.grouping = "col", 10, "clustered"
g1.title = "Camions demandés, affectés en propre et sous-traités"
g1.y_axis.title, g1.height, g1.width = "Nombre de camions", 9.5, 19
g1.add_data(Reference(ws_dsh, min_col=4, max_col=6, min_row=22, max_row=22 + NB_G), titles_from_data=True)
g1.set_categories(Reference(ws_dsh, min_col=2, min_row=23, max_row=22 + NB_G))
ws_dsh.add_chart(g1, "B83")

g2 = BarChart()
g2.type, g2.style, g2.grouping = "col", 10, "clustered"
g2.title = "Taux de satisfaction globale et objectif par service"
g2.y_axis.title, g2.height, g2.width = "Taux", 9.5, 19
g2.add_data(Reference(ws_dsh, min_col=11, max_col=12, min_row=22, max_row=22 + NB_G), titles_from_data=True)
g2.set_categories(Reference(ws_dsh, min_col=2, min_row=23, max_row=22 + NB_G))
ws_dsh.add_chart(g2, "J83")

ws_dsh.sheet_view.showGridLines = False
ws_dsh.freeze_panes = "B6"

wb.properties.title = "AGL - Gestion des demandes de camions"
wb.properties.creator = "Service Materiel AGL"
RACINE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CHEMIN_OUTIL = os.path.join(RACINE, os.environ.get("AGL_SORTIE", "AGL_Gestion_Demandes_Camions.xlsx"))
wb.save(CHEMIN_OUTIL)
print("Classeur outil ecrit :", CHEMIN_OUTIL)


# ==========================================================================
#  CLASSEUR GUIDE UTILISATEUR (fichier separe)
# ==========================================================================
gd = Workbook()
F_G_TITRE = Font(name=POLICE, size=15, bold=True, color=BLANC)
F_G_H1 = Font(name=POLICE, size=12, bold=True, color=BLANC)
F_G_H2 = Font(name=POLICE, size=11, bold=True, color=BLEU_AGL)
F_G_P = Font(name=POLICE, size=10, color="1A1A1A")
F_G_CODE = Font(name=POLICE, size=10, bold=True, color=BLEU_CLAIR)


def page(nom, titre, contenu):
    ws = gd.create_sheet(nom)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 120
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:B1")
    c = ws.cell(row=1, column=1, value=titre)
    c.font, c.fill, c.alignment = F_G_TITRE, FILL_TITRE, ALIGN_L
    ws.row_dimensions[1].height = 34
    r = 3
    for genre, texte in contenu:
        if genre == "h1":
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            c = ws.cell(row=r, column=1, value=texte)
            c.font, c.fill, c.alignment = F_G_H1, FILL_BLOC, ALIGN_L
            ws.row_dimensions[r].height = 24
            r += 2
        elif genre == "h2":
            c = ws.cell(row=r, column=2, value=texte)
            c.font, c.alignment = F_G_H2, ALIGN_L
            ws.row_dimensions[r].height = 20
            r += 1
        elif genre == "code":
            c = ws.cell(row=r, column=2, value=texte)
            c.font, c.fill, c.border = F_G_CODE, PatternFill("solid", fgColor=RES_CALC), BORDURE
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r].height = 18
            r += 1
        elif genre == "vide":
            r += 1
        else:
            c = ws.cell(row=r, column=2, value=("•  " if genre == "li" else "") + texte)
            c.font = F_G_P
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            ws.row_dimensions[r].height = 15 * max(1, (len(texte) // 110) + 1)
            r += 1
    return ws


gd.remove(gd.active)

page("À LIRE D'ABORD", "GUIDE UTILISATEUR · gestion des demandes de camions", [
    ("p", "Ce classeur accompagne le fichier AGL_Gestion_Demandes_Camions.xlsx. Gardez les deux dans le même "
          "dossier, mais ne les fusionnez pas : l'outil doit rester une base de données propre pour pouvoir "
          "basculer vers SharePoint plus tard."),
    ("vide", ""),
    ("h1", "LE CIRCUIT EN QUATRE TEMPS"),
    ("p", "Le service demandeur remplit sa demande puis la valide. Tant que cette validation n'est pas donnée, "
          "le Service Matériel ne peut rien saisir : les colonnes d'affectation refusent l'entrée. Une fois la "
          "demande validée, le Service Matériel affecte ce qu'il peut sur la flotte propre, fait valider ou "
          "refuser un recours à la sous-traitance pour le reliquat, et détaille chaque camion dans la feuille "
          "AFFECTATIONS. Quand la mission est terminée, il passe l'activité à clôturée, ce qui libère les "
          "véhicules et les chauffeurs pour de nouvelles affectations."),
    ("vide", ""),
    ("h1", "LE CODE COULEUR"),
    ("li", "Bleu clair : zone du service demandeur. C'est lui qui remplit et qui valide."),
    ("li", "Vert clair : zone du Service Matériel. Affectation, arbitrage du recours, clôture."),
    ("li", "Gris clair : calculé automatiquement. N'écrivez rien dedans, vous détruiriez la formule."),
    ("li", "Gris foncé à droite : zone technique qui fait fonctionner les listes et les contrôles. Laissez-la en place."),
    ("li", "Jaune : paramètre à régler une fois, comme l'objectif de satisfaction."),
    ("li", "Orange ou rouge : une alerte. Champ manquant, accès absent, camion non satisfait, objectif raté."),
    ("vide", ""),
    ("h1", "LES SEPT FEUILLES"),
    ("li", "DEMANDES : une ligne par demande, quel que soit le nombre de camions."),
    ("li", "AFFECTATIONS : une ligne par camion affecté, donc plusieurs chauffeurs possibles pour une même demande."),
    ("li", "PARC_CAMIONS : les véhicules, identifiés par leur chrono. Enregistrez-y aussi les véhicules de sous-traitance."),
    ("li", "CHAUFFEURS : matricule, nom et prénoms, téléphone, accès."),
    ("li", "SCHEMA : l'organigramme services et sous-services qui pilote les listes en cascade."),
    ("li", "REFERENTIELS : les autres listes, les statuts bloquants et les objectifs par service."),
    ("li", "DASHBOARD : les indicateurs et les graphiques. Aucune saisie."),
    ("vide", ""),
    ("h1", "PROTECTION DES FEUILLES"),
    ("p", "DEMANDES et AFFECTATIONS sont protégées sans mot de passe : les colonnes calculées sont verrouillées, "
          "tout le reste s'édite normalement. Vous pouvez trier, filtrer, insérer et supprimer des lignes. Pour "
          "toucher à une colonne calculée, passez par Révision puis Ôter la protection de la feuille, et remettez "
          "la protection ensuite."),
])

page("PAS À PAS", "SAISIR, VALIDER, AFFECTER, CLÔTURER", [
    ("h1", "ÉTAPE 1 · LE SERVICE DEMANDEUR REMPLIT"),
    ("p", "Ouvrez DEMANDES et placez-vous sur la première ligne vide de la zone bleue."),
    ("li", "Saisissez la date de la demande en colonne B. Le numéro apparaît tout seul en colonne A, au format DEM-2026-0001."),
    ("li", "Choisissez votre service en colonne C, puis votre sous-service en colonne D. La liste des sous-services s'adapte au service choisi."),
    ("li", "Renseignez le demandeur, la date et l'heure du besoin, la destination, la priorité, le type de besoin."),
    ("li", "Choisissez le type de véhicule en colonne K, puis répondez à la question de l'attelage en colonne L. Elle ne propose Oui ou Non que pour un tracteur ; pour tout autre type elle propose Sans objet."),
    ("li", "Colonne M, le type de rac. Elle ne propose une vraie liste que si vous avez répondu Oui à l'attelage."),
    ("li", "Colonne N, le nombre de camions. Zéro et vide sont refusés : une demande porte au minimum sur un camion."),
    ("vide", ""),
    ("h1", "ÉTAPE 2 · LE DEMANDEUR VALIDE"),
    ("p", "Deux colonnes grises vous accompagnent. « Demande complète ? » passe au vert dès que tout est rempli. "
          "« Champs manquants » liste nommément ce qui bloque encore, par exemple Destination ; Priorité ; Nb camions (min 1)."),
    ("p", "Tant que la demande est incomplète, la colonne Q ne propose que Non. Complétez ce que la colonne des "
          "champs manquants vous indique, et Oui devient disponible. C'est cette validation qui ouvre le dossier "
          "au Service Matériel."),
    ("vide", ""),
    ("h1", "ÉTAPE 3 · LE SERVICE MATÉRIEL AFFECTE"),
    ("li", "Colonne R, le nombre de camions couverts sur la flotte propre. La saisie est refusée si la demande n'est pas validée."),
    ("li", "Colonne S, l'outil répond tout seul : recours à la sous-traitance nécessaire ou non. La case passe en orange quand la flotte propre ne suffit pas."),
    ("li", "Colonne T, vous tranchez : Oui, Non, En attente ou Sans objet. Cette colonne est bloquée elle aussi tant que la demande n'est pas validée."),
    ("li", "Colonne U, le nombre de camions sous-traités. Deux conditions : demande validée et recours à Oui. Si le recours est refusé, laissez 0. La demande se clôt sur le taux obtenu avec la seule flotte propre."),
    ("li", "Colonnes Y à AE, tout est automatique. Colonne AF, un contrôle vous signale si le nombre de lignes d'affectation ne correspond pas au total déclaré."),
    ("vide", ""),
    ("h1", "ÉTAPE 4 · LE DÉTAIL DES CAMIONS"),
    ("p", "Dans AFFECTATIONS, créez une ligne par camion. Trois camions sur une demande, trois lignes portant le même numéro."),
    ("li", "Colonne A, le numéro de demande. La liste ne propose que les demandes validées par leur demandeur."),
    ("li", "Colonne D, le chrono du véhicule. L'immatriculation, le type et le statut remontent seuls du parc."),
    ("li", "Colonne J, le matricule du chauffeur. Le nom et le téléphone remontent seuls du référentiel."),
    ("li", "Colonnes M et N, pour un chauffeur de sous-traitance qui n'est pas au référentiel. Laissez alors la colonne J vide."),
    ("li", "Colonnes O, P et Q, les accès CIT, ATL et PAA. Trois valeurs : Oui, Non, Accès journalier."),
    ("li", "Colonne S, le contrôle de l'affectation. Il affiche OK en vert, ou la raison exacte du problème en rouge."),
    ("vide", ""),
    ("h1", "ÉTAPE 5 · CLÔTURER L'ACTIVITÉ"),
    ("p", "Quand la mission est terminée, passez la colonne W de DEMANDES à Oui. Les véhicules et les chauffeurs "
          "rattachés à cette demande redeviennent aussitôt disponibles et réapparaissent dans les listes de la "
          "feuille AFFECTATIONS. Sans cette clôture, ils restent engagés et personne ne peut les réaffecter."),
])

page("BLOCAGES", "LES MESSAGES DE BLOCAGE ET COMMENT LES LEVER", [
    ("h1", "IMPOSSIBLE, DÉJÀ AFFECTÉ"),
    ("p", "Vous avez saisi un chrono qui figure déjà sur une ligne d'affectation rattachée à une demande non "
          "clôturée. Un véhicule ne peut pas servir deux missions en même temps. Pour le libérer, retrouvez la "
          "demande en cours et passez sa colonne « Activité clôturée ? » à Oui. Le chrono réapparaît "
          "immédiatement dans la liste."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, STATUT VÉHICULE BLOQUANT"),
    ("p", "Le véhicule porte un statut marqué NON dans la colonne « Affectable ? » de la feuille REFERENTIELS. "
          "Par défaut, En mission, En panne, En maintenance et Immobilisé interdisent l'affectation ; seul "
          "Disponible l'autorise. Deux façons de lever le blocage : corriger le statut du véhicule dans "
          "PARC_CAMIONS, ou changer la règle dans REFERENTIELS si ce statut ne doit plus être bloquant."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, VÉHICULE ABSENT DU PARC"),
    ("p", "Le chrono saisi n'existe pas dans PARC_CAMIONS. Enregistrez-y le véhicule, y compris s'il appartient "
          "à un sous-traitant : c'est la seule façon de garder une trace de ce qui a roulé et de contrôler les "
          "doubles affectations."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, CHAUFFEUR DÉJÀ AFFECTÉ"),
    ("p", "Le contrôle porte d'abord sur le matricule, puis sur le nom et prénoms quand le matricule est vide. "
          "Un chauffeur engagé sur une demande non clôturée ne peut pas être affecté ailleurs. Clôturez "
          "l'activité en cours pour le libérer. Si le message apparaît alors que le chauffeur est bien libre, "
          "vérifiez qu'il n'est pas saisi deux fois sous des orthographes différentes."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE DE VALIDER, DEMANDE INCOMPLÈTE"),
    ("p", "La colonne Q ne propose Oui que lorsque tous les champs obligatoires sont remplis. La colonne "
          "« Champs manquants » vous dit lesquels. Le type de rac n'est exigé que si l'attelage est à Oui."),
    ("vide", ""),
    ("h1", "DEMANDE NON VALIDÉE"),
    ("p", "Vous essayez d'affecter sur une demande que son demandeur n'a pas encore validée. C'est volontaire : "
          "le Service Matériel ne travaille que sur des demandes complètes. Demandez au service concerné de "
          "passer sa colonne Q à Oui."),
    ("vide", ""),
    ("h1", "ÉCART DANS LE CONTRÔLE DES AFFECTATIONS"),
    ("p", "La colonne AF de DEMANDES compare le nombre de lignes saisies dans AFFECTATIONS au total de camions "
          "déclaré. Un écart signale soit une ligne d'affectation oubliée, soit un total mal saisi. C'est le "
          "garde-fou contre les affectations fantômes."),
])

page("LISTES ET RÉFÉRENTIELS", "FAIRE ÉVOLUER LES LISTES", [
    ("h1", "AJOUTER UN SERVICE OU UN SOUS-SERVICE"),
    ("p", "Feuille SCHEMA, colonnes A et B. Une ligne par couple service et sous-service. Ajoutez votre ligne à "
          "la suite des autres, sans laisser de trou, et les listes déroulantes de DEMANDES se mettent à jour "
          "immédiatement. Les colonnes C et D se remplissent seules, ainsi que toute la zone grisée à partir de "
          "la colonne F. Ne touchez ni à l'une ni à l'autre."),
    ("p", "Un service sans sous-service, comme Mission ou Oil & Gaz, prend la valeur Général en colonne B. "
          "L'outil gère jusqu'à douze services et vingt sous-services par service."),
    ("vide", ""),
    ("h1", "AJOUTER UN TYPE DE VÉHICULE"),
    ("p", "Feuille REFERENTIELS, colonne A. Écrivez le libellé à la suite, puis mettez OUI ou NON en colonne B "
          "selon que ce type peut être attelé à une rac. C'est cette colonne qui déclenche la question de "
          "l'attelage dans DEMANDES."),
    ("vide", ""),
    ("h1", "RENDRE UN STATUT DE VÉHICULE BLOQUANT OU NON"),
    ("p", "Colonnes H et I de REFERENTIELS. La colonne H liste les statuts, la colonne I dit si le véhicule "
          "reste affectable. Un statut marqué NON retire aussitôt le véhicule de la liste proposée dans "
          "AFFECTATIONS. Un statut absent du référentiel est considéré comme affectable."),
    ("vide", ""),
    ("h1", "LES AUTRES LISTES"),
    ("p", "Chaque colonne de REFERENTIELS alimente une liste déroulante et s'étend dès que vous ajoutez une "
          "ligne. Types de rac, priorités, types de besoin, modes d'affectation, statuts d'accès, transporteurs, "
          "destinations, validation du recours. La seule règle est de ne pas laisser de ligne vide au milieu "
          "d'une liste, sinon elle s'arrête là."),
    ("p", "Les statuts d'accès sont limités à trois valeurs : Oui, Non, Accès journalier. Aucune date de "
          "validité n'est gérée, ni pour les camions ni pour les chauffeurs."),
    ("vide", ""),
    ("h1", "LES OBJECTIFS DE SATISFACTION"),
    ("p", "Colonnes O et P de REFERENTIELS, sur fond jaune. Une ligne par service avec le taux visé. La DST y "
          "figure à 85 %. Le DASHBOARD reprend ces valeurs, calcule l'écart et affiche Atteint ou Non atteint. "
          "Un service sans objectif n'est simplement pas noté."),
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
    ("p", "Seule la satisfaction globale est plafonnée à 100 %. Les autres taux restent bruts, ce qui permet de "
          "voir une sur-affectation si elle se produit."),
    ("p", "Satisfaction sous-traitance et taux de recours partagent la même formule, puisque tous deux rapportent "
          "les camions sous-traités au nombre demandé. Les deux colonnes sont conservées parce qu'elles ne se "
          "lisent pas de la même façon : l'une mesure ce que la sous-traitance a permis de sauver, l'autre "
          "mesure la dépendance du service à cette sous-traitance."),
    ("vide", ""),
    ("h1", "LE STATUT AUTOMATIQUE"),
    ("li", "Annulée : la colonne V est à Oui. Ce cas passe avant tous les autres."),
    ("li", "Nouvelle : la demande n'est pas encore validée par son demandeur, ou rien n'a été saisi côté Service Matériel."),
    ("li", "En traitement : le dossier est ouvert mais aucun camion n'est affecté, ou le recours attend un arbitrage."),
    ("li", "Affectée : des camions sont affectés et l'arbitrage sur la sous-traitance n'est pas rendu."),
    ("li", "Partiellement satisfaite : des camions sont affectés, le dossier est clos, mais le compte n'y est pas."),
    ("li", "Satisfaite : le total affecté couvre au moins le nombre demandé."),
    ("vide", ""),
    ("h1", "LE CIRCUIT DU RECOURS À LA SOUS-TRAITANCE"),
    ("p", "Quand la flotte propre ne couvre pas la demande, la colonne S bascule sur Oui et se colore. Le Service "
          "Matériel répond en colonne T. Tant que la réponse n'est pas Oui, la colonne U refuse toute valeur "
          "supérieure à zéro. Un refus arrête le circuit : la demande garde le taux obtenu avec la seule flotte "
          "propre et son statut devient Partiellement satisfaite, sans autre intervention."),
])

page("VERS SHAREPOINT", "PRÉPARER LA BASCULE SHAREPOINT, POWER AUTOMATE ET POWER BI", [
    ("h1", "POURQUOI CE FICHIER EST IMPORTABLE"),
    ("li", "Chaque feuille de données a un en-tête unique sur une seule ligne, sans cellule fusionnée."),
    ("li", "Une donnée par colonne, un type par colonne, aucune ligne de sous-total au milieu des données."),
    ("li", "La clé qui relie DEMANDES et AFFECTATIONS est le numéro de demande. Le chrono relie AFFECTATIONS au parc, le matricule relie AFFECTATIONS aux chauffeurs."),
    ("li", "Les listes déroulantes correspondent une à une à de futures colonnes de choix SharePoint."),
    ("li", "Le schéma d'organisation et les référentiels sont isolés dans leurs propres feuilles, donc convertibles en listes SharePoint indépendantes."),
    ("vide", ""),
    ("h1", "LA CIBLE"),
    ("p", "Six listes SharePoint : Demandes, Affectations, Parc camions, Chauffeurs, Schéma d'organisation, "
          "Référentiels. La liste Affectations porte des colonnes de recherche vers Demandes, Parc camions et "
          "Chauffeurs, ce qui remplace les formules de rapprochement actuelles."),
    ("p", "Power Automate prend en charge ce qui est aujourd'hui manuel : notification au Service Matériel dès "
          "qu'une demande est validée, demande d'approbation du recours à la sous-traitance envoyée au bon "
          "responsable, relance sur les activités non clôturées depuis trop longtemps, alerte au demandeur au "
          "changement de statut."),
    ("p", "Power BI remplace la feuille DASHBOARD et ajoute ce qu'Excel fait mal : l'historique, les tendances "
          "mensuelles, le filtrage croisé par service, période, transporteur et chauffeur."),
    ("vide", ""),
    ("h1", "CE QUI DEVRA CHANGER À LA MIGRATION"),
    ("li", "Les colonnes calculées deviennent des colonnes calculées SharePoint ou des champs Power Automate. Les formules Excel ne se transposent pas telles quelles."),
    ("li", "Le numéro de demande sera généré par SharePoint, pas par une formule de position de ligne."),
    ("li", "Les listes en cascade se refont côté Power Apps, avec un filtre sur la liste Schéma d'organisation. La zone technique de la feuille SCHEMA n'a plus lieu d'être."),
    ("li", "La validation par le demandeur et l'arbitrage du recours deviennent de vrais flux d'approbation, avec traçabilité de l'approbateur et horodatage."),
    ("li", "Les contrôles de double affectation se refont en règles côté Power Apps, ce qui permettra un message contextuel plus riche qu'une alerte de validation Excel."),
    ("vide", ""),
    ("h1", "LIMITES DE LA VERSION EXCEL"),
    ("li", "Cinq cents lignes de demandes et cinq cents lignes d'affectations sont préformatées. Au-delà, il faut recopier les formules vers le bas."),
    ("li", "Excel n'autorise qu'une règle de validation par cellule. La liste des chronos ne propose donc que les véhicules libres et affectables, et le message de blocage ne peut pas nommer la cause précise. C'est la colonne « Contrôle de l'affectation » qui le fait."),
    ("li", "Pas de gestion des accès simultanés : deux personnes ne peuvent pas saisir en même temps sans passer par Excel Online ou SharePoint."),
    ("li", "Pas d'historique des modifications, pas de trace de qui a validé ou clôturé quoi."),
])

CHEMIN_GUIDE = os.path.join(RACINE, "AGL_Guide_Utilisateur.xlsx")
gd.save(CHEMIN_GUIDE)
print("Classeur guide ecrit :", CHEMIN_GUIDE)
