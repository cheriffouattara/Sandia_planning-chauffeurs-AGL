# -*- coding: utf-8 -*-
"""
Generateur des classeurs AGL - Gestion des demandes de camions.

Produit :
  - AGL_Gestion_Demandes_Camions.xlsx   (outil operationnel)
  - AGL_Guide_Utilisateur.xlsx          (guide utilisateur, classeur separe)

Version 3 : integration des enseignements de l'application POOL MATERIEL
(maille shift, couts standards et imputation analytique, validation par le
manager, motif de non-satisfaction, reception par le demandeur, soupape de
regularisation, etat justificatif par transporteur).

Relancer avec : python3 scripts/build_workbooks.py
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
# Charte AGL et couleurs de zones
# --------------------------------------------------------------------------
BLEU_AGL, BLEU_CLAIR = "003057", "1B5E8C"
VERT_FONCE, GRIS_ARDO, GRIS_TECH_ENT = "4A7C1F", "5A6B7B", "7A8896"
OCRE_FONCE = "8A6410"

DEM_SAISIE, DEM_CALC = "E8F1F8", "D3E4EF"
SM_SAISIE, SM_CALC = "EDF7E0", "DCEDC6"
REC_SAISIE = "FBF1E0"
RES_CALC, TECH_CALC = "EEF2F6", "DCE3EA"
JAUNE_PARAM, BLANC = "FFF6CC", "FFFFFF"
VERT_PALE, ROUGE_PALE, ORANGE_PALE, GRIS_BORD = "EAF6D9", "FBE3E3", "FDF0DA", "B8C4CF"

POLICE = "Arial"
F_TITRE = Font(name=POLICE, size=14, bold=True, color=BLANC)
F_SOUS = Font(name=POLICE, size=9, italic=True, color="44586B")
F_ENTETE = Font(name=POLICE, size=9, bold=True, color=BLANC)
F_BANDE = Font(name=POLICE, size=10, bold=True, color=BLANC)
F_BLOC = Font(name=POLICE, size=11, bold=True, color=BLANC)
F_CORPS = Font(name=POLICE, size=10, color="1A1A1A")
F_TECH = Font(name=POLICE, size=8, color="7A8896")
F_LABEL = Font(name=POLICE, size=10, bold=True, color="1A1A1A")

FILL_TITRE = PatternFill("solid", fgColor=BLEU_AGL)
FILL_BLOC = PatternFill("solid", fgColor=BLEU_CLAIR)
FILL_PARAM = PatternFill("solid", fgColor=JAUNE_PARAM)
FILL_BLANC = PatternFill("solid", fgColor=BLANC)
FILL_VERTP = PatternFill("solid", fgColor=VERT_PALE)
ROUGE = PatternFill("solid", fgColor=ROUGE_PALE)
ORANGE = PatternFill("solid", fgColor=ORANGE_PALE)
VERT = PatternFill("solid", fgColor=VERT_PALE)

_b = Side(style="thin", color=GRIS_BORD)
BORDURE = Border(left=_b, right=_b, top=_b, bottom=_b)
ALIGN_ENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_L = Alignment(horizontal="left", vertical="center")
LIBRE, VERROU = Protection(locked=False), Protection(locked=True)

LIGNE_BANDE, LIGNE_ENTETE, PREMIERE_LIGNE = 3, 4, 5
NB_LIGNES = int(os.environ.get("AGL_NB_LIGNES", "500"))
DERNIERE_LIGNE = PREMIERE_LIGNE + NB_LIGNES - 1
NB_REF = 100
DERNIERE_REF = PREMIERE_LIGNE + NB_REF - 1
P, F, R = PREMIERE_LIGNE, DERNIERE_LIGNE, DERNIERE_REF
FMT_FCFA = '#,##0 "F";-#,##0 "F";"-"'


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
    ws.row_dimensions[LIGNE_ENTETE].height = 52


def corps(ws, nb_col, style_col, fmt=None, centrees=(), derniere=None):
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


def pl(col):
    return "%s%d:%s%d" % (col, P, col, F)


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
ws_cou = wb.create_sheet("COUTS")
ws_tra = wb.create_sheet("ETAT_TRANSPORTEURS")
ws_dsh = wb.create_sheet("DASHBOARD")


# ==========================================================================
# 1. REFERENTIELS
# ==========================================================================
REF_COLS = [
    ("Type de véhicule", 22), ("Tracteur ?\n(OUI / NON)", 12), ("Type de rac", 17),
    ("Priorité", 13), ("Type de besoin", 19), ("Mode d'affectation", 17),
    ("Statut d'accès", 15), ("Statut du véhicule", 17), ("Affectable ?\n(OUI / NON)", 13),
    ("Transporteur sous-traitant", 25), ("Destination", 19),
    ("Validation du recours", 18), ("Statut de la demande\n(référence)", 19),
    ("Shift", 11), ("Motif de non-satisfaction", 34), ("Catégorie de chauffeur", 22),
    ("Centre de coût", 20),
    ("", 3), ("Service", 19), ("Objectif de satisfaction globale", 23),
]
bandeau(ws_ref, "RÉFÉRENTIELS · listes déroulantes de l'outil", len(REF_COLS),
        "Chaque colonne alimente une liste déroulante et s'étend dès que vous ajoutez une ligne. "
        "Ne laissez pas de ligne vide au milieu d'une liste.")
bande_zone(ws_ref, 1, 17, "LISTES DÉROULANTES · modifiables librement", BLEU_AGL)
bande_zone(ws_ref, 18, 20, "OBJECTIFS", VERT_FONCE)
entetes(ws_ref, REF_COLS, lambda i: VERT_FONCE if i >= 18 else BLEU_AGL)
for r in range(P, R + 1):
    for i in range(1, len(REF_COLS) + 1):
        c = ws_ref.cell(row=r, column=i)
        c.border, c.font, c.alignment, c.protection = BORDURE, F_CORPS, ALIGN_L, LIBRE
        c.fill = FILL_PARAM if i in (19, 20) else FILL_BLANC
        if i == 20:
            c.number_format, c.alignment = "0.0%", ALIGN_C
        if i in (2, 9, 14):
            c.alignment = ALIGN_C

DONNEES_REF = {
    1: ["Benne", "Tracteur 4x2", "Tracteur 6x4", "Rac 20 pieds", "Rac 40 pieds", "VL", "Heliconia"],
    2: ["NON", "OUI", "OUI", "NON", "NON", "NON", "NON"],
    3: ["Rac 20 pieds", "Rac 40 pieds"],
    4: ["Normale", "Urgente", "Critique"],
    5: ["Import", "Export", "Mise à disposition", "Transfert interne", "Autre"],
    6: ["Flotte propre", "Sous-traitance"],
    7: ["Oui", "Non", "Accès journalier"],
    8: ["Disponible", "En mission", "En panne", "En maintenance", "Immobilisé"],
    9: ["OUI", "NON", "NON", "NON", "NON"],
    10: ["Transporteur A (à renommer)"],
    11: ["CIT", "ATL", "PAA", "Vridi", "Yopougon", "Abidjan (autre)", "Intérieur du pays"],
    12: ["Oui", "Non", "En attente", "Sans objet"],
    13: ["Nouvelle", "En traitement", "Affectée", "Partiellement satisfaite", "Satisfaite", "Annulée"],
    14: ["Jour", "Nuit"],
    15: ["Indisponibilité pour entretien ou réparation", "Insuffisance de flotte",
         "Besoin technique non couvert par la flotte AGL", "Recours à la sous-traitance refusé",
         "Véhicule disponible sans chauffeur", "Demande hors délai", "Autre"],
    16: ["Chauffeur AGL", "Chauffeur prestataire", "Chauffeur intérimaire"],
    17: ["CC-À-PARAMÉTRER"],
    19: ["DST"],
}
for col, valeurs in DONNEES_REF.items():
    for k, v in enumerate(valeurs):
        ws_ref.cell(row=P + k, column=col, value=v)
ws_ref.cell(row=P, column=20, value=0.85)

for txt, dy in (
    ("Colonne « Tracteur ? » : OUI uniquement pour les types attelables à une rac.", 2),
    ("Colonne « Affectable ? » : NON interdit l'affectation d'un véhicule portant ce statut.", 3),
    ("Colonne « Centre de coût » : à remplacer par vos vrais centres de coût analytiques. "
     "C'est la clé d'imputation des charges d'utilisation.", 4),
    ("Colonnes jaunes : objectif de satisfaction globale par service, suivi dans le DASHBOARD.", 5)):
    ws_ref.cell(row=R + dy, column=1, value=txt).font = F_SOUS
ws_ref.freeze_panes = "A5"


# ==========================================================================
# 2. COUTS
# ==========================================================================
NB_CAT = 50
DERNIERE_CAT = P + NB_CAT - 1
COU_COLS = [
    ("Type de véhicule\n(auto)", 22), ("Coût standard\nshift Jour", 16), ("Coût standard\nshift Nuit", 16),
    ("", 3),
    ("Catégorie de chauffeur\n(auto)", 22), ("Coût jour ouvré", 16), ("Coût jour férié", 16),
    ("", 3),
    ("Date de jour férié", 16), ("Libellé", 26),
]
bandeau(ws_cou, "COÛTS STANDARDS · base de l'imputation analytique", len(COU_COLS),
        "Les cellules jaunes sont à remplir par le contrôle de gestion. Tant qu'elles sont vides, "
        "les coûts calculés valent zéro et le reste de l'outil fonctionne normalement.")
bande_zone(ws_cou, 1, 3, "COÛT MATÉRIEL PAR SHIFT", BLEU_AGL)
bande_zone(ws_cou, 5, 7, "COÛT MAIN D'ŒUVRE", VERT_FONCE)
bande_zone(ws_cou, 9, 10, "JOURS FÉRIÉS", OCRE_FONCE)
entetes(ws_cou, COU_COLS,
        lambda i: OCRE_FONCE if i >= 9 else (VERT_FONCE if i >= 5 else BLEU_AGL))
for r in range(P, R + 1):
    for i in range(1, len(COU_COLS) + 1):
        c = ws_cou.cell(row=r, column=i)
        c.border, c.font, c.alignment, c.protection = BORDURE, F_CORPS, ALIGN_C, LIBRE
        if i in (1, 5):
            c.fill, c.font, c.protection = PatternFill("solid", fgColor=RES_CALC), F_CORPS, VERROU
            c.alignment = ALIGN_L
        elif i in (2, 3, 6, 7, 9, 10):
            c.fill = FILL_PARAM
        else:
            c.fill = FILL_BLANC
        if i in (2, 3, 6, 7):
            c.number_format = FMT_FCFA
        if i == 9:
            c.number_format = "DD/MM/YYYY"
        if i == 10:
            c.alignment = ALIGN_L

for r in range(P, R + 1):
    ws_cou["A%d" % r] = ('=IF(ROW()-{d}>COUNTIF(REFERENTIELS!$A${p}:$A${q},"?*"),"",'
                         'INDEX(REFERENTIELS!$A${p}:$A${q},ROW()-{d}))'.format(p=P, q=R, d=P - 1))
for r in range(P, DERNIERE_CAT + 1):
    ws_cou["E%d" % r] = ('=IF(ROW()-{d}>COUNTIF(REFERENTIELS!$P${p}:$P${q},"?*"),"",'
                         'INDEX(REFERENTIELS!$P${p}:$P${q},ROW()-{d}))'.format(p=P, q=R, d=P - 1))
for r in range(DERNIERE_CAT + 1, R + 1):
    for i in (5, 6, 7):
        ws_cou.cell(row=r, column=i).fill = FILL_BLANC

ws_cou.cell(row=R + 2, column=1,
            value="Les types de véhicule et les catégories de chauffeur se recopient seuls depuis "
                  "REFERENTIELS. Ajoutez un type là-bas, il apparaît ici, il ne reste qu'à saisir son coût.").font = F_SOUS
ws_cou.cell(row=R + 3, column=1,
            value="Règle d'imputation reprise de l'ancien système : le coût des racs et remorques est porté "
                  "par le tracteur. Laissez donc les lignes Rac à zéro.").font = F_SOUS
ws_cou.freeze_panes = "A5"


# ==========================================================================
# 3. SCHEMA
# ==========================================================================
SCH_COLS = [("Service demandeur", 23), ("Sous-service", 23),
            ("Clé technique (auto)", 18), ("N° service (auto)", 15)]
bandeau(ws_sch, "SCHÉMA D'ORGANISATION · services et sous-services", 36,
        "Modifiez les colonnes A et B. Une ligne ajoutée met à jour les listes déroulantes de DEMANDES. "
        "Ne touchez pas aux colonnes C et D ni à la zone à partir de F.")
bande_zone(ws_sch, 1, 2, "ORGANIGRAMME · à modifier", BLEU_AGL)
bande_zone(ws_sch, 3, 4, "AUTO", GRIS_ARDO)
bande_zone(ws_sch, 6, 36, "ZONE TECHNIQUE · générée automatiquement · ne rien saisir", GRIS_TECH_ENT)
entetes(ws_sch, SCH_COLS, lambda i: GRIS_ARDO if i in (3, 4) else BLEU_AGL)
for r in range(P, R + 1):
    for i in (1, 2, 3, 4):
        c = ws_sch.cell(row=r, column=i)
        c.border, c.font, c.alignment = BORDURE, F_CORPS, ALIGN_L
        if i in (3, 4):
            c.fill, c.font, c.protection = PatternFill("solid", fgColor=TECH_CALC), F_TECH, VERROU
        else:
            c.fill, c.protection = FILL_BLANC, LIBRE

ORGANIGRAMME = [("DST", "Import"), ("DST", "Export"),
                ("Conventionnel", "Import"), ("Conventionnel", "Export"), ("Conventionnel", "TOP"),
                ("Manutention", "MANU Sucre"), ("Manutention", "MANU Cacao"),
                ("Mission", "Général"), ("Oil & Gaz", "Général")]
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
    for j, tete in enumerate(entetes_m):
        ws_sch.cell(row=5, column=col0 + j, value=tete)
        ws_sch.cell(row=6, column=col0 + j, value=compteurs[j])
        for k, v in enumerate(colonnes_valeurs[j]):
            ws_sch.cell(row=7 + k, column=col0 + j, value=v)


def col_ref(lettre):
    return ['=IF(ROW()-6>COUNTIF(REFERENTIELS!${c}${p}:${c}${f},"?*"),"",'
            'INDEX(REFERENTIELS!${c}${p}:${c}${f},ROW()-6))'.format(c=lettre, p=P, f=R)] * NB_SOUS


def nb_ref(lettre):
    return '=MAX(1,COUNTIF(REFERENTIELS!${c}${p}:${c}${f},"?*"))'.format(c=lettre, p=P, f=R)


COL_AT, COL_RC, COL_VD, COL_RE, COL_MO = 19, 22, 26, 29, 32
matrice(COL_AT, ["OUI", "NON"], [["Oui", "Non"], ["Sans objet"]], [2, 1])
matrice(COL_RC, ["Oui", "Non", "Sans objet"],
        [col_ref("C"), ["Sans objet"], ["Sans objet"]], [nb_ref("C"), 1, 1])
matrice(COL_VD, ["OUI", "NON"], [["Oui", "Non"], ["Non"]], [2, 1])
matrice(COL_RE, ["OK", "BLOQUE"],
        [col_ref("L"), ["Demande non validée"]], [nb_ref("L"), 1])
matrice(COL_MO, ["OUI", "NON"],
        [col_ref("O"), ["Sans objet"]], [nb_ref("O"), 1])

for col in range(COL_S0, COL_MO + 2):
    ws_sch.column_dimensions[get_column_letter(col)].width = 14
    for r in range(4, 7 + NB_SOUS):
        c = ws_sch.cell(row=r, column=col)
        c.fill = PatternFill("solid", fgColor=TECH_CALC)
        c.font, c.border, c.alignment, c.protection = F_TECH, BORDURE, ALIGN_C, VERROU

dv_liste(ws_sch, liste_ref("A"), "A%d:A%d" % (P, R), "Service",
         "Vous pouvez saisir librement un nouveau service ici.", style="warning")
ws_sch.freeze_panes = "A5"


# ==========================================================================
# 4. PARC_CAMIONS
# ==========================================================================
PARC_COLS = [
    ("Chrono", 13), ("Immatriculation", 17), ("Type de véhicule", 19),
    ("Accès CIT", 12), ("Accès ATL", 12), ("Accès PAA", 12),
    ("Statut du véhicule", 16), ("Observation", 28),
    ("Affectable ?\n(auto)", 12), ("Engagé\nactuellement ?\n(auto)", 13),
    ("Rang dispo\n(auto)", 11), ("Chronos disponibles\n(auto)", 18),
]
bandeau(ws_par, "PARC CAMIONS · référentiel des véhicules", len(PARC_COLS),
        "Le chrono identifie le véhicule et c'est lui qui se saisit dans AFFECTATIONS. Enregistrez ici "
        "aussi les véhicules de sous-traitance, sinon ils seront refusés à l'affectation.")
bande_zone(ws_par, 1, 8, "PARC · à remplir", BLEU_AGL)
bande_zone(ws_par, 9, 12, "CONTRÔLES AUTOMATIQUES", GRIS_TECH_ENT)
entetes(ws_par, PARC_COLS, lambda i: GRIS_TECH_ENT if i >= 9 else BLEU_AGL)
corps(ws_par, len(PARC_COLS), lambda i: (TECH_CALC, "tech") if i >= 9 else (BLANC, False),
      centrees=(1, 4, 5, 6, 7, 9, 10, 11, 12))
for r in range(P, F + 1):
    ws_par["I%d" % r] = ('=IF($A{r}="","",IF(IFERROR(INDEX(REFERENTIELS!$I${p}:$I${q},'
                         'MATCH($G{r},REFERENTIELS!$H${p}:$H${q},0)),"OUI")="NON","NON","OUI"))'
                         .format(r=r, p=P, q=R))
    ws_par["J%d" % r] = ('=IF($A{r}="","",IF(COUNTIFS(AFFECTATIONS!$E${p}:$E${f},$A{r},'
                         'AFFECTATIONS!$AB${p}:$AB${f},"Non")>0,"OUI","NON"))'.format(r=r, p=P, f=F))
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

dv_liste(ws_par, liste_ref("A"), pl("C"), "Type de véhicule", "Choisissez un type de la feuille REFERENTIELS.")
for col in ("D", "E", "F"):
    dv_liste(ws_par, liste_ref("G"), pl(col), "Accès", "Valeurs autorisées : Oui, Non, Accès journalier.")
    ws_par.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Non"'], fill=ROUGE))
    ws_par.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=ORANGE))
dv_liste(ws_par, liste_ref("H"), pl("G"), "Statut du véhicule",
         "Statut absent ? Ajoutez-le dans REFERENTIELS avec sa valeur « Affectable ? ».")
ws_par.conditional_formatting.add("I%d:J%d" % (P, F), CellIsRule(operator="equal", formula=['"NON"'], fill=ORANGE))
ws_par.freeze_panes = "C5"
ws_par.auto_filter.ref = "A4:H%d" % F


# ==========================================================================
# 5. CHAUFFEURS
# ==========================================================================
CHF_COLS = [
    ("Matricule", 14), ("Nom et prénoms", 28), ("Numéro de téléphone", 18),
    ("Catégorie de chauffeur", 20),
    ("Accès CIT", 12), ("Accès ATL", 12), ("Accès PAA", 12),
    ("Engagé\nactuellement ?\n(auto)", 13), ("Rang dispo\n(auto)", 11),
    ("Matricules disponibles\n(auto)", 19),
]
bandeau(ws_chf, "CHAUFFEURS · référentiel", len(CHF_COLS),
        "Le matricule identifie le chauffeur et se saisit dans AFFECTATIONS. Un chauffeur engagé sur une "
        "demande non clôturée disparaît de la liste jusqu'à la clôture de l'activité.")
bande_zone(ws_chf, 1, 7, "CHAUFFEURS · à remplir", BLEU_AGL)
bande_zone(ws_chf, 8, 10, "CONTRÔLES AUTOMATIQUES", GRIS_TECH_ENT)
entetes(ws_chf, CHF_COLS, lambda i: GRIS_TECH_ENT if i >= 8 else BLEU_AGL)
corps(ws_chf, len(CHF_COLS), lambda i: (TECH_CALC, "tech") if i >= 8 else (BLANC, False),
      centrees=(1, 3, 5, 6, 7, 8, 9, 10))
for r in range(P, F + 1):
    ws_chf["H%d" % r] = ('=IF($A{r}="","",IF(COUNTIFS(AFFECTATIONS!$K${p}:$K${f},$A{r},'
                         'AFFECTATIONS!$AB${p}:$AB${f},"Non")>0,"OUI","NON"))'.format(r=r, p=P, f=F))
    ws_chf["I%d" % r] = ('=IF(AND($A{r}<>"",$H{r}="NON"),MAX($I${e}:I{pr})+1,"")'
                         .format(r=r, e=LIGNE_ENTETE, pr=r - 1))
    ws_chf["J%d" % r] = ('=IFERROR(INDEX($A${p}:$A${f},MATCH(ROW()-{d},$I${p}:$I${f},0)),"")'
                         .format(p=P, f=F, d=P - 1))

EXEMPLES_CHF = [
    ("MAT-1024", "KOUAME Yao Bernard", "07 00 00 00 01", "Chauffeur AGL", "Oui", "Oui", "Accès journalier"),
    ("MAT-1077", "DIABATE Moussa", "07 00 00 00 02", "Chauffeur AGL", "Oui", "Non", "Oui"),
    ("MAT-1132", "ASSAMOI Kouadio Serge", "07 00 00 00 03", "Chauffeur intérimaire", "Oui", "Oui", "Oui"),
]
for k, ligne in enumerate(EXEMPLES_CHF):
    for i, v in enumerate(ligne, start=1):
        ws_chf.cell(row=P + k, column=i, value=v)

dv_liste(ws_chf, liste_ref("P"), pl("D"), "Catégorie de chauffeur",
         "Catégorie absente ? Ajoutez-la dans REFERENTIELS, puis son coût dans COUTS.")
for col in ("E", "F", "G"):
    dv_liste(ws_chf, liste_ref("G"), pl(col), "Accès", "Valeurs autorisées : Oui, Non, Accès journalier.")
    ws_chf.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Non"'], fill=ROUGE))
    ws_chf.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=ORANGE))
ws_chf.conditional_formatting.add(pl("H"), CellIsRule(operator="equal", formula=['"OUI"'], fill=ORANGE))
ws_chf.freeze_panes = "C5"
ws_chf.auto_filter.ref = "A4:G%d" % F


# ==========================================================================
# 6. DEMANDES
# ==========================================================================
DEM_COLS = [
    ("N° de demande\n(auto)", 17), ("Date de la\ndemande", 13), ("Service\ndemandeur", 15),
    ("Sous-service", 14), ("Nom du demandeur", 21), ("Centre de coût", 15),
    ("Date du besoin", 13), ("Shift", 10), ("Nombre\nde shifts", 10),
    ("Destination", 15), ("Priorité", 11), ("Type de besoin", 16),
    ("Type de véhicule\ndemandé", 17), ("Attelage\nrac ?", 11), ("Type de rac", 14),
    ("Camions\ndemandés", 10), ("Coût matériel\nestimé\n(auto)", 15),
    ("Demande\ncomplète ?\n(auto)", 12), ("Champs manquants\n(auto)", 32),
    ("Demande validée\npar le manager ?", 15), ("Nom du valideur", 20), ("Date de\nvalidation", 12),
    ("Camions propres\naffectés", 13), ("Recours sous-traitance\nnécessaire ?\n(auto)", 15),
    ("Recours sous-traitance\nvalidé ?", 15), ("Camions\nsous-traités", 12),
    ("Coût sous-traitance\nfacturé", 16), ("Motif de non-satisfaction", 30),
    ("Demande\nannulée ?", 11), ("Activité\nclôturée ?", 11),
    ("Commentaires du Service Matériel", 30),
    ("Réception\ncontrôlée ?", 12), ("Réception\nconforme ?", 12), ("Observation réception", 28),
    ("Total camions\naffectés", 12), ("Camions non\nsatisfaits", 12),
    ("Satisfaction\nflotte propre", 12), ("Satisfaction\nsous-traitance", 12),
    ("Satisfaction\nglobale", 12), ("Taux de recours\nsous-traitance", 13),
    ("Coût matériel réel\nflotte propre", 16), ("Coût matériel réel\nsous-traitance", 16),
    ("Coût main d'œuvre\nréel", 16), ("Coût réel\ntotal", 16), ("Écart coût\nmatériel", 15),
    ("Statut de la demande", 19), ("Contrôle des affectations", 32),
    ("", 3), ("Tracteur ?", 10), ("Clé rac", 10), ("Lignes aff.", 10),
    ("Clé recours", 10), ("Clé motif", 10), ("Coût unitaire", 12),
    ("Rang validé", 10), ("Demandes validées", 16),
]
Z_DEM, Z_SM, Z_REC, Z_RES = 22, 31, 34, 47
DEM_CALC_DEM = {1, 17, 18, 19}
DEM_CALC_SM = {24}


def style_dem(i):
    if i <= Z_DEM:
        return (DEM_CALC, True) if i in DEM_CALC_DEM else (DEM_SAISIE, False)
    if i <= Z_SM:
        return (SM_CALC, True) if i in DEM_CALC_SM else (SM_SAISIE, False)
    if i <= Z_REC:
        return (REC_SAISIE, False)
    if i <= Z_RES:
        return (RES_CALC, True)
    return (TECH_CALC, "tech")


def entete_dem(i):
    if i <= Z_DEM:
        return BLEU_AGL
    if i <= Z_SM:
        return VERT_FONCE
    if i <= Z_REC:
        return OCRE_FONCE
    if i <= Z_RES:
        return GRIS_ARDO
    return GRIS_TECH_ENT


bandeau(ws_dem, "DEMANDES DE CAMIONS", len(DEM_COLS),
        "Bleu : le service demandeur remplit, son manager valide. Vert : le Service Matériel affecte. "
        "Ocre : le demandeur réceptionne. Gris : calculé. Les affectations ne démarrent qu'après validation.")
bande_zone(ws_dem, 1, Z_DEM, "ZONE DEMANDEUR · saisie du service et validation par son manager", BLEU_AGL)
bande_zone(ws_dem, Z_DEM + 1, Z_SM, "ZONE SERVICE MATÉRIEL · affectation, arbitrage, clôture", VERT_FONCE)
bande_zone(ws_dem, Z_SM + 1, Z_REC, "RÉCEPTION · contrôle par le demandeur", OCRE_FONCE)
bande_zone(ws_dem, Z_REC + 1, Z_RES, "ZONE RÉSULTATS · satisfaction, coûts et contrôles automatiques", GRIS_ARDO)
bande_zone(ws_dem, Z_RES + 1, len(DEM_COLS), "TECHNIQUE", GRIS_TECH_ENT)
entetes(ws_dem, DEM_COLS, entete_dem)

DEM_FMT = {2: "DD/MM/YYYY", 7: "DD/MM/YYYY", 22: "DD/MM/YYYY", 9: "0", 16: "0", 23: "0", 26: "0",
           17: FMT_FCFA, 27: FMT_FCFA, 41: FMT_FCFA, 42: FMT_FCFA, 43: FMT_FCFA,
           44: FMT_FCFA, 45: FMT_FCFA, 54: FMT_FCFA,
           35: "0", 36: "0", 37: "0.0%", 38: "0.0%", 39: "0.0%", 40: "0.0%"}
DEM_CENTRE = ({1, 2, 6, 7, 8, 9, 11, 14, 16, 17, 18, 20, 22, 23, 24, 25, 26, 27, 29, 30, 32, 33}
              | set(range(35, 46)) | set(range(48, len(DEM_COLS) + 1)))
corps(ws_dem, len(DEM_COLS), style_dem, fmt=DEM_FMT, centrees=DEM_CENTRE)

CHAMPS = [("B", "Date demande"), ("C", "Service"), ("D", "Sous-service"), ("E", "Demandeur"),
          ("F", "Centre de coût"), ("G", "Date besoin"), ("H", "Shift"), ("I", "Nombre de shifts"),
          ("J", "Destination"), ("K", "Priorité"), ("L", "Type de besoin"),
          ("M", "Type de véhicule"), ("N", "Attelage rac")]

for r in range(P, F + 1):
    d = dict(r=r, p=P, q=R, f=F, e=LIGNE_ENTETE, pr=r - 1, dec=P - 1)
    ws_dem["A%d" % r] = ('=IF($B{r}="","","DEM-"&TEXT(YEAR($B{r}),"0000")&"-"&TEXT(ROW()-{dec},"0000"))'.format(**d))
    ws_dem["BB%d" % r] = ('=IF(OR($M{r}="",$H{r}=""),0,IFERROR(INDEX(COUTS!$B${p}:$C${q},'
                          'MATCH($M{r},COUTS!$A${p}:$A${q},0),IF($H{r}="Nuit",2,1)),0))'.format(**d))
    ws_dem["Q%d" % r] = '=IF($P{r}="","",$P{r}*$BB{r}*MAX(1,N($I{r})))'.format(**d)
    cond = "".join('$%s%d<>"",' % (c, r) for c, _ in CHAMPS)
    ws_dem["R%d" % r] = ('=IF(AND({c}AND(ISNUMBER($P{r}),$P{r}>=1),OR($N{r}<>"Oui",$O{r}<>"")),"OUI","NON")'
                         .format(c=cond, **d))
    manq = "".join('IF($%s%d="","%s; ","")&' % (c, r, lib) for c, lib in CHAMPS)
    ws_dem["S%d" % r] = ('=IF(COUNTA($B{r}:$P{r})=0,"",IF($R{r}="OUI","",TRIM({m}'
                         'IF(NOT(AND(ISNUMBER($P{r}),$P{r}>=1)),"Nb camions (min 1); ","")&'
                         'IF(AND($N{r}="Oui",$O{r}=""),"Type de rac; ",""))))'.format(m=manq, **d))
    ws_dem["X%d" % r] = '=IF($P{r}="","",IF($W{r}>=$P{r},"Non","Oui"))'.format(**d)
    ws_dem["AI%d" % r] = '=IF($P{r}="","",$W{r}+$Z{r})'.format(**d)
    ws_dem["AJ%d" % r] = '=IF($P{r}="","",MAX(0,$P{r}-$AI{r}))'.format(**d)
    ws_dem["AK%d" % r] = '=IF(OR($P{r}="",$P{r}=0),"",$W{r}/$P{r})'.format(**d)
    ws_dem["AL%d" % r] = '=IF(OR($P{r}="",$P{r}=0),"",$Z{r}/$P{r})'.format(**d)
    ws_dem["AM%d" % r] = '=IF(OR($P{r}="",$P{r}=0),"",MIN(1,($W{r}+$Z{r})/$P{r}))'.format(**d)
    ws_dem["AN%d" % r] = '=IF(OR($P{r}="",$P{r}=0),"",$Z{r}/$P{r})'.format(**d)
    ws_dem["AO%d" % r] = '=IF($P{r}="","",$W{r}*$BB{r}*MAX(1,N($I{r})))'.format(**d)
    ws_dem["AP%d" % r] = ('=IF($P{r}="","",IF($AA{r}<>"",$AA{r},$Z{r}*$BB{r}*MAX(1,N($I{r}))))'.format(**d))
    ws_dem["AQ%d" % r] = ('=IF($A{r}="","",SUMIF(AFFECTATIONS!$A${p}:$A${f},$A{r},'
                          'AFFECTATIONS!$W${p}:$W${f}))'.format(**d))
    ws_dem["AR%d" % r] = '=IF($P{r}="","",$AO{r}+$AP{r}+N($AQ{r}))'.format(**d)
    ws_dem["AS%d" % r] = '=IF($P{r}="","",($AO{r}+$AP{r})-N($Q{r}))'.format(**d)
    ws_dem["AT%d" % r] = (
        '=IF($P{r}="","",IF($AC{r}="Oui","Annulée",IF($T{r}<>"Oui","Nouvelle",'
        'IF(AND($W{r}="",$Z{r}="",$Y{r}=""),"Nouvelle",IF($AI{r}>=$P{r},"Satisfaite",'
        'IF($Y{r}="En attente",IF($AI{r}>0,"Affectée","En traitement"),'
        'IF($AI{r}=0,"En traitement","Partiellement satisfaite")))))))'.format(**d))
    ws_dem["AU%d" % r] = ('=IF($A{r}="","",IF($AY{r}=$AI{r},"OK","Écart : "&$AY{r}&'
                          '" ligne(s) d\'affectation pour "&$AI{r}&" camion(s) déclaré(s)"))'.format(**d))
    ws_dem["AW%d" % r] = ('=IF($M{r}="","NON",IFERROR(INDEX(REFERENTIELS!$B${p}:$B${q},'
                          'MATCH($M{r},REFERENTIELS!$A${p}:$A${q},0)),"NON"))'.format(**d))
    ws_dem["AX%d" % r] = '=IF($N{r}="","Sans objet",$N{r})'.format(**d)
    ws_dem["AY%d" % r] = '=IF($A{r}="","",COUNTIF(AFFECTATIONS!$A${p}:$A${f},$A{r}))'.format(**d)
    ws_dem["AZ%d" % r] = '=IF($T{r}="Oui","OK","BLOQUE")'.format(**d)
    ws_dem["BA%d" % r] = '=IF(AND($P{r}<>"",$AJ{r}>0),"OUI","NON")'.format(**d)
    ws_dem["BC%d" % r] = '=IF(AND($A{r}<>"",$T{r}="Oui"),MAX($BC${e}:BC{pr})+1,"")'.format(**d)
    ws_dem["BD%d" % r] = ('=IFERROR(INDEX($A${p}:$A${f},MATCH(ROW()-{dec},$BC${p}:$BC${f},0)),"")'.format(**d))

SVC = 'OFFSET(SCHEMA!$F$5,0,0,1,MAX(1,COUNTIF(SCHEMA!$F$5:$Q$5,"?*")))'


def casc(anc, c1, c2, cle):
    return ('OFFSET(SCHEMA!${a}$7,0,MATCH(${k}{p},SCHEMA!${c1}$5:${c2}$5,0)-1,'
            'INDEX(SCHEMA!${c1}$6:${c2}$6,MATCH(${k}{p},SCHEMA!${c1}$5:${c2}$5,0)),1)'
            ).format(a=anc, c1=c1, c2=c2, k=cle, p=P)


SOUS = casc("F", "F", "Q", "C")
ATT = casc("S", "S", "T", "AW")
RAC = casc("V", "V", "X", "AX")
VAL = casc("Z", "Z", "AA", "R")
REC = casc("AC", "AC", "AD", "AZ")
MOT = casc("AF", "AF", "AG", "BA")

dv_liste(ws_dem, SVC, pl("C"), "Service demandeur", "Choisissez un service du schéma d'organisation.")
dv_liste(ws_dem, SOUS, pl("D"), "Sous-service",
         "Renseignez d'abord le service demandeur en colonne C.")
dv_liste(ws_dem, liste_ref("Q"), pl("F"), "Centre de coût",
         "Centre de coût absent ? Ajoutez-le dans REFERENTIELS.", style="warning")
dv_liste(ws_dem, liste_ref("N"), pl("H"), "Shift", "Valeurs autorisées : Jour ou Nuit.")
dv_liste(ws_dem, liste_ref("K"), pl("J"), "Destination",
         "Destination absente ? Ajoutez-la dans REFERENTIELS.", style="warning")
dv_liste(ws_dem, liste_ref("D"), pl("K"), "Priorité", "Choisissez une priorité de la feuille REFERENTIELS.")
dv_liste(ws_dem, liste_ref("E"), pl("L"), "Type de besoin", "Choisissez un type de la feuille REFERENTIELS.")
dv_liste(ws_dem, liste_ref("A"), pl("M"), "Type de véhicule", "Choisissez un type de la feuille REFERENTIELS.")
dv_liste(ws_dem, ATT, pl("N"), "Attelage rac",
         "La question ne se pose que pour un tracteur. Renseignez d'abord le type de véhicule.")
dv_liste(ws_dem, RAC, pl("O"), "Type de rac",
         "Renseignez d'abord la colonne « Attelage rac ? ».")
dv_liste(ws_dem, VAL, pl("T"), "Demande incomplète",
         "Impossible de valider : il manque des informations. La colonne « Champs manquants » dit lesquelles.")
dv_liste(ws_dem, REC, pl("Y"), "Demande non validée",
         "La demande doit d'abord être validée par le manager en colonne T.")
dv_liste(ws_dem, MOT, pl("AB"), "Motif attendu",
         "Une demande non satisfaite à 100 % doit porter un motif. Choisissez-le dans la liste, "
         "ou complétez l'affectation pour que la question ne se pose plus.")
for col in ("AC", "AD", "AF", "AG"):
    dv_liste(ws_dem, '"Oui,Non"', pl(col), "Valeur attendue", "Valeurs autorisées : Oui ou Non.")

v = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1", allow_blank=True)
v.errorTitle, v.showErrorMessage = "Valeur attendue", True
v.error = "Saisissez un entier supérieur ou égal à 1."
ws_dem.add_data_validation(v)
v.add(pl("P")); v.add(pl("I"))

dv_perso(ws_dem, '=AND($T{p}="Oui",ISNUMBER($W{p}),$W{p}>=0,$W{p}=INT($W{p}))'.format(p=P), pl("W"),
         "Demande non validée",
         "Aucune affectation tant que la demande n'est pas validée par le manager en colonne T. "
         "Saisissez ensuite un nombre entier positif.")
dv_perso(ws_dem, ('=AND($T{p}="Oui",ISNUMBER($Z{p}),$Z{p}>=0,$Z{p}=INT($Z{p}),'
                  'OR($Y{p}="Oui",$Z{p}=0))').format(p=P), pl("Z"),
         "Recours non validé",
         "Deux conditions : demande validée par le manager, et recours à la sous-traitance à Oui en "
         "colonne Y. Si le recours est refusé, laissez 0.")

rouge, orange, vert = ROUGE, ORANGE, VERT
ws_dem.conditional_formatting.add(pl("R"), CellIsRule(operator="equal", formula=['"NON"'], fill=orange))
ws_dem.conditional_formatting.add(pl("R"), CellIsRule(operator="equal", formula=['"OUI"'], fill=vert))
ws_dem.conditional_formatting.add(pl("S"), FormulaRule(formula=['$S%d<>""' % P], fill=orange))
ws_dem.conditional_formatting.add(pl("T"), CellIsRule(operator="equal", formula=['"Oui"'], fill=vert))
ws_dem.conditional_formatting.add(pl("X"), CellIsRule(operator="equal", formula=['"Oui"'], fill=orange))
ws_dem.conditional_formatting.add(pl("Y"), CellIsRule(operator="equal", formula=['"En attente"'], fill=orange))
ws_dem.conditional_formatting.add(pl("AB"), FormulaRule(formula=['AND($BA%d="OUI",$AB%d="")' % (P, P)], fill=rouge))
ws_dem.conditional_formatting.add(pl("AG"), CellIsRule(operator="equal", formula=['"Non"'], fill=rouge))
ws_dem.conditional_formatting.add(pl("AJ"), CellIsRule(operator="greaterThan", formula=["0"], fill=rouge))
ws_dem.conditional_formatting.add(pl("AM"), CellIsRule(operator="greaterThanOrEqual", formula=["1"], fill=vert))
ws_dem.conditional_formatting.add(pl("AM"), CellIsRule(operator="equal", formula=["0"], fill=rouge))
ws_dem.conditional_formatting.add(pl("AM"), CellIsRule(operator="between", formula=["0.0001", "0.9999"], fill=orange))
ws_dem.conditional_formatting.add(pl("AS"), CellIsRule(operator="greaterThan", formula=["0"], fill=orange))
ws_dem.conditional_formatting.add(pl("AT"), CellIsRule(operator="equal", formula=['"Satisfaite"'], fill=vert))
ws_dem.conditional_formatting.add(pl("AT"), CellIsRule(operator="equal", formula=['"Partiellement satisfaite"'], fill=orange))
ws_dem.conditional_formatting.add(pl("AT"), CellIsRule(operator="equal", formula=['"Annulée"'],
                                  fill=PatternFill("solid", fgColor="E4E7EA")))
ws_dem.conditional_formatting.add(pl("AU"), FormulaRule(formula=['AND($AU%d<>"",$AU%d<>"OK")' % (P, P)], fill=rouge))
ws_dem.conditional_formatting.add(pl("AD"), CellIsRule(operator="equal", formula=['"Oui"'],
                                  fill=PatternFill("solid", fgColor="E4E7EA")))

EXEMPLES_DEM = [
    {2: "2026-08-25", 3: "DST", 4: "Import", 5: "N'GUESSAN Aya", 6: "CC-À-PARAMÉTRER",
     7: "2026-08-26", 8: "Jour", 9: 1, 10: "PAA", 11: "Urgente", 12: "Import",
     13: "Tracteur 6x4", 14: "Oui", 15: "Rac 40 pieds", 16: 2,
     20: "Oui", 21: "KOFFI Adjoua (manager DST)", 22: "2026-08-25",
     23: 1, 25: "Oui", 26: 1, 29: "Non", 30: "Non", 31: "Satisfaite à 100 %, activité en cours",
     32: "Oui", 33: "Oui", 34: "Moyens conformes"},
    {2: "2026-08-25", 3: "Conventionnel", 4: "Export", 5: "TRAORE Salif", 6: "CC-À-PARAMÉTRER",
     7: "2026-08-27", 8: "Nuit", 9: 1, 10: "ATL", 11: "Normale", 12: "Export",
     13: "Benne", 14: "Sans objet", 15: "Sans objet", 16: 4,
     20: "Oui", 21: "BAMBA Yacouba (manager Conventionnel)", 22: "2026-08-26",
     23: 2, 25: "Non", 26: 0, 28: "Recours à la sous-traitance refusé",
     29: "Non", 30: "Oui", 31: "Activité clôturée, moyens libérés",
     32: "Oui", 33: "Oui", 34: "2 camions sur 4 reçus"},
    {2: "2026-08-26", 3: "Manutention", 4: "MANU Cacao", 5: "KONE Fatoumata", 6: "CC-À-PARAMÉTRER",
     7: "2026-08-28", 8: "Jour", 9: 2, 10: "CIT", 11: "Critique", 12: "Mise à disposition",
     13: "VL", 14: "Sans objet", 15: "Sans objet", 16: 3,
     20: "Oui", 21: "YAO Kouassi (manager Manutention)", 22: "2026-08-26",
     23: 0, 25: "En attente", 26: 0, 28: "Insuffisance de flotte",
     29: "Non", 30: "Non", 31: "En attente d'arbitrage sur le recours"},
]
for k, ligne in enumerate(EXEMPLES_DEM):
    for i, val in ligne.items():
        if i in (2, 7, 22):
            val = datetime.datetime.strptime(val, "%Y-%m-%d").date()
        ws_dem.cell(row=P + k, column=i, value=val)

ws_dem.freeze_panes = "C5"
ws_dem.auto_filter.ref = "A4:AU%d" % F
protege(ws_dem)


# ==========================================================================
# 7. AFFECTATIONS
# ==========================================================================
AFF_COLS = [
    ("N° de demande", 16), ("Service demandeur\n(auto)", 16), ("Centre de coût\n(auto)", 14),
    ("Date du besoin\n(auto)", 13), ("Chrono du véhicule", 15), ("Immatriculation\n(auto)", 15),
    ("Type de véhicule\n(auto)", 17), ("Statut du véhicule\n(auto)", 15), ("Shift\n(auto)", 10),
    ("Mode d'affectation", 16),
    ("Matricule chauffeur", 15), ("Nom et prénoms\n(auto)", 24), ("Téléphone\n(auto)", 14),
    ("Catégorie\n(auto)", 17),
    ("Transporteur sous-traitant", 23),
    ("Chauffeur hors référentiel\nnom et prénoms", 24), ("Chauffeur hors référentiel\ntéléphone", 15),
    ("Chauffeur hors référentiel\ncatégorie", 17),
    ("Accès CIT", 12), ("Accès ATL", 12), ("Accès PAA", 12),
    ("Date de saisie", 13), ("Coût main d'œuvre\n(auto)", 16), ("Affectation\nrégularisée ?\n(auto)", 13),
    ("Observation", 26), ("Contrôle de l'affectation", 40),
    ("", 3), ("Activité clôturée ?", 13), ("Chauffeur retenu", 17), ("Catégorie retenue", 15),
    ("Jour férié ?", 11), ("Nombre de shifts", 12), ("Coût matériel ligne", 14),
]
AFF_AUTO = {2, 3, 4, 6, 7, 8, 9, 12, 13, 14, 23, 24}
AFF_TECH_DEB, AFF_CTRL = 27, 26


def style_aff(i):
    if i >= AFF_TECH_DEB:
        return (TECH_CALC, "tech")
    if i == AFF_CTRL:
        return (RES_CALC, True)
    return (SM_CALC, True) if i in AFF_AUTO else (SM_SAISIE, False)


bandeau(ws_aff, "AFFECTATIONS · une ligne par camion affecté", len(AFF_COLS),
        "Vert clair : saisie du Service Matériel. Vert foncé : remonté automatiquement. Une demande peut "
        "porter plusieurs camions et plusieurs chauffeurs, créez autant de lignes.")
bande_zone(ws_aff, 1, 25, "ZONE SERVICE MATÉRIEL · saisie des affectations", VERT_FONCE)
bande_zone(ws_aff, 26, 26, "CONTRÔLE", GRIS_ARDO)
bande_zone(ws_aff, 27, len(AFF_COLS), "TECHNIQUE", GRIS_TECH_ENT)
entetes(ws_aff, AFF_COLS,
        lambda i: GRIS_TECH_ENT if i >= AFF_TECH_DEB else (GRIS_ARDO if i == AFF_CTRL else VERT_FONCE))
corps(ws_aff, len(AFF_COLS), style_aff,
      fmt={4: "DD/MM/YYYY", 22: "DD/MM/YYYY", 23: FMT_FCFA, 33: FMT_FCFA},
      centrees={1, 3, 4, 5, 6, 8, 9, 11, 13, 14, 19, 20, 21, 22, 23, 24, 28, 30, 31, 32, 33})

for r in range(P, F + 1):
    d = dict(r=r, p=P, q=R, f=F)
    for col, src in (("B", "C"), ("C", "F"), ("D", "G"), ("I", "H"), ("AF", "I")):
        ws_aff["%s%d" % (col, r)] = ('=IF($A{r}="","",IFERROR(INDEX(DEMANDES!${s}${p}:${s}${f},'
                                     'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),""))'.format(s=src, **d))
    for col, src in (("F", "B"), ("G", "C"), ("H", "G")):
        ws_aff["%s%d" % (col, r)] = ('=IF($E{r}="","",IFERROR(INDEX(PARC_CAMIONS!${s}${p}:${s}${f},'
                                     'MATCH($E{r},PARC_CAMIONS!$A${p}:$A${f},0)),"Hors parc"))'.format(s=src, **d))
    for col, src in (("L", "B"), ("M", "C"), ("N", "D")):
        ws_aff["%s%d" % (col, r)] = ('=IF($K{r}="","",IFERROR(INDEX(CHAUFFEURS!${s}${p}:${s}${f},'
                                     'MATCH($K{r},CHAUFFEURS!$A${p}:$A${f},0)),"Matricule inconnu"))'
                                     .format(s=src, **d))
    ws_aff["AB%d" % r] = ('=IF($A{r}="","Non",IF(IFERROR(INDEX(DEMANDES!$AD${p}:$AD${f},'
                          'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),"Non")="Oui","Oui","Non"))'.format(**d))
    ws_aff["AC%d" % r] = '=IF($K{r}<>"",$K{r},IF($P{r}<>"",$P{r},""))'.format(**d)
    ws_aff["AD%d" % r] = '=IF($N{r}<>"",$N{r},$R{r})'.format(**d)
    ws_aff["AE%d" % r] = ('=IF($D{r}="","NON",IF(COUNTIF(COUTS!$I${p}:$I${q},$D{r})>0,"OUI","NON"))'.format(**d))
    ws_aff["W%d" % r] = ('=IF($AD{r}="",0,IFERROR(INDEX(COUTS!$F${p}:$G${cat},'
                         'MATCH($AD{r},COUTS!$E${p}:$E${cat},0),IF($AE{r}="OUI",2,1)),0)*MAX(1,N($AF{r})))'
                         .format(cat=DERNIERE_CAT, **d))
    ws_aff["AG%d" % r] = ('=IF($E{r}="",0,IFERROR(INDEX(DEMANDES!$BB${p}:$BB${f},'
                          'MATCH($A{r},DEMANDES!$A${p}:$A${f},0)),0)*MAX(1,N($AF{r})))'.format(**d))
    ws_aff["X%d" % r] = '=IF(OR($V{r}="",$D{r}=""),"",IF($V{r}>$D{r},"Oui","Non"))'.format(**d)
    ws_aff["Z%d" % r] = (
        '=IF($E{r}="","",'
        'IF($F{r}="Hors parc","Impossible, véhicule absent du parc : enregistrez-le dans PARC_CAMIONS",'
        'IF(IFERROR(INDEX(REFERENTIELS!$I${p}:$I${q},MATCH($H{r},REFERENTIELS!$H${p}:$H${q},0)),"OUI")="NON",'
        '"Impossible, statut véhicule bloquant : "&$H{r},'
        'IF(COUNTIFS($E${p}:$E${f},$E{r},$AB${p}:$AB${f},"Non")>1,'
        '"Impossible, déjà affecté sur une demande non clôturée",'
        'IF(AND($AC{r}<>"",COUNTIFS($AC${p}:$AC${f},$AC{r},$AB${p}:$AB${f},"Non")>1),'
        '"Impossible, chauffeur déjà affecté sur une demande non clôturée",'
        'IF($X{r}="Oui","Affectation régularisée après la date du besoin","OK"))))))'.format(**d))

dv_liste(ws_aff, liste_auto("DEMANDES", "BD"), pl("A"), "Demande non validée",
         "Seules les demandes validées par leur manager peuvent recevoir des affectations.")
dv_liste(ws_aff, liste_auto("PARC_CAMIONS", "L"), pl("E"), "Impossible, déjà affecté",
         "Impossible. Ce véhicule est déjà affecté sur une demande non clôturée, ou son statut interdit "
         "l'affectation, ou son chrono n'existe pas au parc. Clôturez l'activité en cours pour le libérer. "
         "La colonne « Contrôle de l'affectation » précise la raison.")
dv_liste(ws_aff, liste_ref("F"), pl("J"), "Mode d'affectation",
         "Valeurs autorisées : Flotte propre ou Sous-traitance.")
dv_liste(ws_aff, liste_auto("CHAUFFEURS", "J"), pl("K"), "Impossible, chauffeur déjà affecté",
         "Impossible. Ce chauffeur est déjà affecté sur une demande non clôturée, ou son matricule n'existe "
         "pas au référentiel. Pour un chauffeur de sous-traitance, laissez cette colonne vide et utilisez "
         "les colonnes « Chauffeur hors référentiel ».")
dv_liste(ws_aff, liste_ref("J"), pl("O"), "Transporteur",
         "Transporteur absent ? Ajoutez-le dans REFERENTIELS.", style="warning")
dv_perso(ws_aff, '=OR($P{p}="",COUNTIFS($P${p}:$P${f},$P{p},$AB${p}:$AB${f},"Non")<=1)'.format(p=P, f=F),
         pl("P"), "Impossible, chauffeur déjà affecté",
         "Ce chauffeur est déjà affecté sur une demande non clôturée. Clôturez l'activité en cours "
         "avant de le réaffecter.")
dv_liste(ws_aff, liste_ref("P"), pl("R"), "Catégorie de chauffeur",
         "Catégorie absente ? Ajoutez-la dans REFERENTIELS, puis son coût dans COUTS.", style="warning")
for col in ("S", "T", "U"):
    dv_liste(ws_aff, liste_ref("G"), pl(col), "Accès", "Valeurs autorisées : Oui, Non, Accès journalier.")
    ws_aff.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Non"'], fill=ROUGE))
    ws_aff.conditional_formatting.add(pl(col), CellIsRule(operator="equal", formula=['"Accès journalier"'], fill=ORANGE))
ws_aff.conditional_formatting.add("F%d:H%d" % (P, F), CellIsRule(operator="equal", formula=['"Hors parc"'], fill=ROUGE))
ws_aff.conditional_formatting.add(pl("L"), CellIsRule(operator="equal", formula=['"Matricule inconnu"'], fill=ROUGE))
ws_aff.conditional_formatting.add(pl("J"), CellIsRule(operator="equal", formula=['"Sous-traitance"'], fill=ORANGE))
ws_aff.conditional_formatting.add(pl("X"), CellIsRule(operator="equal", formula=['"Oui"'], fill=ORANGE))
ws_aff.conditional_formatting.add(pl("Z"), FormulaRule(
    formula=['AND($Z%d<>"",$Z%d<>"OK",LEFT($Z%d,10)="Impossible")' % (P, P, P)], fill=ROUGE))
ws_aff.conditional_formatting.add(pl("Z"), CellIsRule(operator="equal", formula=['"OK"'], fill=VERT))
ws_aff.conditional_formatting.add(pl("Z"), FormulaRule(formula=['LEFT($Z%d,11)="Affectation"' % P], fill=ORANGE))

EXEMPLES_AFF = [
    {1: "DEM-2026-0001", 5: "CH-0142", 10: "Flotte propre", 11: "MAT-1024",
     19: "Oui", 20: "Oui", 21: "Accès journalier", 22: "2026-08-26", 25: "Exemple, à effacer"},
    {1: "DEM-2026-0001", 5: "ST-A-01", 10: "Sous-traitance", 15: "Transporteur A (à renommer)",
     16: "Chauffeur du sous-traitant", 17: "07 00 00 00 09", 18: "Chauffeur prestataire",
     19: "Oui", 20: "Non", 21: "Accès journalier", 22: "2026-08-26",
     25: "Véhicule et chauffeur de sous-traitance"},
    {1: "DEM-2026-0002", 5: "CH-0207", 10: "Flotte propre", 11: "MAT-1077",
     19: "Oui", 20: "Non", 21: "Non", 22: "2026-08-27",
     25: "Demande clôturée : le véhicule est de nouveau disponible"},
    {1: "DEM-2026-0002", 5: "CH-0512", 10: "Flotte propre", 11: "MAT-1132",
     19: "Oui", 20: "Oui", 21: "Oui", 22: "2026-08-29",
     25: "Saisie après la date du besoin : régularisation"},
]
for k, ligne in enumerate(EXEMPLES_AFF):
    for i, val in ligne.items():
        if i == 22:
            val = datetime.datetime.strptime(val, "%Y-%m-%d").date()
        ws_aff.cell(row=P + k, column=i, value=val)

ws_aff.freeze_panes = "B5"
ws_aff.auto_filter.ref = "A4:Z%d" % F
protege(ws_aff)


# ==========================================================================
# 8. ETAT_TRANSPORTEURS
# ==========================================================================
NB_TRA = 50
DERNIERE_TRA = P + NB_TRA - 1
TRA_COLS = [
    ("Transporteur sous-traitant\n(auto)", 30), ("Véhicules engagés", 16),
    ("dont activités non clôturées", 20), ("Coût matériel imputé", 18),
    ("Coût main d'œuvre", 18), ("Coût total", 18),
]
bandeau(ws_tra, "ÉTAT PAR TRANSPORTEUR · pièce justificative de facturation", len(TRA_COLS),
        "Récapitulatif de l'engagement des véhicules de sous-traitance. Il sert de preuve d'utilisation "
        "à joindre à la validation des factures. Le détail s'obtient en filtrant AFFECTATIONS sur le transporteur.")
bande_zone(ws_tra, 1, len(TRA_COLS), "CALCULÉ AUTOMATIQUEMENT · aucune saisie", GRIS_ARDO)
entetes(ws_tra, TRA_COLS, lambda i: GRIS_ARDO)
corps(ws_tra, len(TRA_COLS), lambda i: (RES_CALC, True),
      fmt={2: "0", 3: "0", 4: FMT_FCFA, 5: FMT_FCFA, 6: FMT_FCFA},
      centrees={2, 3, 4, 5, 6}, derniere=DERNIERE_TRA)
for r in range(P, DERNIERE_TRA + 1):
    d = dict(r=r, p=P, q=R, f=F, dec=P - 1)
    ws_tra["A%d" % r] = ('=IF(ROW()-{dec}>COUNTIF(REFERENTIELS!$J${p}:$J${q},"?*"),"",'
                         'INDEX(REFERENTIELS!$J${p}:$J${q},ROW()-{dec}))'.format(**d))
    ws_tra["B%d" % r] = '=IF($A{r}="","",COUNTIF(AFFECTATIONS!$O${p}:$O${f},$A{r}))'.format(**d)
    ws_tra["C%d" % r] = ('=IF($A{r}="","",COUNTIFS(AFFECTATIONS!$O${p}:$O${f},$A{r},'
                         'AFFECTATIONS!$AB${p}:$AB${f},"Non"))'.format(**d))
    ws_tra["D%d" % r] = ('=IF($A{r}="","",SUMIF(AFFECTATIONS!$O${p}:$O${f},$A{r},'
                         'AFFECTATIONS!$AG${p}:$AG${f}))'.format(**d))
    ws_tra["E%d" % r] = ('=IF($A{r}="","",SUMIF(AFFECTATIONS!$O${p}:$O${f},$A{r},'
                         'AFFECTATIONS!$W${p}:$W${f}))'.format(**d))
    ws_tra["F%d" % r] = '=IF($A{r}="","",$D{r}+$E{r})'.format(**d)
ws_tra.cell(row=DERNIERE_TRA + 2, column=1,
            value="Les coûts affichés sont ceux du référentiel interne AGL. Ils servent à objectiver "
                  "l'utilisation, pas à remplacer le montant facturé par le transporteur.").font = F_SOUS
ws_tra.freeze_panes = "A5"


# ==========================================================================
# 9. DASHBOARD
# ==========================================================================
for col, w in {1: 3, 2: 44, 3: 18, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16,
               9: 14, 10: 14, 11: 14, 12: 12, 13: 14, 14: 15, 15: 18}.items():
    ws_dsh.column_dimensions[get_column_letter(col)].width = w
bandeau(ws_dsh, "DASHBOARD · pilotage des demandes de camions", 15,
        "Tout se recalcule à partir des feuilles DEMANDES, AFFECTATIONS et SCHEMA. Aucune saisie ici.")


def bloc(ligne, texte, col_deb=2, col_fin=15):
    ws_dsh.merge_cells(start_row=ligne, start_column=col_deb, end_row=ligne, end_column=col_fin)
    c = ws_dsh.cell(row=ligne, column=col_deb, value=texte)
    c.font, c.fill, c.alignment = F_BLOC, FILL_BLOC, ALIGN_L
    ws_dsh.row_dimensions[ligne].height = 22


def entete_ligne(ligne, libelles, col_deb=2):
    for i, lib in enumerate(libelles):
        c = ws_dsh.cell(row=ligne, column=col_deb + i, value=lib)
        c.font, c.fill, c.alignment, c.border = F_ENTETE, PatternFill("solid", fgColor=BLEU_AGL), ALIGN_ENT, BORDURE
    ws_dsh.row_dimensions[ligne].height = 42


def kpi_bloc(ligne_bloc, titre, entrees, surligne_a_partir_de=None):
    bloc(ligne_bloc, titre, 2, 3)
    entete_ligne(ligne_bloc + 1, ["Indicateur", "Valeur"])
    for k, (lib, formule, nf) in enumerate(entrees):
        r = ligne_bloc + 2 + k
        c = ws_dsh.cell(row=r, column=2, value=lib)
        c.font, c.border, c.alignment = F_LABEL, BORDURE, ALIGN_L
        c.fill = PatternFill("solid", fgColor=RES_CALC)
        c = ws_dsh.cell(row=r, column=3, value=formule.format(p=P, f=F))
        c.font, c.border, c.alignment, c.number_format = F_CORPS, BORDURE, ALIGN_C, nf
        c.fill = (FILL_VERTP if (surligne_a_partir_de is not None and k >= surligne_a_partir_de)
                  else PatternFill("solid", fgColor=RES_CALC))
        ws_dsh.row_dimensions[r].height = 18


kpi_bloc(4, "SYNTHÈSE GLOBALE", [
    ("Nombre total de demandes", '=COUNTIF(DEMANDES!$A${p}:$A${f},"?*")', "0"),
    ("dont demandes validées par le manager", '=COUNTIFS(DEMANDES!$A${p}:$A${f},"?*",DEMANDES!$T${p}:$T${f},"Oui")', "0"),
    ("dont demandes annulées", '=COUNTIF(DEMANDES!$AT${p}:$AT${f},"Annulée")', "0"),
    ("Activités non clôturées", '=COUNTIFS(DEMANDES!$A${p}:$A${f},"?*",DEMANDES!$AD${p}:$AD${f},"<>Oui")', "0"),
    ("Camions demandés", '=SUM(DEMANDES!$P${p}:$P${f})', "0"),
    ("Camions propres affectés", '=SUM(DEMANDES!$W${p}:$W${f})', "0"),
    ("Camions sous-traités", '=SUM(DEMANDES!$Z${p}:$Z${f})', "0"),
    ("Camions affectés", '=SUM(DEMANDES!$AI${p}:$AI${f})', "0"),
    ("Camions non satisfaits", '=SUM(DEMANDES!$AJ${p}:$AJ${f})', "0"),
    ("Taux de satisfaction flotte propre", '=IF($C$10=0,"",$C$11/$C$10)', "0.0%"),
    ("Taux de recours à la sous-traitance", '=IF($C$10=0,"",$C$12/$C$10)', "0.0%"),
    ("Taux de satisfaction globale", '=IF($C$10=0,"",MIN(1,$C$13/$C$10))', "0.0%"),
    ("Lignes d'affectation saisies", '=COUNTIF(AFFECTATIONS!$A${p}:$A${f},"?*")', "0"),
    ("dont saisies après la date du besoin", '=COUNTIF(AFFECTATIONS!$X${p}:$X${f},"Oui")', "0"),
    ("Taux de régularisation", '=IF($C$18=0,"",$C$19/$C$18)', "0.0%"),
], surligne_a_partir_de=9)

ws_dsh.cell(row=22, column=2,
            value="Objectif de satisfaction globale DST : 85 %, paramétrable dans REFERENTIELS. "
                  "Le taux de régularisation mesure la discipline de saisie : plus il monte, moins "
                  "l'affectation est enregistrée au moment où elle se produit.").font = F_SOUS

kpi_bloc(24, "COÛTS ET IMPUTATION", [
    ("Coût matériel estimé", '=SUM(DEMANDES!$Q${p}:$Q${f})', FMT_FCFA),
    ("Coût matériel réel, flotte propre", '=SUM(DEMANDES!$AO${p}:$AO${f})', FMT_FCFA),
    ("Coût matériel réel, sous-traitance", '=SUM(DEMANDES!$AP${p}:$AP${f})', FMT_FCFA),
    ("Coût main d'œuvre réel", '=SUM(DEMANDES!$AQ${p}:$AQ${f})', FMT_FCFA),
    ("Coût réel total", '=SUM(DEMANDES!$AR${p}:$AR${f})', FMT_FCFA),
    ("Écart coût matériel, réel moins estimé", '=($C$27+$C$28)-$C$26', FMT_FCFA),
    ("Part de la sous-traitance dans le coût matériel",
     '=IF(($C$27+$C$28)=0,"",$C$28/($C$27+$C$28))', "0.0%"),
])
ws_dsh.cell(row=33, column=2,
            value="Les coûts restent à zéro tant que la grille de la feuille COUTS n'est pas remplie. "
                  "Le reste du tableau de bord fonctionne indépendamment.").font = F_SOUS

bloc(35, "ANALYSE PAR SERVICE DEMANDEUR")
entete_ligne(36, ["Service demandeur", "Nb de demandes", "Camions demandés", "Camions propres affectés",
                  "Camions sous-traités", "Total camions affectés", "Camions non satisfaits",
                  "Taux satisfaction propre", "Taux de recours sous-traitance", "Taux satisfaction globale",
                  "Objectif", "Écart à l'objectif", "Statut objectif", "Coût réel total"])
NB_SERV_DSH = 12
L1, L2 = 37, 37 + NB_SERV_DSH - 1
for r in range(L1, L2 + 1):
    idx = r - L1 + 1
    d = dict(r=r, p=P, f=F, q=R, i=idx)
    ws_dsh["B%d" % r] = '=IF(INDEX(SCHEMA!$F$5:$Q$5,{i})="","",INDEX(SCHEMA!$F$5:$Q$5,{i}))'.format(**d)
    ws_dsh["C%d" % r] = ('=IF($B{r}="","",COUNTIFS(DEMANDES!$C${p}:$C${f},$B{r},'
                         'DEMANDES!$A${p}:$A${f},"?*"))'.format(**d))
    for col, src in (("D", "P"), ("E", "W"), ("F", "Z"), ("G", "AI"), ("H", "AJ"), ("O", "AR")):
        ws_dsh["%s%d" % (col, r)] = ('=IF($B{r}="","",SUMIF(DEMANDES!$C${p}:$C${f},$B{r},'
                                     'DEMANDES!${s}${p}:${s}${f}))'.format(s=src, **d))
    ws_dsh["I%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",$E{r}/$D{r})'.format(**d)
    ws_dsh["J%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",$F{r}/$D{r})'.format(**d)
    ws_dsh["K%d" % r] = '=IF(OR($B{r}="",$D{r}=0),"",MIN(1,$G{r}/$D{r}))'.format(**d)
    ws_dsh["L%d" % r] = ('=IF($B{r}="","",IFERROR(INDEX(REFERENTIELS!$T${p}:$T${q},'
                         'MATCH($B{r},REFERENTIELS!$S${p}:$S${q},0)),""))'.format(**d))
    ws_dsh["M%d" % r] = '=IF(OR($K{r}="",$L{r}=""),"",$K{r}-$L{r})'.format(**d)
    ws_dsh["N%d" % r] = '=IF(OR($K{r}="",$L{r}=""),"",IF($K{r}>=$L{r},"Atteint","Non atteint"))'.format(**d)
    for i in range(2, 16):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, PatternFill("solid", fgColor=RES_CALC)
        c.alignment = ALIGN_L if i == 2 else ALIGN_C
        c.number_format = ("0" if i in (3, 4, 5, 6, 7, 8)
                           else "0.0%" if i in (9, 10, 11, 12, 13)
                           else FMT_FCFA if i == 15 else "General")
ws_dsh.conditional_formatting.add("N%d:N%d" % (L1, L2), CellIsRule(operator="equal", formula=['"Atteint"'], fill=VERT))
ws_dsh.conditional_formatting.add("N%d:N%d" % (L1, L2), CellIsRule(operator="equal", formula=['"Non atteint"'], fill=ROUGE))
ws_dsh.conditional_formatting.add("M%d:M%d" % (L1, L2), CellIsRule(operator="lessThan", formula=["0"], fill=ROUGE))

bloc(51, "ANALYSE PAR SOUS-SERVICE", 2, 10)
entete_ligne(52, ["Service", "Sous-service", "Nb de demandes", "Camions demandés",
                  "Camions propres affectés", "Camions sous-traités",
                  "Taux satisfaction propre", "Taux satisfaction globale", "Coût réel total"])
L3, L4 = 53, 92
for r in range(L3, L4 + 1):
    d = dict(r=r, p=P, f=F, s=P + (r - L3))
    ws_dsh["B%d" % r] = '=IF(SCHEMA!$A{s}="","",SCHEMA!$A{s})'.format(**d)
    ws_dsh["C%d" % r] = '=IF(SCHEMA!$B{s}="","",SCHEMA!$B{s})'.format(**d)
    ws_dsh["D%d" % r] = ('=IF($C{r}="","",COUNTIFS(DEMANDES!$C${p}:$C${f},$B{r},'
                         'DEMANDES!$D${p}:$D${f},$C{r},DEMANDES!$A${p}:$A${f},"?*"))'.format(**d))
    for col, src in (("E", "P"), ("F", "W"), ("G", "Z"), ("J", "AR")):
        ws_dsh["%s%d" % (col, r)] = ('=IF($C{r}="","",SUMIFS(DEMANDES!${x}${p}:${x}${f},'
                                     'DEMANDES!$C${p}:$C${f},$B{r},DEMANDES!$D${p}:$D${f},$C{r}))'
                                     .format(x=src, **d))
    ws_dsh["H%d" % r] = '=IF(OR($C{r}="",$E{r}=0),"",$F{r}/$E{r})'.format(**d)
    ws_dsh["I%d" % r] = '=IF(OR($C{r}="",$E{r}=0),"",MIN(1,($F{r}+$G{r})/$E{r}))'.format(**d)
    for i in range(2, 11):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, PatternFill("solid", fgColor=RES_CALC)
        c.alignment = ALIGN_L if i in (2, 3) else ALIGN_C
        c.number_format = ("0" if i in (4, 5, 6, 7) else "0.0%" if i in (8, 9)
                           else FMT_FCFA if i == 10 else "General")

bloc(95, "MOTIFS DE NON-SATISFACTION", 2, 5)
entete_ligne(96, ["Motif", "Nb de demandes concernées", "Camions non satisfaits", "Part des camions manquants"])
L5, L6 = 97, 108
for r in range(L5, L6 + 1):
    d = dict(r=r, p=P, f=F, q=R, dec=L5 - 1)
    ws_dsh["B%d" % r] = ('=IF(ROW()-{dec}>COUNTIF(REFERENTIELS!$O${p}:$O${q},"?*"),"",'
                         'INDEX(REFERENTIELS!$O${p}:$O${q},ROW()-{dec}))'.format(**d))
    ws_dsh["C%d" % r] = '=IF($B{r}="","",COUNTIF(DEMANDES!$AB${p}:$AB${f},$B{r}))'.format(**d)
    ws_dsh["D%d" % r] = ('=IF($B{r}="","",SUMIF(DEMANDES!$AB${p}:$AB${f},$B{r},'
                         'DEMANDES!$AJ${p}:$AJ${f}))'.format(**d))
    ws_dsh["E%d" % r] = '=IF(OR($B{r}="",$C$14=0),"",$D{r}/$C$14)'.format(**d)
    for i in range(2, 6):
        c = ws_dsh.cell(row=r, column=i)
        c.border, c.font, c.fill = BORDURE, F_CORPS, PatternFill("solid", fgColor=RES_CALC)
        c.alignment = ALIGN_L if i == 2 else ALIGN_C
        c.number_format = "0" if i in (3, 4) else ("0.0%" if i == 5 else "General")

bloc(111, "COMPARAISON DEMANDES / AFFECTATIONS PAR SERVICE", 2, 15)
NB_G = 8
g1 = BarChart()
g1.type, g1.style, g1.grouping = "col", 10, "clustered"
g1.title = "Camions demandés, affectés en propre et sous-traités"
g1.y_axis.title, g1.height, g1.width = "Nombre de camions", 9.5, 19
g1.add_data(Reference(ws_dsh, min_col=4, max_col=6, min_row=36, max_row=36 + NB_G), titles_from_data=True)
g1.set_categories(Reference(ws_dsh, min_col=2, min_row=37, max_row=36 + NB_G))
ws_dsh.add_chart(g1, "B113")

g2 = BarChart()
g2.type, g2.style, g2.grouping = "col", 10, "clustered"
g2.title = "Taux de satisfaction globale et objectif par service"
g2.y_axis.title, g2.height, g2.width = "Taux", 9.5, 19
g2.add_data(Reference(ws_dsh, min_col=11, max_col=12, min_row=36, max_row=36 + NB_G), titles_from_data=True)
g2.set_categories(Reference(ws_dsh, min_col=2, min_row=37, max_row=36 + NB_G))
ws_dsh.add_chart(g2, "J113")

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
    ws.column_dimensions["B"].width = 122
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
            ws.row_dimensions[r].height = 15 * max(1, (len(texte) // 112) + 1)
            r += 1
    return ws


gd.remove(gd.active)

page("À LIRE D'ABORD", "GUIDE UTILISATEUR · gestion des demandes de camions", [
    ("p", "Ce classeur accompagne le fichier AGL_Gestion_Demandes_Camions.xlsx. Gardez les deux dans le "
          "même dossier sans les fusionner : l'outil doit rester une base de données propre pour pouvoir "
          "basculer vers SharePoint plus tard."),
    ("vide", ""),
    ("h1", "LE CIRCUIT EN CINQ TEMPS"),
    ("p", "Le service demandeur remplit sa demande, son manager la valide. Tant que cette validation n'est "
          "pas donnée, le Service Matériel ne peut rien saisir. Une fois validée, le Service Matériel "
          "affecte ce qu'il peut sur la flotte propre, fait valider ou refuser un recours à la "
          "sous-traitance pour le reliquat, et détaille chaque camion dans AFFECTATIONS. Le demandeur "
          "contrôle la réception. Quand la mission est terminée, le Service Matériel passe l'activité à "
          "clôturée, ce qui libère les véhicules et les chauffeurs."),
    ("vide", ""),
    ("h1", "LE CODE COULEUR"),
    ("li", "Bleu clair : zone du service demandeur. Il remplit, son manager valide."),
    ("li", "Vert clair : zone du Service Matériel. Affectation, arbitrage du recours, clôture."),
    ("li", "Ocre : la réception, contrôlée par le demandeur quand les moyens arrivent."),
    ("li", "Gris clair : calculé automatiquement, satisfaction et coûts. N'écrivez rien dedans."),
    ("li", "Gris foncé à droite : zone technique qui fait tourner les listes et les contrôles."),
    ("li", "Jaune : paramètres. Objectifs de satisfaction, et surtout la grille de coûts."),
    ("vide", ""),
    ("h1", "LES NEUF FEUILLES"),
    ("li", "DEMANDES : une ligne par demande, quel que soit le nombre de camions."),
    ("li", "AFFECTATIONS : une ligne par camion affecté, donc plusieurs chauffeurs possibles par demande."),
    ("li", "PARC_CAMIONS : les véhicules, identifiés par leur chrono. Les véhicules de sous-traitance s'y enregistrent aussi."),
    ("li", "CHAUFFEURS : matricule, nom et prénoms, téléphone, catégorie, accès."),
    ("li", "SCHEMA : l'organigramme services et sous-services, qui pilote les listes en cascade."),
    ("li", "REFERENTIELS : les listes, les statuts bloquants, les motifs, les centres de coût, les objectifs."),
    ("li", "COUTS : la grille de coûts standards et les jours fériés. À remplir par le contrôle de gestion."),
    ("li", "ETAT_TRANSPORTEURS : le récapitulatif par sous-traitant, pièce justificative de facturation."),
    ("li", "DASHBOARD : les indicateurs, les coûts, les motifs et les graphiques. Aucune saisie."),
    ("vide", ""),
    ("h1", "PROTECTION DES FEUILLES"),
    ("p", "DEMANDES et AFFECTATIONS sont protégées sans mot de passe : les colonnes calculées sont "
          "verrouillées, tout le reste s'édite normalement. Vous pouvez trier, filtrer, insérer et "
          "supprimer des lignes. Pour toucher à une colonne calculée, passez par Révision puis Ôter la "
          "protection, et remettez-la ensuite."),
])

page("PAS À PAS", "SAISIR, VALIDER, AFFECTER, RECEVOIR, CLÔTURER", [
    ("h1", "ÉTAPE 1 · LE SERVICE DEMANDEUR REMPLIT"),
    ("li", "Date de la demande en colonne B. Le numéro apparaît seul en colonne A, au format DEM-2026-0001."),
    ("li", "Service en colonne C, puis sous-service en colonne D. La liste des sous-services suit le service choisi."),
    ("li", "Centre de coût en colonne F. C'est la clé d'imputation des charges, ne la laissez pas vide."),
    ("li", "Date du besoin, shift Jour ou Nuit, et nombre de shifts. Le coût se calcule sur ces trois éléments."),
    ("li", "Destination, priorité, type de besoin."),
    ("li", "Type de véhicule, puis la question de l'attelage. Elle ne propose Oui ou Non que pour un tracteur."),
    ("li", "Type de rac, si l'attelage est à Oui."),
    ("li", "Nombre de camions. Zéro et vide sont refusés."),
    ("p", "La colonne Q affiche le coût matériel estimé dès que le type de véhicule, le shift et le nombre "
          "de camions sont renseignés. Le demandeur voit donc ce que sa demande va coûter avant de la soumettre."),
    ("vide", ""),
    ("h1", "ÉTAPE 2 · LE MANAGER VALIDE"),
    ("p", "Deux colonnes grises accompagnent la saisie. « Demande complète ? » passe au vert quand tout est "
          "rempli. « Champs manquants » liste nommément ce qui bloque, par exemple Centre de coût ; Shift ; "
          "Nb camions (min 1)."),
    ("p", "Tant qu'un champ manque, la colonne T ne propose que Non. Le manager renseigne ensuite son nom et "
          "la date de validation. C'est ce Oui qui ouvre le dossier au Service Matériel et fait apparaître la "
          "demande dans la liste de la feuille AFFECTATIONS."),
    ("vide", ""),
    ("h1", "ÉTAPE 3 · LE SERVICE MATÉRIEL AFFECTE"),
    ("li", "Colonne W, les camions couverts sur la flotte propre. Saisie refusée si la demande n'est pas validée."),
    ("li", "Colonne X, l'outil répond seul : recours à la sous-traitance nécessaire ou non."),
    ("li", "Colonne Y, l'arbitrage : Oui, Non, En attente ou Sans objet."),
    ("li", "Colonne Z, les camions sous-traités. Deux conditions : demande validée et recours à Oui."),
    ("li", "Colonne AA, le montant facturé par le transporteur, si vous le connaissez. Il remplace alors le coût standard dans le calcul."),
    ("li", "Colonne AB, le motif de non-satisfaction. Il devient obligatoire dès qu'il manque un camion, et la case rougit tant qu'il n'est pas saisi."),
    ("vide", ""),
    ("h1", "ÉTAPE 4 · LE DÉTAIL DES CAMIONS"),
    ("p", "Dans AFFECTATIONS, une ligne par camion. Trois camions sur une demande, trois lignes portant le même numéro."),
    ("li", "Colonne A, le numéro de demande. La liste ne propose que les demandes validées."),
    ("li", "Colonne E, le chrono du véhicule. Immatriculation, type, statut et shift remontent seuls."),
    ("li", "Colonne K, le matricule du chauffeur. Nom, téléphone et catégorie remontent du référentiel."),
    ("li", "Colonnes P à R, pour un chauffeur de sous-traitance absent du référentiel. Laissez alors la colonne K vide."),
    ("li", "Colonnes S, T et U, les accès CIT, ATL et PAA."),
    ("li", "Colonne V, la date de saisie. C'est elle qui détecte une régularisation."),
    ("li", "Colonne W, le coût de main d'œuvre, calculé sur la catégorie du chauffeur, le nombre de shifts et le fait que le jour soit férié ou non."),
    ("li", "Colonne Z, le contrôle. OK en vert, ou la raison du problème en rouge."),
    ("vide", ""),
    ("h1", "ÉTAPE 5 · RÉCEPTION ET CLÔTURE"),
    ("p", "Les trois colonnes ocre permettent au demandeur de dire si les moyens sont arrivés et s'ils sont "
          "conformes. Un Non passe en rouge et sert de base à une demande de moyens complémentaires."),
    ("p", "Quand la mission est terminée, passez la colonne AD de DEMANDES à Oui. Véhicules et chauffeurs "
          "redeviennent disponibles et réapparaissent dans les listes. Sans cette clôture, ils restent engagés."),
])

page("COÛTS", "REMPLIR LA GRILLE DE COÛTS ET LIRE LES ÉCARTS", [
    ("h1", "CE QU'IL FAUT REMPLIR, UNE FOIS"),
    ("p", "Tout se passe dans la feuille COUTS, sur les cellules jaunes. Trois blocs."),
    ("li", "Coût matériel par shift : une ligne par type de véhicule, un coût pour le shift de jour, un pour le shift de nuit. Les types se recopient seuls depuis REFERENTIELS."),
    ("li", "Coût main d'œuvre : une ligne par catégorie de chauffeur, un coût en jour ouvré, un en jour férié."),
    ("li", "Jours fériés : la date et son libellé. C'est cette liste qui déclenche le tarif férié."),
    ("p", "Tant que la grille est vide, tous les coûts valent zéro et le reste de l'outil fonctionne "
          "normalement. Vous pouvez donc démarrer sans elle et la remplir plus tard."),
    ("vide", ""),
    ("h1", "LA RÈGLE D'IMPUTATION DES RACS"),
    ("p", "Reprise de l'ancien système : le coût des racs et des remorques est porté par le tracteur. "
          "Laissez donc les lignes Rac à zéro dans la grille, sinon le coût sera compté deux fois."),
    ("vide", ""),
    ("h1", "CE QUE L'OUTIL CALCULE"),
    ("code", "Coût matériel estimé  =  camions demandés × coût du type sur le shift × nombre de shifts"),
    ("code", "Coût réel flotte propre  =  camions propres × coût du type sur le shift × nombre de shifts"),
    ("code", "Coût réel sous-traitance  =  montant facturé si renseigné, sinon camions sous-traités × coût standard"),
    ("code", "Coût main d'œuvre  =  somme des lignes d'affectation de la demande"),
    ("code", "Écart coût matériel  =  coût réel matériel − coût estimé"),
    ("vide", ""),
    ("p", "Un écart négatif signifie que la demande a coûté moins que prévu, en général parce qu'elle n'a "
          "pas été satisfaite en totalité. Un écart positif signale une sur-affectation ou une facture de "
          "sous-traitance supérieure au coût standard. C'est ce deuxième cas qui mérite un regard."),
    ("vide", ""),
    ("h1", "L'ÉTAT PAR TRANSPORTEUR"),
    ("p", "La feuille ETAT_TRANSPORTEURS récapitule, pour chaque sous-traitant, le nombre de véhicules "
          "engagés, ceux encore sur des activités non clôturées, et les coûts imputés. Elle sert de pièce "
          "justificative à joindre à la validation de ses factures. Le détail ligne à ligne s'obtient en "
          "filtrant la feuille AFFECTATIONS sur la colonne du transporteur."),
    ("p", "Les montants affichés sont ceux du référentiel interne AGL. Ils objectivent l'utilisation, ils ne "
          "remplacent pas le montant facturé."),
])

page("BLOCAGES", "LES MESSAGES DE BLOCAGE ET COMMENT LES LEVER", [
    ("h1", "IMPOSSIBLE DE VALIDER, DEMANDE INCOMPLÈTE"),
    ("p", "La colonne T ne propose Oui que lorsque tous les champs obligatoires sont remplis. La colonne "
          "« Champs manquants » dit lesquels. Le type de rac n'est exigé que si l'attelage est à Oui."),
    ("vide", ""),
    ("h1", "DEMANDE NON VALIDÉE"),
    ("p", "Vous essayez d'affecter sur une demande que le manager du service n'a pas encore validée. "
          "C'est volontaire : le Service Matériel ne travaille que sur des demandes complètes."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, DÉJÀ AFFECTÉ"),
    ("p", "Le chrono figure déjà sur une ligne d'affectation rattachée à une demande non clôturée. Un "
          "véhicule ne sert pas deux missions à la fois. Retrouvez la demande en cours et passez sa colonne "
          "« Activité clôturée ? » à Oui : le chrono réapparaît immédiatement dans la liste."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, STATUT VÉHICULE BLOQUANT"),
    ("p", "Le véhicule porte un statut marqué NON dans la colonne « Affectable ? » de REFERENTIELS. Par "
          "défaut, seul Disponible autorise l'affectation. Corrigez le statut dans PARC_CAMIONS, ou changez "
          "la règle dans REFERENTIELS."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, VÉHICULE ABSENT DU PARC"),
    ("p", "Le chrono n'existe pas dans PARC_CAMIONS. Enregistrez-y le véhicule, y compris s'il appartient à "
          "un sous-traitant : c'est la seule façon de tracer ce qui a roulé et de contrôler les doubles affectations."),
    ("vide", ""),
    ("h1", "IMPOSSIBLE, CHAUFFEUR DÉJÀ AFFECTÉ"),
    ("p", "Le contrôle porte d'abord sur le matricule, puis sur le nom et prénoms quand le matricule est "
          "vide. Clôturez l'activité en cours pour libérer le chauffeur. Si le message apparaît alors qu'il "
          "est libre, vérifiez qu'il n'est pas saisi deux fois sous des orthographes différentes."),
    ("vide", ""),
    ("h1", "AFFECTATION RÉGULARISÉE APRÈS LA DATE DU BESOIN"),
    ("p", "Ce message n'est pas un blocage, c'est un signalement en orange. Il apparaît quand la date de "
          "saisie est postérieure à la date du besoin. La saisie reste acceptée, et c'est délibéré : "
          "l'application qui a précédé cet outil fermait la saisie dès le shift démarré, les agents ont "
          "cessé d'enregistrer, et un mois entier d'utilisation réelle a été perdu pour le contrôle de "
          "gestion. Mieux vaut une donnée en retard qu'une donnée absente."),
    ("p", "Le tableau de bord suit le taux de régularisation. C'est un indicateur de discipline de saisie : "
          "plus il monte, moins les affectations sont enregistrées au moment où elles se produisent."),
    ("vide", ""),
    ("h1", "MOTIF ATTENDU"),
    ("p", "Dès qu'il manque un camion, la colonne du motif rougit et sa liste s'ouvre. Le motif alimente "
          "l'analyse du tableau de bord : il permet de savoir si l'on manque de flotte, si le matériel est "
          "immobilisé, ou si le besoin technique n'est simplement pas couvert par la flotte AGL."),
    ("vide", ""),
    ("h1", "ÉCART DANS LE CONTRÔLE DES AFFECTATIONS"),
    ("p", "La colonne AU de DEMANDES compare le nombre de lignes saisies dans AFFECTATIONS au total de "
          "camions déclaré. Un écart signale une ligne oubliée ou un total mal saisi."),
])

page("LISTES ET RÉFÉRENTIELS", "FAIRE ÉVOLUER LES LISTES", [
    ("h1", "AJOUTER UN SERVICE OU UN SOUS-SERVICE"),
    ("p", "Feuille SCHEMA, colonnes A et B. Une ligne par couple service et sous-service, à la suite des "
          "autres, sans trou. Les listes déroulantes de DEMANDES se mettent à jour immédiatement. Les "
          "colonnes C et D et toute la zone grisée à partir de F se remplissent seules."),
    ("p", "Un service sans sous-service prend la valeur Général. L'outil gère douze services et vingt "
          "sous-services par service."),
    ("vide", ""),
    ("h1", "AJOUTER UN TYPE DE VÉHICULE"),
    ("p", "Feuille REFERENTIELS, colonne A. Mettez ensuite OUI ou NON en colonne B selon qu'il peut être "
          "attelé à une rac. Le type apparaît aussitôt dans la feuille COUTS, il ne reste qu'à saisir son coût."),
    ("vide", ""),
    ("h1", "RENDRE UN STATUT DE VÉHICULE BLOQUANT OU NON"),
    ("p", "Colonnes H et I de REFERENTIELS. Un statut marqué NON retire le véhicule de la liste proposée "
          "dans AFFECTATIONS. Un statut absent du référentiel est considéré comme affectable."),
    ("vide", ""),
    ("h1", "LES CENTRES DE COÛT ET LES MOTIFS"),
    ("p", "Colonne Q de REFERENTIELS pour les centres de coût : remplacez la valeur d'exemple par vos vrais "
          "centres analytiques, c'est la clé d'imputation. Colonne O pour les motifs de non-satisfaction, "
          "que vous pouvez enrichir selon ce que vous voulez pouvoir analyser."),
    ("vide", ""),
    ("h1", "LES AUTRES LISTES"),
    ("p", "Chaque colonne de REFERENTIELS alimente une liste et s'étend dès que vous ajoutez une ligne. "
          "Types de rac, priorités, types de besoin, modes d'affectation, statuts d'accès, transporteurs, "
          "destinations, shifts, catégories de chauffeur. Ne laissez pas de ligne vide au milieu d'une liste."),
    ("p", "Les statuts d'accès restent limités à trois valeurs : Oui, Non, Accès journalier. Aucune date de "
          "validité n'est gérée."),
    ("vide", ""),
    ("h1", "LES OBJECTIFS DE SATISFACTION"),
    ("p", "Colonnes S et T de REFERENTIELS, sur fond jaune. Une ligne par service avec le taux visé. La DST "
          "y figure à 85 %. Le DASHBOARD calcule l'écart et affiche Atteint ou Non atteint."),
])

page("RÈGLES DE CALCUL", "CE QUE L'OUTIL CALCULE, ET COMMENT", [
    ("h1", "LES SIX FORMULES DE SATISFACTION"),
    ("code", "Total camions affectés  =  propres + sous-traités"),
    ("code", "Camions non satisfaits  =  demandés − affectés, jamais négatif"),
    ("code", "Satisfaction flotte propre  =  propres ÷ demandés"),
    ("code", "Satisfaction sous-traitance  =  sous-traités ÷ demandés"),
    ("code", "Satisfaction globale  =  MIN(100 % ; (propres + sous-traités) ÷ demandés)"),
    ("code", "Taux de recours sous-traitance  =  sous-traités ÷ demandés"),
    ("vide", ""),
    ("p", "Seule la satisfaction globale est plafonnée à 100 %. Les autres taux restent bruts, ce qui permet "
          "de voir une sur-affectation."),
    ("p", "Satisfaction sous-traitance et taux de recours partagent la même formule. Les deux colonnes sont "
          "conservées parce qu'elles ne se lisent pas de la même façon : l'une mesure ce que la "
          "sous-traitance a permis de sauver, l'autre la dépendance du service à cette sous-traitance."),
    ("vide", ""),
    ("h1", "LE STATUT AUTOMATIQUE"),
    ("li", "Annulée : la colonne AC est à Oui. Ce cas passe avant tous les autres."),
    ("li", "Nouvelle : la demande n'est pas encore validée, ou rien n'a été saisi côté Service Matériel."),
    ("li", "En traitement : dossier ouvert, aucun camion affecté, ou recours en attente d'arbitrage."),
    ("li", "Affectée : des camions sont affectés et l'arbitrage n'est pas rendu."),
    ("li", "Partiellement satisfaite : des camions sont affectés, le dossier est clos, le compte n'y est pas."),
    ("li", "Satisfaite : le total affecté couvre au moins le nombre demandé."),
    ("vide", ""),
    ("h1", "LE CIRCUIT DU RECOURS À LA SOUS-TRAITANCE"),
    ("p", "Quand la flotte propre ne couvre pas la demande, la colonne X bascule sur Oui et se colore. Le "
          "Service Matériel répond en colonne Y. Tant que la réponse n'est pas Oui, la colonne Z refuse "
          "toute valeur supérieure à zéro. Un refus arrête le circuit : la demande garde le taux obtenu avec "
          "la seule flotte propre et son statut devient Partiellement satisfaite."),
])

page("VERS SHAREPOINT", "PRÉPARER LA BASCULE SHAREPOINT, POWER AUTOMATE ET POWER BI", [
    ("h1", "POURQUOI CE FICHIER EST IMPORTABLE"),
    ("li", "Un en-tête unique sur une seule ligne, aucune cellule fusionnée dans les données."),
    ("li", "Une donnée par colonne, un type par colonne, aucun sous-total au milieu des données."),
    ("li", "Des clés explicites : le numéro de demande relie DEMANDES et AFFECTATIONS, le chrono relie au parc, le matricule aux chauffeurs, le centre de coût à l'analytique."),
    ("li", "Les listes déroulantes correspondent une à une à de futures colonnes de choix SharePoint."),
    ("vide", ""),
    ("h1", "LA CIBLE"),
    ("p", "Huit listes SharePoint : Demandes, Affectations, Parc camions, Chauffeurs, Schéma "
          "d'organisation, Référentiels, Coûts, Jours fériés. La liste Affectations porte des colonnes de "
          "recherche vers Demandes, Parc camions et Chauffeurs."),
    ("p", "Power Automate prend en charge ce qui est manuel aujourd'hui : notification au Service Matériel "
          "dès qu'une demande est validée, approbation du recours à la sous-traitance envoyée au bon "
          "responsable, relance sur les activités non clôturées, alerte au demandeur au changement de statut."),
    ("p", "Power BI remplace la feuille DASHBOARD et ajoute l'historique, les tendances mensuelles et le "
          "filtrage croisé par service, période, transporteur, centre de coût et motif."),
    ("vide", ""),
    ("h1", "CE QUE L'ANCIENNE APPLICATION NOUS A APPRIS"),
    ("p", "L'application POOL MATÉRIEL portait déjà la maille shift, les coûts standards, l'approbation par "
          "le manager et la fin d'opération qui libère les engins. Elle a cessé d'être utilisée non pour un "
          "défaut technique mais parce que ses règles ont été jugées trop contraignantes sur le terrain. "
          "Les affectations ont arrêté d'être saisies, et les charges sont restées sur le service qui "
          "fournissait les moyens."),
    ("p", "Trois choix de cet outil en découlent directement. La saisie tardive reste possible et se "
          "signale au lieu d'être refusée. Le taux de régularisation mesure la discipline plutôt que de la "
          "contraindre. Et la grille de coûts peut rester vide sans empêcher l'outil de fonctionner, pour "
          "que la mise en route ne dépende pas d'un chantier de contrôle de gestion."),
    ("vide", ""),
    ("h1", "LIMITES CONNUES"),
    ("li", "Cinq cents lignes de demandes et cinq cents lignes d'affectations sont préformatées. Au-delà, il faut recopier les formules vers le bas."),
    ("li", "Une demande porte un seul type de véhicule. Un besoin mixte tracteur et rac se saisit avec l'attelage ; deux types réellement différents demandent deux lignes de demande."),
    ("li", "Excel n'accepte qu'une règle de validation par cellule. La liste des chronos ne propose que les véhicules libres, et le message de refus ne nomme pas la cause précise. La colonne de contrôle s'en charge."),
    ("li", "La disponibilité d'un véhicule se gère par la clôture d'activité, pas par le shift. Un véhicule reste engagé jusqu'à ce que quelqu'un clôture, même si le shift est terminé."),
    ("li", "Pas de saisie simultanée à plusieurs sans Excel Online ou SharePoint, pas d'historique des modifications."),
])

CHEMIN_GUIDE = os.path.join(RACINE, "AGL_Guide_Utilisateur.xlsx")
gd.save(CHEMIN_GUIDE)
print("Classeur guide ecrit :", CHEMIN_GUIDE)
