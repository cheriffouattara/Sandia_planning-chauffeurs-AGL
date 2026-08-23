# -*- coding: utf-8 -*-
"""
Génère le fichier Excel de suivi des projets (AGL / Sandia - planning chauffeurs).
Sortie : Suivi_Projets.xlsx
"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule
from openpyxl.comments import Comment

OUT = "Suivi_Projets.xlsx"
FONT = "Arial"

# ---------------------------------------------------------------- palette (tons clairs)
C_TITRE      = "1F4E79"
C_HEAD       = "D6E4F0"
C_HEAD_TXT   = "1F4E79"
C_BAND       = "F4F8FC"
C_WHITE      = "FFFFFF"
C_KPI        = "EAF3FB"
C_KPI_BRD    = "B7D0E8"

C_VERT       = "DFF3E3"; C_VERT_TXT   = "1E6B33"
C_BLEU       = "DCEBFA"; C_BLEU_TXT   = "1F4E79"
C_ORANGE     = "FDEBD3"; C_ORANGE_TXT = "9C5A11"
C_ROUGE      = "FBDDDD"; C_ROUGE_TXT  = "9C1F1F"
C_GRIS       = "EDEDED"; C_GRIS_TXT   = "595959"
C_JAUNE      = "FFF6D6"; C_JAUNE_TXT  = "7F6000"

THIN = Side(style="thin", color="BFCEDD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
def fill(c): return PatternFill("solid", fgColor=c)

STATUTS   = ["Non démarré", "En cours", "En attente", "Terminé"]
PRIORITES = ["Haute", "Moyenne", "Basse"]

D = dt.date
# (Projet, Tâche, Livrable attendu, Interlocuteur, Priorité, ETA)
T = [
 ("Plateforme SEBEYA","Envoyer la liste des flottes et chauffeurs à Herman","Liste flottes + chauffeurs transmise (mail)","Herman","Haute",D(2026,8,26)),
 ("Plateforme SEBEYA","Rédiger et envoyer le mail de demande d'évolutions à Herman","Mail de demande d'options envoyé","Herman","Haute",D(2026,8,28)),
 ("Plateforme SEBEYA","Option : accès CIT / ATL pour les chauffeurs et les camions","Option livrée et testée sur la plateforme","Herman / SEBEYA","Haute",D(2026,9,30)),
 ("Plateforme SEBEYA","Option : téléchargement en masse","Export de masse disponible","Herman / SEBEYA","Moyenne",D(2026,9,30)),
 ("Plateforme SEBEYA","Option : ajout de filtres","Filtres disponibles sur les listes","Herman / SEBEYA","Moyenne",D(2026,9,30)),
 ("Plateforme SEBEYA","Option : dates d'expiration des différents documents","Champ date d'expiration + alerte par document","Herman / SEBEYA","Haute",D(2026,9,30)),

 ("Plateforme Renault","Créer les camions","100 % du parc créé dans la plateforme","—","Haute",D(2026,9,5)),
 ("Plateforme Renault","Créer les chauffeurs","100 % des chauffeurs créés dans la plateforme","—","Haute",D(2026,9,12)),
 ("Plateforme Renault","Maîtriser la plateforme et relever les anomalies","Note de prise en main + liste d'anomalies","—","Moyenne",D(2026,9,26)),

 ("Plateforme Photon","Créer les camions","100 % du parc créé dans la plateforme","—","Haute",D(2026,9,5)),
 ("Plateforme Photon","Créer les chauffeurs","100 % des chauffeurs créés dans la plateforme","—","Haute",D(2026,9,12)),
 ("Plateforme Photon","Maîtriser la plateforme et relever les anomalies","Note de prise en main + liste d'anomalies","—","Moyenne",D(2026,9,26)),

 ("Fichier de suivi de projet","Mettre en place le fichier de suivi et le tenir à jour","Fichier Excel de suivi opérationnel","—","Haute",D(2026,8,24)),

 ("Tableau du bureau matériel","Ajouter les chauffeurs ayant accès ou non, selon les affectations","Tableau complété avec la colonne accès","Chargés matériel","Haute",D(2026,9,2)),
 ("Tableau du bureau matériel","Différencier les statuts par des couleurs","Code couleur + légende appliqués","Chargés matériel","Moyenne",D(2026,9,4)),

 ("Rapport standardisé des opérations","Concevoir et diffuser le rapport standardisé des opérations","Modèle de rapport validé et diffusé","Opérations","Haute",D(2026,9,19)),

 ("Guide géolocalisation ATCD","Rédiger l'essentiel du guide d'utilisation","Guide utilisateur v1 (essentiel)","ATCD","Moyenne",D(2026,9,16)),

 ("Tableau de bord","Remplir et revoir les différents points","Tableau de bord à jour et revu","—","Haute",D(2026,9,9)),

 ("Power BI","Découvrir Power BI et identifier comment exploiter les données","Note de cadrage + maquette de rapport","—","Basse",D(2026,10,17)),

 ("Classement physique des clés","Vérifier le classement avec les chargés opérationnels","Classement vérifié et validé","Chargés opérationnels","Moyenne",D(2026,9,11)),

 ("Fiche d'audit – Camions","Élaborer la fiche d'audit camions","Fiche d'audit v1","—","Haute",D(2026,9,10)),
 ("Fiche d'audit – Camions","Élaborer la fiche explicative de la fiche d'audit","Notice explicative v1","—","Moyenne",D(2026,9,17)),

 ("Équipement des chargés matériels","Définir la méthode de mesure de l'équipement","Indicateur de mesure défini","Chargés matériel","Moyenne",D(2026,9,25)),

 ("Cahier des charges géolocalisation","Lire le cahier des charges et transmettre les retours","Retours formalisés et transmis","—","Haute",D(2026,9,3)),

 ("ATCD – Moustapha","Répondre au mail ATCD de Moustapha","Réponse envoyée","Moustapha","Haute",D(2026,8,25)),
 ("ATCD – Moustapha","Lire et analyser le fichier de permis à points","Synthèse d'analyse du fichier","Moustapha","Haute",D(2026,9,1)),
 ("ATCD – Moustapha","Déterminer la fréquence de renouvellement des points d'un chauffeur","Règle de renouvellement documentée","Moustapha","Moyenne",D(2026,9,8)),

 ("Transfert GEMACI / DST","Organiser la gestion des camions en panne dans le transfert","Procédure de gestion des camions en panne","GEMACI / DST","Haute",D(2026,9,15)),

 ("Classement des chauffeurs","Définir la méthode de classement","Méthode de classement documentée","—","Haute",D(2026,9,8)),
 ("Classement des chauffeurs","Élaborer une proposition de classement","Proposition présentée","—","Haute",D(2026,9,18)),
 ("Classement des chauffeurs","Définir et mesurer la productivité des chauffeurs","Indicateurs de productivité calculés","—","Moyenne",D(2026,10,2)),
 ("Classement des chauffeurs","Mettre en œuvre le classement","Classement en production","—","Moyenne",D(2026,10,23)),

 ("Fichier de num","Renseigner le fichier quotidiennement","Fichier renseigné chaque jour ouvré","—","Haute",D(2026,12,31)),

 ("CIT","Constituer le dossier des chauffeurs","Dossiers chauffeurs complets","CIT","Haute",D(2026,8,31)),
 ("CIT","Soumettre les dossiers des chauffeurs","Dossiers déposés auprès du CIT","CIT","Haute",D(2026,9,4)),
 ("CIT","Relancer le mail précédent","Relance envoyée + accusé de réception","CIT","Haute",D(2026,8,26)),
 ("CIT","Envoyer à Fati la demande sur les camions ayant accès au terminal CIT","Mail envoyé à Fati + liste des camions","Fati","Haute",D(2026,8,27)),

 ("Plateforme de géolocalisation","Maîtriser la plateforme de géolocalisation","Prise en main effective + points d'attention","—","Moyenne",D(2026,10,10)),
]

RESP = "Cheriff"
HEADERS = ["ID","Projet","Tâche","Livrable attendu","Responsable","Interlocuteur",
           "Priorité","Statut","% Avancement","Date de début","ETA (échéance)",
           "Jours restants","Alerte","Commentaires"]
WIDTHS  = [6,28,52,40,14,20,12,15,14,14,15,14,18,34]

wb = Workbook()

# ================================================================ 1. SUIVI DES TÂCHES
ws = wb.active
ws.title = "Suivi des tâches"
SH = "'Suivi des tâches'"

ws["A1"] = "SUIVI DES TÂCHES — PORTEFEUILLE PROJETS"
ws["A1"].font = Font(name=FONT, size=15, bold=True, color=C_TITRE)
ws["A2"] = ("Saisir uniquement les cellules à fond jaune clair (Statut, % Avancement, Dates, Commentaires). "
            "Les colonnes « Jours restants » et « Alerte » sont calculées automatiquement.")
ws["A2"].font = Font(name=FONT, size=9, italic=True, color=C_GRIS_TXT)
ws.merge_cells("A1:N1"); ws.merge_cells("A2:N2")
ws.row_dimensions[1].height = 24
ws.row_dimensions[2].height = 16

HR = 4
for i, h in enumerate(HEADERS, start=1):
    c = ws.cell(row=HR, column=i, value=h)
    c.font = Font(name=FONT, size=10, bold=True, color=C_HEAD_TXT)
    c.fill = fill(C_HEAD)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
ws.row_dimensions[HR].height = 30

FIRST = HR + 1
LAST = FIRST + len(T) - 1

for n, (proj, tache, livr, inter, prio, eta) in enumerate(T):
    r = FIRST + n
    band = C_BAND if n % 2 else C_WHITE
    for i, v in enumerate([n + 1, proj, tache, livr, RESP, inter, prio, "Non démarré", 0, None, eta], start=1):
        c = ws.cell(row=r, column=i, value=v)
        c.font = Font(name=FONT, size=10)
        c.fill = fill(band)
        c.border = BORDER
        c.alignment = Alignment(vertical="center", wrap_text=(i in (3, 4, 6)))
    for col in (8, 9, 10, 11, 14):
        ws.cell(row=r, column=col).fill = fill(C_JAUNE)
    for col in (1, 7, 8, 9, 10, 11):
        ws.cell(row=r, column=col).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=r, column=9).number_format = "0%"
    ws.cell(row=r, column=10).number_format = "DD/MM/YYYY"
    ws.cell(row=r, column=11).number_format = "DD/MM/YYYY"

    cl = ws.cell(row=r, column=12, value=f'=IF(K{r}="","",IF(H{r}="Terminé","—",K{r}-TODAY()))')
    cl.number_format = "0"
    cm = ws.cell(row=r, column=13, value=(
        f'=IF(H{r}="Terminé","Terminé",IF(K{r}="","",'
        f'IF(K{r}-TODAY()<0,"En retard",IF(K{r}-TODAY()<=7,"Échéance proche","Dans les temps"))))'))
    for c in (cl, cm):
        c.font = Font(name=FONT, size=10, bold=True)
        c.fill = fill(band); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r].height = 28

# ce fichier de suivi est livré
row_suivi = FIRST + [t[0] for t in T].index("Fichier de suivi de projet")
ws.cell(row=row_suivi, column=8, value="Terminé")
ws.cell(row=row_suivi, column=9, value=1)
ws.cell(row=row_suivi, column=10, value=D(2026, 8, 23))
ws.cell(row=row_suivi, column=14, value="Fichier créé. À tenir à jour à chaque point d'avancement.")

TR = LAST + 1
ws.cell(row=TR, column=1, value="TOTAL")
ws.merge_cells(start_row=TR, start_column=1, end_row=TR, end_column=8)
ws.cell(row=TR, column=9, value=f"=AVERAGE(I{FIRST}:I{LAST})").number_format = "0%"
ws.cell(row=TR, column=12, value=f'=COUNTIF(M{FIRST}:M{LAST},"En retard")&" en retard"')
for i in range(1, 15):
    c = ws.cell(row=TR, column=i)
    c.font = Font(name=FONT, size=10, bold=True, color=C_HEAD_TXT)
    c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")
ws.cell(row=TR, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws.row_dimensions[TR].height = 22

for i, w in enumerate(WIDTHS, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = f"C{FIRST}"
ws.auto_filter.ref = f"A{HR}:N{LAST}"
ws.sheet_view.showGridLines = False

ws.cell(row=HR, column=11).comment = Comment(
    "ETA = date d'échéance cible. Les dates pré-remplies sont une PROPOSITION de planning "
    "construite à partir de la seule liste de tâches fournie ; elles ne proviennent d'aucune "
    "source externe et doivent être validées puis ajustées.", "Suivi projets", height=120, width=300)
ws.cell(row=HR, column=9).comment = Comment(
    "Taux d'accomplissement de la tâche. Saisir une valeur entre 0 % et 100 %.",
    "Suivi projets", height=70, width=240)

# --- mises en forme conditionnelles
for val, bg, fg in [("Terminé", C_VERT, C_VERT_TXT), ("En cours", C_BLEU, C_BLEU_TXT),
                    ("En attente", C_ORANGE, C_ORANGE_TXT), ("Non démarré", C_GRIS, C_GRIS_TXT)]:
    ws.conditional_formatting.add(f"H{FIRST}:H{LAST}", CellIsRule(
        operator="equal", formula=[f'"{val}"'], fill=fill(bg),
        font=Font(name=FONT, size=10, bold=True, color=fg)))
for val, bg, fg in [("Haute", C_ROUGE, C_ROUGE_TXT), ("Moyenne", C_JAUNE, C_JAUNE_TXT),
                    ("Basse", C_VERT, C_VERT_TXT)]:
    ws.conditional_formatting.add(f"G{FIRST}:G{LAST}", CellIsRule(
        operator="equal", formula=[f'"{val}"'], fill=fill(bg),
        font=Font(name=FONT, size=10, bold=True, color=fg)))
for val, bg, fg in [("En retard", C_ROUGE, C_ROUGE_TXT), ("Échéance proche", C_ORANGE, C_ORANGE_TXT),
                    ("Dans les temps", C_VERT, C_VERT_TXT), ("Terminé", C_GRIS, C_GRIS_TXT)]:
    ws.conditional_formatting.add(f"M{FIRST}:M{LAST}", CellIsRule(
        operator="equal", formula=[f'"{val}"'], fill=fill(bg),
        font=Font(name=FONT, size=10, bold=True, color=fg)))
ws.conditional_formatting.add(f"I{FIRST}:I{LAST}",
    DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1,
                color="9DC3E6", showValue=True, minLength=None, maxLength=None))
ws.conditional_formatting.add(f"L{FIRST}:L{LAST}", CellIsRule(
    operator="lessThan", formula=["0"], font=Font(name=FONT, size=10, bold=True, color=C_ROUGE_TXT)))
ws.conditional_formatting.add(f"A{FIRST}:G{LAST}", FormulaRule(
    formula=[f'$H{FIRST}="Terminé"'], fill=fill(C_VERT),
    font=Font(name=FONT, size=10, color=C_VERT_TXT)))

# --- listes déroulantes
dv_s = DataValidation(type="list", formula1='"' + ",".join(STATUTS) + '"', allow_blank=True)
dv_p = DataValidation(type="list", formula1='"' + ",".join(PRIORITES) + '"', allow_blank=True)
dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                        allow_blank=True, showErrorMessage=True, errorTitle="Valeur invalide",
                        error="Saisir un taux compris entre 0 % et 100 %.")
for d in (dv_s, dv_p, dv_pct):
    ws.add_data_validation(d)
dv_s.add(f"H{FIRST}:H{LAST}")
dv_p.add(f"G{FIRST}:G{LAST}")
dv_pct.add(f"I{FIRST}:I{LAST}")

# ================================================================ 2. TABLEAU DE BORD
db = wb.create_sheet("Tableau de bord", 0)
db.sheet_view.showGridLines = False
db["B2"] = "TABLEAU DE BORD — SUIVI DES PROJETS"
db["B2"].font = Font(name=FONT, size=18, bold=True, color=C_TITRE)
db["B3"] = '="Mise à jour automatique — date du jour : "&TEXT(TODAY(),"DD/MM/YYYY")'
db["B3"].font = Font(name=FONT, size=9, italic=True, color=C_GRIS_TXT)

KPI = [
    ("Tâches totales",     f"=COUNTA({SH}!C{FIRST}:C{LAST})", "0", C_KPI),
    ("Terminées",          f'=COUNTIF({SH}!H{FIRST}:H{LAST},"Terminé")', "0", C_VERT),
    ("En cours",           f'=COUNTIF({SH}!H{FIRST}:H{LAST},"En cours")', "0", C_BLEU),
    ("Non démarrées",      f'=COUNTIF({SH}!H{FIRST}:H{LAST},"Non démarré")', "0", C_GRIS),
    ("En retard",          f'=COUNTIF({SH}!M{FIRST}:M{LAST},"En retard")', "0", C_ROUGE),
    ("Avancement global",  f"=AVERAGE({SH}!I{FIRST}:I{LAST})", "0%", C_KPI),
]
for i, (lab, f, fmt, bg) in enumerate(KPI):
    col = 2 + i * 2
    l1, l2 = get_column_letter(col), get_column_letter(col + 1)
    db.merge_cells(f"{l1}5:{l2}5"); db.merge_cells(f"{l1}6:{l2}7")
    cl = db[f"{l1}5"]; cl.value = lab
    cl.font = Font(name=FONT, size=9, bold=True, color=C_HEAD_TXT)
    cl.alignment = Alignment(horizontal="center", vertical="center")
    cv = db[f"{l1}6"]; cv.value = f
    cv.font = Font(name=FONT, size=20, bold=True, color=C_TITRE)
    cv.number_format = fmt
    cv.alignment = Alignment(horizontal="center", vertical="center")
    for rr in (5, 6, 7):
        for cc in (col, col + 1):
            cel = db.cell(row=rr, column=cc)
            cel.fill = fill(bg)
            cel.border = Border(left=Side("thin", color=C_KPI_BRD), right=Side("thin", color=C_KPI_BRD),
                                top=Side("thin", color=C_KPI_BRD), bottom=Side("thin", color=C_KPI_BRD))
db.row_dimensions[5].height = 18
db.row_dimensions[6].height = 28
db.row_dimensions[7].height = 12

PROJETS = []
for t in T:
    if t[0] not in PROJETS:
        PROJETS.append(t[0])

PH = ["Projet", "Nb tâches", "Terminées", "En cours", "Non démarrées", "En retard",
      "% Avancement", "Prochaine échéance", "Statut projet"]
PW = [34, 11, 11, 11, 14, 11, 14, 19, 16]
HR2 = 10
db["B9"] = "AVANCEMENT PAR PROJET"
db["B9"].font = Font(name=FONT, size=12, bold=True, color=C_TITRE)
for i, h in enumerate(PH):
    c = db.cell(row=HR2, column=2 + i, value=h)
    c.font = Font(name=FONT, size=10, bold=True, color=C_HEAD_TXT)
    c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
db.row_dimensions[HR2].height = 30

P1 = HR2 + 1
for n, p in enumerate(PROJETS):
    r = P1 + n
    band = C_BAND if n % 2 else C_WHITE
    k = f"$B{r}"
    db.cell(row=r, column=2, value=p)
    db.cell(row=r, column=3, value=f"=COUNTIF({SH}!$B${FIRST}:$B${LAST},{k})")
    db.cell(row=r, column=4, value=f'=COUNTIFS({SH}!$B${FIRST}:$B${LAST},{k},{SH}!$H${FIRST}:$H${LAST},"Terminé")')
    db.cell(row=r, column=5, value=f'=COUNTIFS({SH}!$B${FIRST}:$B${LAST},{k},{SH}!$H${FIRST}:$H${LAST},"En cours")')
    db.cell(row=r, column=6, value=f'=COUNTIFS({SH}!$B${FIRST}:$B${LAST},{k},{SH}!$H${FIRST}:$H${LAST},"Non démarré")')
    db.cell(row=r, column=7, value=f'=COUNTIFS({SH}!$B${FIRST}:$B${LAST},{k},{SH}!$M${FIRST}:$M${LAST},"En retard")')
    db.cell(row=r, column=8, value=f"=IFERROR(AVERAGEIF({SH}!$B${FIRST}:$B${LAST},{k},{SH}!$I${FIRST}:$I${LAST}),0)")
    db.cell(row=r, column=9, value=(
        f'=IF(COUNTIFS({SH}!$B${FIRST}:$B${LAST},{k},{SH}!$H${FIRST}:$H${LAST},"<>Terminé")=0,"—",'
        f'_xlfn.MINIFS({SH}!$K${FIRST}:$K${LAST},{SH}!$B${FIRST}:$B${LAST},{k},{SH}!$H${FIRST}:$H${LAST},"<>Terminé"))'))
    db.cell(row=r, column=10, value=
        f'=IF($H{r}>=1,"Terminé",IF($G{r}>0,"En retard",IF($H{r}=0,"Non démarré","En cours")))')
    for i in range(2, 11):
        c = db.cell(row=r, column=i)
        c.font = Font(name=FONT, size=10)
        c.fill = fill(band); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    db.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    db.cell(row=r, column=8).number_format = "0%"
    db.cell(row=r, column=9).number_format = "DD/MM/YYYY"
    db.cell(row=r, column=10).font = Font(name=FONT, size=10, bold=True)
    db.row_dimensions[r].height = 20

PL = P1 + len(PROJETS) - 1
TR2 = PL + 1
db.cell(row=TR2, column=2, value="TOTAL PORTEFEUILLE")
for col in range(3, 8):
    L = get_column_letter(col)
    db.cell(row=TR2, column=col, value=f"=SUM({L}{P1}:{L}{PL})")
db.cell(row=TR2, column=8, value=f"=AVERAGE({SH}!$I${FIRST}:$I${LAST})").number_format = "0%"
db.cell(row=TR2, column=9, value=(
    f'=IF(COUNTIF({SH}!$H${FIRST}:$H${LAST},"<>Terminé")=0,"—",'
    f'_xlfn.MINIFS({SH}!$K${FIRST}:$K${LAST},{SH}!$H${FIRST}:$H${LAST},"<>Terminé"))'))
db.cell(row=TR2, column=9).number_format = "DD/MM/YYYY"
for i in range(2, 11):
    c = db.cell(row=TR2, column=i)
    c.font = Font(name=FONT, size=10, bold=True, color=C_HEAD_TXT)
    c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")
db.cell(row=TR2, column=2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
db.row_dimensions[TR2].height = 22

db.conditional_formatting.add(f"H{P1}:H{PL}",
    DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1,
                color="A9D08E", showValue=True, minLength=None, maxLength=None))
for val, bg, fg in [("Terminé", C_VERT, C_VERT_TXT), ("En cours", C_BLEU, C_BLEU_TXT),
                    ("En retard", C_ROUGE, C_ROUGE_TXT), ("Non démarré", C_GRIS, C_GRIS_TXT)]:
    db.conditional_formatting.add(f"J{P1}:J{PL}", CellIsRule(
        operator="equal", formula=[f'"{val}"'], fill=fill(bg),
        font=Font(name=FONT, size=10, bold=True, color=fg)))
db.conditional_formatting.add(f"G{P1}:G{PL}", CellIsRule(
    operator="greaterThan", formula=["0"], fill=fill(C_ROUGE),
    font=Font(name=FONT, size=10, bold=True, color=C_ROUGE_TXT)))

# --- répartitions
RH = TR2 + 2
db.cell(row=RH, column=2, value="RÉPARTITION PAR STATUT").font = Font(name=FONT, size=12, bold=True, color=C_TITRE)
db.cell(row=RH, column=6, value="RÉPARTITION PAR PRIORITÉ").font = Font(name=FONT, size=12, bold=True, color=C_TITRE)
for lab, col in [("Statut", 2), ("Priorité", 6)]:
    db.cell(row=RH + 1, column=col, value=lab)
    db.cell(row=RH + 1, column=col + 1, value="Nb tâches")
    db.cell(row=RH + 1, column=col + 2, value="Part")
    for kk in range(3):
        c = db.cell(row=RH + 1, column=col + kk)
        c.font = Font(name=FONT, size=10, bold=True, color=C_HEAD_TXT)
        c.fill = fill(C_HEAD); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")

S0, S1 = RH + 2, RH + 1 + len(STATUTS)
P0, P1b = RH + 2, RH + 1 + len(PRIORITES)
for i, s in enumerate(STATUTS):
    r = S0 + i
    db.cell(row=r, column=2, value=s)
    db.cell(row=r, column=3, value=f'=COUNTIF({SH}!$H${FIRST}:$H${LAST},$B{r})')
    db.cell(row=r, column=4, value=f'=IFERROR($C{r}/SUM($C${S0}:$C${S1}),0)').number_format = "0%"
for i, pr in enumerate(PRIORITES):
    r = P0 + i
    db.cell(row=r, column=6, value=pr)
    db.cell(row=r, column=7, value=f'=COUNTIF({SH}!$G${FIRST}:$G${LAST},$F{r})')
    db.cell(row=r, column=8, value=f'=IFERROR($G{r}/SUM($G${P0}:$G${P1b}),0)').number_format = "0%"
for r in range(RH + 2, max(S1, P1b) + 1):
    for col in (2, 3, 4, 6, 7, 8):
        c = db.cell(row=r, column=col)
        if c.value is None:
            continue
        c.font = Font(name=FONT, size=10)
        c.fill = fill(C_WHITE); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col in (2, 6):
        db.cell(row=r, column=col).alignment = Alignment(horizontal="left", vertical="center", indent=1)
for s, bg, fg in [("Non démarré", C_GRIS, C_GRIS_TXT), ("En cours", C_BLEU, C_BLEU_TXT),
                  ("En attente", C_ORANGE, C_ORANGE_TXT), ("Terminé", C_VERT, C_VERT_TXT)]:
    r = S0 + STATUTS.index(s)
    db.cell(row=r, column=2).fill = fill(bg)
    db.cell(row=r, column=2).font = Font(name=FONT, size=10, bold=True, color=fg)
for pr, bg, fg in [("Haute", C_ROUGE, C_ROUGE_TXT), ("Moyenne", C_JAUNE, C_JAUNE_TXT), ("Basse", C_VERT, C_VERT_TXT)]:
    r = P0 + PRIORITES.index(pr)
    db.cell(row=r, column=6).fill = fill(bg)
    db.cell(row=r, column=6).font = Font(name=FONT, size=10, bold=True, color=fg)

EH = max(S1, P1b) + 2
db.cell(row=EH, column=2, value="ALERTES — TÂCHES EN RETARD OU À ÉCHÉANCE PROCHE").font = \
    Font(name=FONT, size=12, bold=True, color=C_TITRE)
alertes = [
    f'=COUNTIF({SH}!$M${FIRST}:$M${LAST},"En retard")&" tâche(s) en retard"',
    f'=COUNTIF({SH}!$M${FIRST}:$M${LAST},"Échéance proche")&" tâche(s) à échéance dans les 7 jours"',
    f'="Prochaine échéance du portefeuille : "&IF($I{TR2}="—","aucune",TEXT($I{TR2},"DD/MM/YYYY"))',
]
for kk, f in enumerate(alertes, start=1):
    c = db.cell(row=EH + kk, column=2, value=f)
    c.font = Font(name=FONT, size=10, bold=True, color=C_ORANGE_TXT)
    c.fill = fill(C_ORANGE); c.border = BORDER
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    db.merge_cells(start_row=EH + kk, start_column=2, end_row=EH + kk, end_column=6)
    db.row_dimensions[EH + kk].height = 18

db.column_dimensions["A"].width = 2
for i, w in enumerate(PW):
    db.column_dimensions[get_column_letter(2 + i)].width = w
db.freeze_panes = "B11"

# ================================================================ 3. GUIDE & LÉGENDE
g = wb.create_sheet("Guide & Légende")
g.sheet_view.showGridLines = False
g["B2"] = "GUIDE D'UTILISATION & LÉGENDE"
g["B2"].font = Font(name=FONT, size=16, bold=True, color=C_TITRE)

LIGNES = [
 ("1. Où saisir ?", ""),
 ("Onglet « Suivi des tâches »", "Seules les cellules à FOND JAUNE CLAIR sont à saisir : Statut, % Avancement, Date de début, ETA, Commentaires."),
 ("Colonnes calculées", "« Jours restants » et « Alerte » sont des formules : ne pas les modifier."),
 ("Onglet « Tableau de bord »", "Entièrement automatique. Il se recalcule dès que l'onglet de suivi change."),
 ("Ajouter une tâche", "Insérer la ligne AU MILIEU du tableau (jamais après la dernière ligne) pour que le tableau de bord l'intègre."),
 ("2. Statuts", ""),
 ("Non démarré", "Tâche identifiée, pas encore commencée. Avancement 0 %."),
 ("En cours", "Travaux engagés. Avancement entre 1 % et 99 %."),
 ("En attente", "Bloquée par un tiers : réponse attendue, validation, livraison éditeur."),
 ("Terminé", "Livrable produit et transmis. Avancement 100 %."),
 ("3. Priorités", ""),
 ("Haute", "Impact direct sur l'exploitation, ou engagement pris auprès d'un tiers. À traiter en premier."),
 ("Moyenne", "Important, mais sans blocage immédiat."),
 ("Basse", "Montée en compétence ou sujet de fond, à traiter quand la charge le permet."),
 ("4. Alertes (colonne calculée)", ""),
 ("En retard", "ETA dépassée et tâche non terminée."),
 ("Échéance proche", "ETA dans 7 jours ou moins."),
 ("Dans les temps", "ETA à plus de 7 jours."),
 ("5. Définitions", ""),
 ("ETA", "Estimated Time of Arrival : date d'échéance cible du livrable."),
 ("% Avancement", "Taux d'accomplissement de la tâche, de 0 % à 100 %."),
 ("Avancement global", "Moyenne des taux d'accomplissement de toutes les tâches (chaque tâche pèse autant)."),
 ("Prochaine échéance", "ETA la plus proche parmi les tâches non terminées du projet."),
 ("6. Hypothèses et sources", ""),
 ("Projets et tâches", "Reprise intégrale de la liste fournie par Cheriff Ouattara. Aucun ajout de périmètre."),
 ("Dates ETA pré-remplies", "PROPOSITION de planning, construite par ordre de dépendance et d'urgence apparente. Aucune date n'a été communiquée : à valider et ajuster."),
 ("Statuts et % initiaux", "Tous à « Non démarré » / 0 %, sauf « Fichier de suivi de projet » (ce fichier), livré à 100 %."),
 ("Responsable", "« Cheriff » par défaut sur toutes les lignes ; à modifier en cas de délégation."),
 ("Priorités", "Proposées d'après la nature de la tâche (engagement externe ou blocage aval = Haute). À arbitrer."),
]
r = 4
for a, b in LIGNES:
    if not b:
        c = g.cell(row=r, column=2, value=a)
        c.font = Font(name=FONT, size=12, bold=True, color=C_TITRE)
        c.fill = fill(C_HEAD); c.border = BORDER
        c.alignment = Alignment(vertical="center", indent=1)
        g.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        g.row_dimensions[r].height = 24
        r += 1
    else:
        ca = g.cell(row=r, column=2, value=a); cb = g.cell(row=r, column=3, value=b)
        ca.font = Font(name=FONT, size=10, bold=True); cb.font = Font(name=FONT, size=10)
        ca.fill = fill(C_BAND); cb.fill = fill(C_WHITE)
        ca.border = BORDER; cb.border = BORDER
        ca.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        cb.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        g.row_dimensions[r].height = 28
        r += 1

r += 1
c = g.cell(row=r, column=2, value="7. Code couleur")
c.font = Font(name=FONT, size=12, bold=True, color=C_TITRE)
c.fill = fill(C_HEAD); c.border = BORDER
c.alignment = Alignment(vertical="center", indent=1)
g.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
g.row_dimensions[r].height = 24
r += 1
for bg, fg, lab in [(C_JAUNE, C_JAUNE_TXT, "Cellule à saisir"),
                    (C_GRIS, C_GRIS_TXT, "Non démarré"),
                    (C_BLEU, C_BLEU_TXT, "En cours"),
                    (C_ORANGE, C_ORANGE_TXT, "En attente / échéance proche"),
                    (C_VERT, C_VERT_TXT, "Terminé / dans les temps / priorité basse"),
                    (C_ROUGE, C_ROUGE_TXT, "En retard / priorité haute")]:
    ca = g.cell(row=r, column=2, value="")
    ca.fill = fill(bg); ca.border = BORDER
    cb = g.cell(row=r, column=3, value=lab)
    cb.font = Font(name=FONT, size=10, bold=True, color=fg)
    cb.fill = fill(C_WHITE); cb.border = BORDER
    cb.alignment = Alignment(vertical="center", indent=1)
    g.row_dimensions[r].height = 20
    r += 1

r += 1
c = g.cell(row=r, column=2, value="8. Exemple de ligne correctement renseignée")
c.font = Font(name=FONT, size=12, bold=True, color=C_TITRE)
c.fill = fill(C_HEAD); c.border = BORDER
c.alignment = Alignment(vertical="center", indent=1)
g.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
g.row_dimensions[r].height = 24
r += 1
for a, b in [("Projet", "Plateforme Renault"), ("Tâche", "Créer les camions"),
             ("Livrable attendu", "100 % du parc créé dans la plateforme"),
             ("Responsable", "Cheriff"), ("Interlocuteur", "Herman"),
             ("Priorité", "Haute"), ("Statut", "En cours"), ("% Avancement", "60 %"),
             ("Date de début", "25/08/2026"), ("ETA (échéance)", "05/09/2026"),
             ("Jours restants", "(calculé automatiquement)"), ("Alerte", "(calculé automatiquement)"),
             ("Commentaires", "42 camions créés sur 70 ; restent les porteurs.")]:
    ca = g.cell(row=r, column=2, value=a); cb = g.cell(row=r, column=3, value=b)
    ca.font = Font(name=FONT, size=10, bold=True); cb.font = Font(name=FONT, size=10, italic=True)
    ca.fill = fill(C_BAND); cb.fill = fill(C_JAUNE)
    ca.border = BORDER; cb.border = BORDER
    ca.alignment = Alignment(vertical="center", indent=1)
    cb.alignment = Alignment(vertical="center", indent=1)
    g.row_dimensions[r].height = 20
    r += 1

g.column_dimensions["A"].width = 2
g.column_dimensions["B"].width = 34
g.column_dimensions["C"].width = 96

# ================================================================ 4. PARAMÈTRES
pm = wb.create_sheet("Paramètres")
pm.sheet_view.showGridLines = False
pm["B2"] = "RÉFÉRENTIELS (listes déroulantes)"
pm["B2"].font = Font(name=FONT, size=13, bold=True, color=C_TITRE)
pm["B3"] = "Modifier une valeur ici n'entraîne pas la mise à jour des listes déroulantes existantes : cet onglet sert de référence."
pm["B3"].font = Font(name=FONT, size=9, italic=True, color=C_GRIS_TXT)
pm["B5"] = "Statuts"; pm["D5"] = "Priorités"; pm["F5"] = "Projets"
for col in ("B", "D", "F"):
    c = pm[f"{col}5"]
    c.font = Font(name=FONT, size=10, bold=True, color=C_HEAD_TXT)
    c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")
for i, v in enumerate(STATUTS):
    c = pm.cell(row=6 + i, column=2, value=v)
    c.font = Font(name=FONT, size=10); c.border = BORDER; c.fill = fill(C_WHITE)
for i, v in enumerate(PRIORITES):
    c = pm.cell(row=6 + i, column=4, value=v)
    c.font = Font(name=FONT, size=10); c.border = BORDER; c.fill = fill(C_WHITE)
for i, v in enumerate(PROJETS):
    c = pm.cell(row=6 + i, column=6, value=v)
    c.font = Font(name=FONT, size=10); c.border = BORDER; c.fill = fill(C_WHITE)
pm.column_dimensions["A"].width = 2
pm.column_dimensions["B"].width = 18
pm.column_dimensions["C"].width = 3
pm.column_dimensions["D"].width = 14
pm.column_dimensions["E"].width = 3
pm.column_dimensions["F"].width = 36

wb["Tableau de bord"].sheet_properties.tabColor = "9DC3E6"
wb["Suivi des tâches"].sheet_properties.tabColor = "A9D08E"
wb["Guide & Légende"].sheet_properties.tabColor = "FFE699"
wb["Paramètres"].sheet_properties.tabColor = "D9D9D9"
wb.active = 0

wb.save(OUT)
print(f"OK -> {OUT} | {len(T)} taches | {len(PROJETS)} projets | lignes {FIRST}-{LAST}")
