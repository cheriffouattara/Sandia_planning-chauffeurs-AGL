# -*- coding: utf-8 -*-
"""
Génère Suivi_Projets.xlsx — suivi de portefeuille projets AGL (pilote : Sandia).

Principes de construction
  - aucun seuil ni libellé codé en dur dans une formule : tout passe par une
    cellule nommée de l'onglet Paramètres ;
  - la mise en forme conditionnelle utilise des règles de type formule pointant
    vers ces mêmes cellules nommées ;
  - les plages de calcul couvrent 100 lignes de réserve pré-formatées ;
  - la liste des projets du tableau de bord se construit d'elle-même.
"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.comments import Comment

OUT = "Suivi_Projets.xlsx"
FONT = "Arial"
PILOTE = "Sandia"

# ---------------------------------------------------------------- palette (tons clairs)
C_TITRE   = "1F4E79"
C_HEAD    = "D6E4F0"; C_HEAD_TXT = "1F4E79"
C_BAND    = "F4F8FC"; C_WHITE    = "FFFFFF"
C_KPI     = "EAF3FB"; C_KPI_BRD  = "B7D0E8"
C_VERT    = "DFF3E3"; C_VERT_TXT   = "1E6B33"
C_BLEU    = "DCEBFA"; C_BLEU_TXT   = "1F4E79"
C_ORANGE  = "FDEBD3"; C_ORANGE_TXT = "9C5A11"
C_ROUGE   = "FBDDDD"; C_ROUGE_TXT  = "9C1F1F"
C_GRIS    = "EDEDED"; C_GRIS_TXT   = "595959"
C_JAUNE   = "FFF6D6"; C_JAUNE_TXT  = "7F6000"

THIN = Side(style="thin", color="BFCEDD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
def fill(c): return PatternFill("solid", fgColor=c)
def F(sz=10, b=False, i=False, col="000000"): return Font(name=FONT, size=sz, bold=b, italic=i, color=col)

# ---------------------------------------------------------------- référentiels
STATUTS = [
    ("Non démarré", "Tâche identifiée, pas encore commencée. Avancement 0 %."),
    ("En cours",    "Travaux engagés. Avancement entre 1 % et 99 %."),
    ("En attente",  "Bloquée par un tiers : réponse attendue, validation, livraison éditeur."),
    ("Terminé",     "Livrable produit et transmis. Avancement 100 %."),
]
PRIORITES = [
    ("Haute",   "Impact direct sur l'exploitation, ou engagement pris auprès d'un tiers."),
    ("Moyenne", "Important, mais sans blocage immédiat."),
    ("Basse",   "Montée en compétence ou sujet de fond, à traiter quand la charge le permet."),
]
ALERTES = [
    ("En retard",  C_ROUGE,  C_ROUGE_TXT,  "ETA dépassée et tâche non terminée."),
    ("Critique",   C_ROUGE,  C_ROUGE_TXT,  "Il reste au plus le seuil critique de la durée planifiée."),
    ("Vigilance",  C_ORANGE, C_ORANGE_TXT, "Il reste entre le seuil critique et le seuil de vigilance."),
    ("Confortable",C_VERT,   C_VERT_TXT,   "Il reste plus que le seuil de vigilance de la durée planifiée."),
    ("Terminé",    C_GRIS,   C_GRIS_TXT,   "Tâche achevée : plus de décompte."),
]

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

RESERVE   = 100
HR        = 4                      # ligne d'en-tête du suivi
FIRST     = HR + 1                 # 5
LAST_REEL = FIRST + len(T) - 1     # 42
LAST      = LAST_REEL + RESERVE    # 142
NB_PROJ_DB = 30                    # lignes projets au tableau de bord

wb = Workbook()
wb.remove(wb.active)          # retire la feuille vide créée par défaut

# ================================================================ 3. PARAMÈTRES (construit en premier : les noms servent partout)
pm = wb.create_sheet("Paramètres")
PS = "Paramètres"
pm.sheet_view.showGridLines = False

def titre(ws, row, txt, span=3):
    c = ws.cell(row=row, column=2, value=txt)
    c.font = F(12, True, col=C_TITRE); c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(vertical="center", indent=1)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=1 + span)
    for k in range(3, 2 + span):
        ws.cell(row=row, column=k).border = BORDER
    ws.row_dimensions[row].height = 24

def ligne(ws, row, lib, val, expl, fmt=None, saisie=True):
    a = ws.cell(row=row, column=2, value=lib)
    b = ws.cell(row=row, column=3, value=val)
    c = ws.cell(row=row, column=4, value=expl)
    a.font = F(10, True); b.font = F(10, True, col=C_JAUNE_TXT); c.font = F(9, i=True, col=C_GRIS_TXT)
    a.fill = fill(C_BAND); b.fill = fill(C_JAUNE if saisie else C_WHITE); c.fill = fill(C_WHITE)
    for x in (a, b, c):
        x.border = BORDER
        x.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    b.alignment = Alignment(horizontal="center", vertical="center")
    if fmt: b.number_format = fmt
    ws.row_dimensions[row].height = 22

pm["B2"] = "PARAMÈTRES & GUIDE D'UTILISATION"
pm["B2"].font = Font(name=FONT, size=16, bold=True, color=C_TITRE)
pm["B3"] = ("Toutes les cellules jaunes de cet onglet pilotent le classeur par formule. "
            "En modifier une met à jour les calculs ET les couleurs de l'onglet Suivi des tâches.")
pm["B3"].font = F(9, i=True, col=C_GRIS_TXT)

r = 5
titre(pm, r, "1. SEUILS DE PILOTAGE"); r += 1
R_PROCHE = r + 0; R_CRIT = r + 1; R_VIGIL = r + 2
ligne(pm, R_PROCHE, "Fenêtre par défaut (jours)", 7, "Utilisée pour juger l'urgence quand la date de début n'est pas renseignée : la durée présumée vaut deux fois cette valeur.", "0")
ligne(pm, R_CRIT, "Seuil critique (part du temps restant)", 0.25, "En dessous de cette part de la durée planifiée, l'ETA passe au rouge et l'alerte à « Critique ».", "0%")
ligne(pm, R_VIGIL, "Seuil de vigilance (part du temps restant)", 0.50, "En dessous de cette part, l'ETA passe à l'orange et l'alerte à « Vigilance ».", "0%")
r += 4

titre(pm, r, "2. LIBELLÉS DES STATUTS"); r += 1
R_ST = r
for i, (lab, expl) in enumerate(STATUTS):
    ligne(pm, r + i, f"Statut {i + 1}", lab, expl)
r += len(STATUTS) + 1

titre(pm, r, "3. LIBELLÉS DES PRIORITÉS"); r += 1
R_PR = r
for i, (lab, expl) in enumerate(PRIORITES):
    ligne(pm, r + i, f"Priorité {i + 1}", lab, expl)
r += len(PRIORITES) + 1

titre(pm, r, "4. LIBELLÉS DES ALERTES (colonne calculée)"); r += 1
R_AL = r
for i, (lab, bg, fg, expl) in enumerate(ALERTES):
    ligne(pm, r + i, f"Alerte {i + 1}", lab, expl, saisie=False)
    cb = pm.cell(row=r + i, column=3)
    cb.fill = fill(bg); cb.font = F(10, True, col=fg)
r += len(ALERTES) + 1

# --- plages nommées
NAMES = {
    "SEUIL_FENETRE_J": f"$C${R_PROCHE}",
    "SEUIL_CRITIQUE":  f"$C${R_CRIT}",
    "SEUIL_VIGILANCE": f"$C${R_VIGIL}",
    "ST_NON_DEM": f"$C${R_ST}",   "ST_ENCOURS": f"$C${R_ST+1}",
    "ST_ATTENTE": f"$C${R_ST+2}", "ST_TERMINE": f"$C${R_ST+3}",
    "STATUTS":    f"$C${R_ST}:$C${R_ST+3}",
    "PR_HAUTE": f"$C${R_PR}", "PR_MOYENNE": f"$C${R_PR+1}", "PR_BASSE": f"$C${R_PR+2}",
    "PRIORITES": f"$C${R_PR}:$C${R_PR+2}",
    "AL_RETARD": f"$C${R_AL}",   "AL_CRITIQUE": f"$C${R_AL+1}",
    "AL_VIGIL":  f"$C${R_AL+2}", "AL_OK": f"$C${R_AL+3}", "AL_TERMINE": f"$C${R_AL+4}",
}
for n, ref in NAMES.items():
    wb.defined_names.add(DefinedName(n, attr_text=f"{PS}!{ref}"))

R_GUIDE = r

pm.column_dimensions["A"].width = 2
pm.column_dimensions["B"].width = 40
pm.column_dimensions["C"].width = 18
pm.column_dimensions["D"].width = 88

# ================================================================ 1. SUIVI DES TÂCHES
ws = wb.create_sheet("Suivi des tâches", 0)
SH = "'Suivi des tâches'"
ws.sheet_view.showGridLines = False

# A ID | B Projet | C Tâche | D Livrable | E Responsable | F Interlocuteur | G Priorité
# H Statut | I Poids | J Part du projet | K Début | L ETA | M Réalisation
# N Jours restants | O Écart délai | P Alerte | Q Commentaires | R Rang projet (masquée)
HEADERS = ["ID","Projet","Tâche","Livrable attendu","Responsable","Interlocuteur","Priorité",
           "Statut","Poids","% Avancement projet","Date de début","ETA (échéance)","Date de réalisation",
           "Jours restants","Écart délai (j)","Alerte","Commentaires","Rang projet"]
WIDTHS  = [6,28,48,36,13,18,12,15,9,17,13,14,15,13,13,17,30,11]
COL_SAISIE = (8, 9, 11, 12, 13, 17)   # Statut, Poids, Début, ETA, Réalisation, Commentaires
WRAP       = (3, 4, 6)
NCOL       = 18

ws["A1"] = "SUIVI DES TÂCHES — PORTEFEUILLE PROJETS AGL"
ws["A1"].font = Font(name=FONT, size=15, bold=True, color=C_TITRE)
ws["A2"] = ("Saisir uniquement les cellules à fond jaune clair. L'avancement d'un projet se déduit des tâches "
            "terminées, pondérées par leur poids : aucun pourcentage ne se saisit. Seuils et libellés dans l'onglet Paramètres.")
ws["A2"].font = F(9, i=True, col=C_GRIS_TXT)
ws.merge_cells("A1:Q1"); ws.merge_cells("A2:Q2")
ws.row_dimensions[1].height = 24; ws.row_dimensions[2].height = 16

for i, h in enumerate(HEADERS, start=1):
    c = ws.cell(row=HR, column=i, value=h)
    c.font = F(10, True, col=C_HEAD_TXT); c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[HR].height = 32

def ratio(r):
    """Part de la durée planifiée encore disponible. Sans date de début, la durée
    présumée vaut deux fois la fenêtre par défaut."""
    return (f'IF(AND($K{r}<>"",$L{r}>$K{r}),($L{r}-TODAY())/($L{r}-$K{r}),'
            f'($L{r}-TODAY())/MAX(1,SEUIL_FENETRE_J*2))')

for n in range(LAST - FIRST + 1):
    r = FIRST + n
    reel = n < len(T)
    band = C_BAND if n % 2 else C_WHITE
    if reel:
        proj, tache, livr, inter, prio, eta = T[n]
        vals = {2: proj, 3: tache, 4: livr, 5: PILOTE, 6: inter, 7: prio,
                8: STATUTS[0][0], 9: 1, 12: eta}
    else:
        vals = {9: 1}          # poids par défaut, y compris en réserve
    for i in range(1, NCOL + 1):
        c = ws.cell(row=r, column=i, value=vals.get(i))
        c.font = F(10); c.fill = fill(band); c.border = BORDER
        c.alignment = Alignment(vertical="center", wrap_text=(i in WRAP))
    for col in COL_SAISIE:
        ws.cell(row=r, column=col).fill = fill(C_JAUNE)
    for col in (1, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16):
        ws.cell(row=r, column=col).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=r, column=9).number_format = "0.##"
    ws.cell(row=r, column=10).number_format = "0.0%"
    for col in (11, 12, 13):
        ws.cell(row=r, column=col).number_format = "DD/MM/YYYY"

    POIDS_PROJ  = f'SUMIF($B${FIRST}:$B${LAST},$B{r},$I${FIRST}:$I${LAST})'
    POIDS_FINI  = (f'SUMIFS($I${FIRST}:$I${LAST},$B${FIRST}:$B${LAST},$B{r},'
                   f'$H${FIRST}:$H${LAST},ST_TERMINE)')
    # A — numérotation automatique
    ws.cell(row=r, column=1, value=f'=IF($C{r}="","",COUNTA($C${FIRST}:$C{r}))')
    # J — avancement du PROJET auquel la tâche appartient, rappelé sur chaque ligne
    ws.cell(row=r, column=10, value=(
        f'=IF(OR($C{r}="",$B{r}=""),"",IF({POIDS_PROJ}=0,"",{POIDS_FINI}/{POIDS_PROJ}))'))
    # N — jours restants
    ws.cell(row=r, column=14, value=(
        f'=IF(OR($C{r}="",$L{r}="",$H{r}=ST_TERMINE),"",$L{r}-TODAY())'))
    # O — écart entre réalisation et ETA (négatif = en avance)
    ws.cell(row=r, column=15, value=f'=IF(OR($M{r}="",$L{r}=""),"",$M{r}-$L{r})')
    # P — alerte : source unique de la criticité, réutilisée par la couleur de l'ETA
    ws.cell(row=r, column=16, value=(
        f'=IF($C{r}="","",IF($H{r}=ST_TERMINE,AL_TERMINE,IF($L{r}="","",'
        f'IF($L{r}<TODAY(),AL_RETARD,'
        f'IF({ratio(r)}<=SEUIL_CRITIQUE,AL_CRITIQUE,'
        f'IF({ratio(r)}<=SEUIL_VIGILANCE,AL_VIGIL,AL_OK))))))'))
    # R — rang de première occurrence du projet (alimente la liste du tableau de bord)
    ws.cell(row=r, column=18, value=(
        f'=IF($B{r}="","",IF(COUNTIF($B${FIRST}:$B{r},$B{r})=1,MAX($R${HR}:$R{r-1})+1,""))'))
    for col in (1, 10, 14, 15, 16, 18):
        c = ws.cell(row=r, column=col)
        c.font = F(10, True); c.fill = fill(band); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=r, column=10).number_format = "0.0%"
    ws.cell(row=r, column=14).number_format = "0"
    ws.cell(row=r, column=15).number_format = "+0;-0;0"
    ws.row_dimensions[r].height = 28 if reel else 20

# le fichier de suivi lui-même est livré
row_suivi = FIRST + [t[0] for t in T].index("Fichier de suivi de projet")
ws.cell(row=row_suivi, column=8, value=STATUTS[3][0])
ws.cell(row=row_suivi, column=11, value=D(2026, 8, 23))
ws.cell(row=row_suivi, column=13, value=D(2026, 8, 23))
ws.cell(row=row_suivi, column=17, value="Livré. À tenir à jour à chaque point d'avancement.")

for i, w in enumerate(WIDTHS, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.column_dimensions["R"].hidden = True
ws.freeze_panes = f"C{FIRST}"
ws.auto_filter.ref = f"A{HR}:Q{LAST}"

ws.cell(row=HR, column=12).comment = Comment(
    "ETA = date d'échéance cible. Les dates pré-remplies sont une proposition de planning "
    "construite à partir de la seule liste de tâches fournie ; elles ne proviennent d'aucune "
    "source externe et sont à valider.", "Suivi projets", height=110, width=300)
ws.cell(row=HR, column=13).comment = Comment(
    "Date effective d'achèvement. Son écart avec l'ETA alimente l'indicateur de ponctualité "
    "du tableau de bord.", "Suivi projets", height=80, width=280)
ws.cell(row=HR, column=10).comment = Comment(
    "Avancement du projet auquel appartient la tâche, rappelé sur chacune de ses lignes. "
    "Calculé : poids des tâches terminées du projet, divisé par le poids total du projet. "
    "Rien à saisir ici.", "Suivi projets", height=100, width=300)
ws.cell(row=HR, column=9).comment = Comment(
    "Poids de la tâche dans son projet. Laissé à 1, toutes les tâches d'un projet pèsent pareil : "
    "3 tâches donnent 33,3 % chacune. Mettre 2 ou 3 pour une tâche plus lourde. "
    "Seules les tâches au statut Terminé alimentent l'avancement du projet.",
    "Suivi projets", height=120, width=300)
ws.cell(row=HR, column=18).comment = Comment(
    "Colonne technique masquée : numérote la première occurrence de chaque projet et alimente "
    "la liste automatique du tableau de bord. Ne pas modifier.", "Suivi projets", height=90, width=280)

# --- mises en forme conditionnelles, toutes pilotées par les cellules nommées
RNG = lambda c: f"{c}{FIRST}:{c}{LAST}"

for nom, bg, fg in [("ST_TERMINE", C_VERT, C_VERT_TXT), ("ST_ENCOURS", C_BLEU, C_BLEU_TXT),
                    ("ST_ATTENTE", C_ORANGE, C_ORANGE_TXT), ("ST_NON_DEM", C_GRIS, C_GRIS_TXT)]:
    ws.conditional_formatting.add(RNG("H"), FormulaRule(
        formula=[f'$H{FIRST}={nom}'], fill=fill(bg), font=F(10, True, col=fg)))
for nom, bg, fg in [("PR_HAUTE", C_ROUGE, C_ROUGE_TXT), ("PR_MOYENNE", C_JAUNE, C_JAUNE_TXT),
                    ("PR_BASSE", C_VERT, C_VERT_TXT)]:
    ws.conditional_formatting.add(RNG("G"), FormulaRule(
        formula=[f'$G{FIRST}={nom}'], fill=fill(bg), font=F(10, True, col=fg)))
# ETA et Alerte partagent la même source de vérité : la colonne O
for nom, bg, fg in [("AL_RETARD", C_ROUGE, C_ROUGE_TXT), ("AL_CRITIQUE", C_ROUGE, C_ROUGE_TXT),
                    ("AL_VIGIL", C_ORANGE, C_ORANGE_TXT), ("AL_OK", C_VERT, C_VERT_TXT),
                    ("AL_TERMINE", C_GRIS, C_GRIS_TXT)]:
    for col in ("L", "P"):
        ws.conditional_formatting.add(RNG(col), FormulaRule(
            formula=[f'$O{FIRST}={nom}'], fill=fill(bg), font=F(10, True, col=fg)))
# écart de délai : vert si livré à l'heure ou en avance, rouge sinon
ws.conditional_formatting.add(RNG("O"), FormulaRule(
    formula=[f'AND($O{FIRST}<>"",$O{FIRST}<=0)'], fill=fill(C_VERT), font=F(10, True, col=C_VERT_TXT)))
ws.conditional_formatting.add(RNG("O"), FormulaRule(
    formula=[f'AND($O{FIRST}<>"",$O{FIRST}>0)'], fill=fill(C_ROUGE), font=F(10, True, col=C_ROUGE_TXT)))
# jauge d'avancement du projet, rappelée sur chaque ligne de tâche
ws.conditional_formatting.add(RNG("J"), DataBarRule(
    start_type="num", start_value=0, end_type="num", end_value=1,
    color="A9D08E", showValue=True, minLength=None, maxLength=None))

dv_s = DataValidation(type="list", formula1="=STATUTS", allow_blank=True)
dv_p = DataValidation(type="list", formula1="=PRIORITES", allow_blank=True)
dv_poids = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                          allow_blank=True, showErrorMessage=True, errorTitle="Poids invalide",
                          error="Le poids d'une tâche doit être un nombre strictement positif. "
                                "Laisser 1 pour que toutes les tâches du projet pèsent pareil.")
for d in (dv_s, dv_p, dv_poids):
    ws.add_data_validation(d)
dv_s.add(RNG("H")); dv_p.add(RNG("G")); dv_poids.add(RNG("I"))

# ================================================================ 2. TABLEAU DE BORD
db = wb.create_sheet("Tableau de bord", 0)
db.sheet_view.showGridLines = False
def RG(col): return f"{SH}!${col}${FIRST}:${col}${LAST}"
SB, SC, SG, SH_ = RG("B"), RG("C"), RG("G"), RG("H")   # projet, tâche, priorité, statut
SPD, SETA       = RG("I"), RG("L")                     # poids, ETA
SREA, SECART    = RG("M"), RG("O")                     # date de réalisation, écart de délai
SAL             = RG("P")                              # alerte
# avancement = poids des tâches terminées / poids total, à l'échelle demandée
POIDS_TOT  = f'SUMIFS({SPD},{SB},"<>")'
POIDS_FAIT = f'SUMIFS({SPD},{SB},"<>",{SH_},ST_TERMINE)'

db["B2"] = "TABLEAU DE BORD — PORTEFEUILLE PROJETS AGL"
db["B2"].font = Font(name=FONT, size=18, bold=True, color=C_TITRE)
db["B3"] = f'="Pilote : {PILOTE}   |   recalcul automatique   |   date du jour : "&TEXT(TODAY(),"DD/MM/YYYY")'
db["B3"].font = F(9, i=True, col=C_GRIS_TXT)

KPI = [
    ("Tâches suivies",     f"=COUNTA({SC})", "0", C_KPI),
    ("Terminées",          f"=COUNTIF({SH_},ST_TERMINE)", "0", C_VERT),
    ("En cours",           f"=COUNTIF({SH_},ST_ENCOURS)", "0", C_BLEU),
    ("En retard",          f"=COUNTIF({SAL},AL_RETARD)", "0", C_ROUGE),
    ("Critiques",          f"=COUNTIF({SAL},AL_CRITIQUE)", "0", C_ROUGE),
    ("Ponctualité",        (f'=IF(COUNTIFS({SH_},ST_TERMINE,{SREA},"<>")=0,"—",'
                            f'COUNTIFS({SH_},ST_TERMINE,{SREA},"<>",{SECART},"<=0")'
                            f'/COUNTIFS({SH_},ST_TERMINE,{SREA},"<>"))'), "0%", C_KPI),
    ("Avancement global",  f"=IF({POIDS_TOT}=0,0,{POIDS_FAIT}/{POIDS_TOT})", "0%", C_VERT),
    ("Prochaine échéance", (f'=IF(COUNTIFS({SB},"<>",{SH_},"<>"&ST_TERMINE,{SETA},"<>")=0,"—",'
                            f'_xlfn.MINIFS({SETA},{SB},"<>",{SH_},"<>"&ST_TERMINE,{SETA},"<>"))'),
                           "DD/MM/YYYY", C_KPI),
]
lab = db.cell(row=5, column=2, value="INDICATEURS CLÉS")
lab.font = F(11, True, col=C_TITRE); lab.alignment = Alignment(vertical="center", indent=1)
db.merge_cells(start_row=5, start_column=2, end_row=6, end_column=2)
for i, (l, f_, fmt, bg) in enumerate(KPI):
    col = 3 + i
    cl = db.cell(row=5, column=col, value=l)
    cl.font = F(9, True, col=C_HEAD_TXT)
    cl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cv = db.cell(row=6, column=col, value=f_)
    cv.font = Font(name=FONT, size=16, bold=True, color=C_TITRE)
    cv.number_format = fmt
    cv.alignment = Alignment(horizontal="center", vertical="center")
    for rr in (5, 6):
        c = db.cell(row=rr, column=col)
        c.fill = fill(bg)
        c.border = Border(left=Side("thin", color=C_KPI_BRD), right=Side("thin", color=C_KPI_BRD),
                          top=Side("thin", color=C_KPI_BRD), bottom=Side("thin", color=C_KPI_BRD))
db.row_dimensions[5].height = 30
db.row_dimensions[6].height = 30

PH = ["Projet","Nb tâches","Terminées","En cours","En retard","Critiques",
      "% Avancement","Prochaine échéance","Statut projet"]
PW = [32, 12, 12, 11, 11, 11, 14, 18, 15]
db["B8"] = "AVANCEMENT PAR PROJET"
db["B8"].font = F(12, True, col=C_TITRE)
db["J8"] = "liste alimentée automatiquement"
db["J8"].font = F(8, i=True, col=C_GRIS_TXT)
db["J8"].alignment = Alignment(horizontal="right", vertical="center")
HR2 = 9
for i, h in enumerate(PH):
    c = db.cell(row=HR2, column=2 + i, value=h)
    c.font = F(10, True, col=C_HEAD_TXT); c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
db.row_dimensions[HR2].height = 30

P1 = HR2 + 1
PL = P1 + NB_PROJ_DB - 1
SQ = RG("R")   # rangs de première occurrence des projets
for n in range(NB_PROJ_DB):
    r = P1 + n
    band = C_BAND if n % 2 else C_WHITE
    k = f"$B{r}"
    db.cell(row=r, column=2, value=f'=IFERROR(INDEX({SB},MATCH({n + 1},{SQ},0)),"")')
    db.cell(row=r, column=3, value=f'=IF({k}="","",COUNTIF({SB},{k}))')
    db.cell(row=r, column=4, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SH_},ST_TERMINE))')
    db.cell(row=r, column=5, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SH_},ST_ENCOURS))')
    db.cell(row=r, column=6, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SAL},AL_RETARD))')
    db.cell(row=r, column=7, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SAL},AL_CRITIQUE))')
    db.cell(row=r, column=8, value=(
        f'=IF({k}="","",IF(SUMIF({SB},{k},{SPD})=0,0,'
        f'SUMIFS({SPD},{SB},{k},{SH_},ST_TERMINE)/SUMIF({SB},{k},{SPD})))'))
    db.cell(row=r, column=9, value=(
        f'=IF({k}="","",IF(COUNTIFS({SB},{k},{SH_},"<>"&ST_TERMINE,{SETA},"<>")=0,"—",'
        f'_xlfn.MINIFS({SETA},{SB},{k},{SH_},"<>"&ST_TERMINE,{SETA},"<>")))'))
    db.cell(row=r, column=10, value=(
        f'=IF({k}="","",IF($H{r}>=1,ST_TERMINE,IF($F{r}>0,AL_RETARD,'
        f'IF($H{r}=0,ST_NON_DEM,ST_ENCOURS))))'))
    for i in range(2, 11):
        c = db.cell(row=r, column=i)
        c.font = F(10); c.fill = fill(band); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    db.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    db.cell(row=r, column=8).number_format = "0%"
    db.cell(row=r, column=9).number_format = "DD/MM/YYYY"
    db.cell(row=r, column=10).font = F(10, True)
    db.row_dimensions[r].height = 20

db.conditional_formatting.add(f"H{P1}:H{PL}", DataBarRule(
    start_type="num", start_value=0, end_type="num", end_value=1,
    color="A9D08E", showValue=True, minLength=None, maxLength=None))
for nom, bg, fg in [("ST_TERMINE", C_VERT, C_VERT_TXT), ("ST_ENCOURS", C_BLEU, C_BLEU_TXT),
                    ("AL_RETARD", C_ROUGE, C_ROUGE_TXT), ("ST_NON_DEM", C_GRIS, C_GRIS_TXT)]:
    db.conditional_formatting.add(f"J{P1}:J{PL}", FormulaRule(
        formula=[f'$J{P1}={nom}'], fill=fill(bg), font=F(10, True, col=fg)))
for col in ("F", "G"):
    db.conditional_formatting.add(f"{col}{P1}:{col}{PL}", FormulaRule(
        formula=[f'AND($B{P1}<>"",${col}{P1}>0)'], fill=fill(C_ROUGE), font=F(10, True, col=C_ROUGE_TXT)))

RH = PL + 2
db.cell(row=RH, column=2, value="RÉPARTITION PAR PRIORITÉ").font = F(12, True, col=C_TITRE)
for i, h in enumerate(["Priorité", "Nb tâches", "Part", "Terminées", "En retard"]):
    c = db.cell(row=RH + 1, column=2 + i, value=h)
    c.font = F(10, True, col=C_HEAD_TXT); c.fill = fill(C_HEAD); c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")
for i, (lab_, bg, fg) in enumerate([(PRIORITES[0][0], C_ROUGE, C_ROUGE_TXT),
                                    (PRIORITES[1][0], C_JAUNE, C_JAUNE_TXT),
                                    (PRIORITES[2][0], C_VERT, C_VERT_TXT)]):
    r = RH + 2 + i
    nom = ("PR_HAUTE", "PR_MOYENNE", "PR_BASSE")[i]
    db.cell(row=r, column=2, value=f"={nom}")
    db.cell(row=r, column=3, value=f"=COUNTIF({SG},{nom})")
    db.cell(row=r, column=4, value=f'=IF(COUNTA({SC})=0,0,$C{r}/COUNTA({SC}))').number_format = "0%"
    db.cell(row=r, column=5, value=f"=COUNTIFS({SG},{nom},{SH_},ST_TERMINE)")
    db.cell(row=r, column=6, value=f"=COUNTIFS({SG},{nom},{SAL},AL_RETARD)")
    for cc in range(2, 7):
        c = db.cell(row=r, column=cc)
        c.font = F(10); c.fill = fill(C_WHITE); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    c = db.cell(row=r, column=2)
    c.fill = fill(bg); c.font = F(10, True, col=fg)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

db.column_dimensions["A"].width = 2
for i, w in enumerate(PW):
    db.column_dimensions[get_column_letter(2 + i)].width = w
db.freeze_panes = f"B{P1}"

# ================================================================ GUIDE (dans Paramètres)
r = R_GUIDE
titre(pm, r, "5. GUIDE D'UTILISATION"); r += 1
GUIDE = [
 ("Où saisir", "Dans l'onglet Suivi des tâches, seules les cellules à fond jaune sont à renseigner : "
               "Statut, Poids, Date de début, ETA, Date de réalisation, Commentaires. "
               "Tout le reste est calculé, l'avancement en premier lieu."),
 ("Avancement d'un projet", "Il ne se saisit pas, il se déduit. Un projet avance de la part des tâches "
                            "qu'il a terminées : somme des poids des tâches au statut Terminé, divisée "
                            "par la somme des poids de toutes ses tâches. Trois tâches de poids égal "
                            "donnent 33,3 %, puis 66,7 %, puis 100 %. Une tâche En cours ou En attente "
                            "compte pour zéro tant qu'elle n'est pas passée à Terminé."),
 ("Poids d'une tâche", "Laissé à 1, toutes les tâches d'un projet pèsent pareil. Mettre 2 ou 3 sur une "
                       "tâche nettement plus lourde : elle comptera proportionnellement plus dans "
                       "l'avancement de son projet."),
 ("Colonne « % Avancement projet »", "Elle affiche l'avancement du PROJET, pas celui de la ligne, et "
                       "le rappelle sur chacune de ses tâches. Une jauge verte accompagne la valeur. "
                       "Rien à additionner de tête : le chiffre lu est celui du projet."),
 ("Ajouter une tâche", f"Les lignes {LAST_REEL + 1} à {LAST} sont vides mais déjà équipées : listes déroulantes, "
                       "contrôles de saisie, formules et couleurs. Saisir simplement sur la première ligne libre, "
                       "sans insérer de ligne."),
 ("Ajouter un projet", "Il suffit de saisir un nom de projet inédit dans la colonne Projet. Le tableau de bord "
                       "le fait apparaître tout seul dans la liste des projets, sans aucune manipulation."),
 ("Modifier un seuil", "Changer la valeur jaune en section 1 : les calculs et les couleurs de tout le classeur "
                       "suivent immédiatement, sans rien retoucher ailleurs."),
 ("Renommer un statut", "Changer le libellé en section 2 ou 3 : les formules, les listes déroulantes et les "
                        "couleurs le reprennent. Les valeurs déjà saisies dans le suivi gardent l'ancien "
                        "libellé, il faut les mettre à jour à la main."),
 ("Couleur de l'ETA", "Elle mesure la part de la durée planifiée encore disponible, soit "
                      "(ETA − aujourd'hui) ÷ (ETA − date de début). Vert au-delà du seuil de vigilance, "
                      "orange entre les deux seuils, rouge au seuil critique ou en dessous, ETA dépassée comprise. "
                      "Sans date de début, la durée présumée vaut deux fois la fenêtre par défaut."),
 ("Ponctualité", "Part des tâches terminées et datées qui ont été livrées au plus tard à leur ETA. "
                 "Elle ne se calcule que si la date de réalisation est renseignée."),
 ("Écart délai", "Date de réalisation moins ETA, en jours. Négatif ou nul, la tâche est dans les temps ; "
                 "positif, elle est livrée en retard."),
 ("Avancement global", "Même règle à l'échelle du portefeuille : poids de toutes les tâches terminées "
                       "divisé par le poids total. Un projet de six tâches y pèse donc plus qu'un projet "
                       "d'une seule, ce qui reflète la charge réelle plutôt que le nombre de projets."),
 ("Colonne masquée", "La colonne R du suivi numérote la première occurrence de chaque projet. Elle alimente la "
                     "liste automatique du tableau de bord : la laisser telle quelle."),
]
for a, b in GUIDE:
    ca = pm.cell(row=r, column=2, value=a); cb = pm.cell(row=r, column=3, value=b)
    ca.font = F(10, True); cb.font = F(10)
    ca.fill = fill(C_BAND); cb.fill = fill(C_WHITE)
    ca.border = BORDER; cb.border = BORDER
    ca.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    cb.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
    pm.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    pm.cell(row=r, column=4).border = BORDER
    pm.row_dimensions[r].height = 40
    r += 1

r += 1
titre(pm, r, "6. CODE COULEUR"); r += 1
for bg, fg, lab_ in [(C_JAUNE, C_JAUNE_TXT, "Cellule à saisir"),
                     (C_GRIS, C_GRIS_TXT, "Non démarré / tâche terminée (décompte éteint)"),
                     (C_BLEU, C_BLEU_TXT, "En cours"),
                     (C_ORANGE, C_ORANGE_TXT, "En attente, ou ETA en zone de vigilance"),
                     (C_VERT, C_VERT_TXT, "Terminé, ETA confortable, priorité basse, livré à l'heure"),
                     (C_ROUGE, C_ROUGE_TXT, "En retard, ETA critique, priorité haute, livré en retard")]:
    ca = pm.cell(row=r, column=2, value=""); ca.fill = fill(bg); ca.border = BORDER
    cb = pm.cell(row=r, column=3, value=lab_)
    cb.font = F(10, True, col=fg); cb.fill = fill(C_WHITE); cb.border = BORDER
    cb.alignment = Alignment(vertical="center", indent=1)
    pm.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    pm.cell(row=r, column=4).border = BORDER
    pm.row_dimensions[r].height = 20
    r += 1

r += 1
titre(pm, r, "7. HYPOTHÈSES ET SOURCES"); r += 1
for a, b in [
 ("Projets et tâches", "Reprise intégrale de la liste fournie par Sandia. Aucun ajout de périmètre."),
 ("Dates ETA", "Proposition de planning construite par ordre de dépendance et d'urgence apparente. "
               "Aucune date n'a été communiquée : à valider et ajuster."),
 ("Priorités", "Proposées d'après la nature de chaque tâche : engagement externe ou blocage aval = Haute. À arbitrer."),
 ("Dates de début", "Non renseignées à la livraison. Tant qu'elles restent vides, la couleur de l'ETA "
                    "s'appuie sur la fenêtre par défaut plutôt que sur la durée réelle."),
 ("Statuts initiaux", "Tous à « Non démarré », sauf « Fichier de suivi de projet », passé à Terminé."),
 ("Poids initiaux", "Tous à 1, y compris sur les lignes de réserve : à la livraison, les tâches d'un même "
                    "projet pèsent toutes pareil. À ajuster si l'écart de charge le justifie."),
 ("Responsable", f"« {PILOTE} » par défaut sur toutes les lignes ; à modifier en cas de délégation."),
]:
    ca = pm.cell(row=r, column=2, value=a); cb = pm.cell(row=r, column=3, value=b)
    ca.font = F(10, True); cb.font = F(10)
    ca.fill = fill(C_BAND); cb.fill = fill(C_WHITE)
    ca.border = BORDER; cb.border = BORDER
    ca.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    cb.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
    pm.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    pm.cell(row=r, column=4).border = BORDER
    pm.row_dimensions[r].height = 32
    r += 1

wb["Tableau de bord"].sheet_properties.tabColor = "9DC3E6"
wb["Suivi des tâches"].sheet_properties.tabColor = "A9D08E"
wb["Paramètres"].sheet_properties.tabColor = "FFE699"
wb.active = 0
wb.calculation.fullCalcOnLoad = True

wb.save(OUT)
print(f"OK -> {OUT} | {len(T)} taches + {RESERVE} reserve (lignes {FIRST}-{LAST}) "
      f"| {NB_PROJ_DB} lignes projets | onglets : {wb.sheetnames}")
