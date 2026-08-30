# -*- coding: utf-8 -*-
"""
Répare Suivi_Projets_Sandia.xlsx sans toucher aux saisies.

Corrige
  1. l'onglet Paramètres supprimé : il est recréé et les 17 plages nommées,
     passées à #REF!, retrouvent leur cible ;
  2. les lignes où seule la tâche principale est renseignée : les formules
     s'appuient désormais sur la colonne B et non sur la colonne C ;
  3. les plages de calcul figées à la ligne 132 : elles vont jusqu'à 1000, si
     bien qu'une ligne ajoutée ou une formule tirée reste prise en compte ;
  4. une ETA saisie en texte parce que la date n'existe pas au calendrier.
"""
import sys, datetime as dt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.comments import Comment

SRC, OUT = sys.argv[1], sys.argv[2]
FONT = "Arial"
FIRST, DERNIERE_FORMULE, FIN_PLAGE = 5, 300, 1000
SH = "'Suivi des tâches'"

C_TITRE="1F4E79"; C_HEAD="D6E4F0"; C_HEAD_TXT="1F4E79"
C_BAND="F4F8FC"; C_WHITE="FFFFFF"
C_VERT="DFF3E3"; C_VERT_TXT="1E6B33"
C_BLEU="DCEBFA"; C_BLEU_TXT="1F4E79"
C_ORANGE="FDEBD3"; C_ORANGE_TXT="9C5A11"
C_ROUGE="FBDDDD"; C_ROUGE_TXT="9C1F1F"
C_GRIS="EDEDED"; C_GRIS_TXT="595959"
C_JAUNE="FFF6D6"; C_JAUNE_TXT="7F6000"
THIN = Side(style="thin", color="BFCEDD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
def fill(c): return PatternFill("solid", fgColor=c)
def F(sz=10,b=False,i=False,col="000000"): return Font(name=FONT,size=sz,bold=b,italic=i,color=col)

STATUTS = [("Non démarré","Identifiée, pas encore commencée. Compte pour 0 %."),
           ("En cours","Travaux engagés. Compte encore pour 0 % : seul Terminé fait avancer."),
           ("En attente","Bloquée par un tiers. Compte pour 0 %."),
           ("Terminé","Livrable produit et transmis. Compte pour 100 %.")]
PRIORITES = [("Haute","Impact direct sur l'exploitation, ou engagement pris auprès d'un tiers."),
             ("Moyenne","Important, mais sans blocage immédiat."),
             ("Basse","Sujet de fond, à traiter quand la charge le permet.")]
ALERTES = [("En retard",C_ROUGE,C_ROUGE_TXT,"ETA dépassée et sous-tâche non terminée."),
           ("Critique",C_ROUGE,C_ROUGE_TXT,"Il reste au plus le seuil critique de la durée planifiée."),
           ("Vigilance",C_ORANGE,C_ORANGE_TXT,"Il reste entre le seuil critique et le seuil de vigilance."),
           ("Confortable",C_VERT,C_VERT_TXT,"Il reste plus que le seuil de vigilance."),
           ("Terminé",C_GRIS,C_GRIS_TXT,"Sous-tâche achevée : plus de décompte.")]

wb = load_workbook(SRC)
ws, db = wb["Suivi des tâches"], wb["Tableau de bord"]
rapport = []

# ---------------------------------------------------------------- 1. onglet Paramètres
if "Paramètres" in wb.sheetnames:
    del wb["Paramètres"]
pm = wb.create_sheet("Paramètres")
pm.sheet_view.showGridLines = False

def titre(row, txt, span=3):
    c = pm.cell(row=row, column=2, value=txt)
    c.font=F(12,True,col=C_TITRE); c.fill=fill(C_HEAD); c.border=BORDER
    c.alignment=Alignment(vertical="center", indent=1)
    pm.merge_cells(start_row=row,start_column=2,end_row=row,end_column=1+span)
    for k in range(3,2+span): pm.cell(row=row,column=k).border=BORDER
    pm.row_dimensions[row].height=24

def ligne(row, lib, val, expl, fmt=None, saisie=True):
    a=pm.cell(row=row,column=2,value=lib); b=pm.cell(row=row,column=3,value=val)
    c=pm.cell(row=row,column=4,value=expl)
    a.font=F(10,True); b.font=F(10,True,col=C_JAUNE_TXT); c.font=F(9,i=True,col=C_GRIS_TXT)
    a.fill=fill(C_BAND); b.fill=fill(C_JAUNE if saisie else C_WHITE); c.fill=fill(C_WHITE)
    for x in (a,b,c):
        x.border=BORDER; x.alignment=Alignment(vertical="center",wrap_text=True,indent=1)
    b.alignment=Alignment(horizontal="center",vertical="center")
    if fmt: b.number_format=fmt
    pm.row_dimensions[row].height=22

pm["B2"]="PARAMÈTRES & GUIDE D'UTILISATION"
pm["B2"].font=Font(name=FONT,size=16,bold=True,color=C_TITRE)
pm["B3"]=("NE PAS SUPPRIMER CET ONGLET : toutes les formules du classeur y renvoient. "
          "Le supprimer casse toutes les références du fichier. Le classeur est protégé contre "
          "cette suppression ; pour lever la protection, Révision > Protéger le classeur.")
pm["B3"].font=F(9,True,i=True,col=C_ROUGE_TXT)

r=5
titre(r,"1. SEUILS DE PILOTAGE"); r+=1
R_PROCHE,R_CRIT,R_VIGIL = r,r+1,r+2
ligne(R_PROCHE,"Fenêtre par défaut (jours)",7,
      "Sert à juger l'urgence quand la date de début n'est pas renseignée : la durée présumée vaut deux fois cette valeur.","0")
ligne(R_CRIT,"Seuil critique (part du temps restant)",0.25,
      "En dessous de cette part de la durée planifiée, l'ETA passe au rouge et l'alerte à « Critique ».","0%")
ligne(R_VIGIL,"Seuil de vigilance (part du temps restant)",0.50,
      "En dessous de cette part, l'ETA passe à l'orange et l'alerte à « Vigilance ».","0%")
r+=4
titre(r,"2. LIBELLÉS DES STATUTS"); r+=1
R_ST=r
for i,(lab,expl) in enumerate(STATUTS): ligne(r+i,f"Statut {i+1}",lab,expl)
r+=len(STATUTS)+1
titre(r,"3. LIBELLÉS DES PRIORITÉS"); r+=1
R_PR=r
for i,(lab,expl) in enumerate(PRIORITES): ligne(r+i,f"Priorité {i+1}",lab,expl)
r+=len(PRIORITES)+1
titre(r,"4. LIBELLÉS DES ALERTES (colonne calculée)"); r+=1
R_AL=r
for i,(lab,bg,fg,expl) in enumerate(ALERTES):
    ligne(r+i,f"Alerte {i+1}",lab,expl,saisie=False)
    cb=pm.cell(row=r+i,column=3); cb.fill=fill(bg); cb.font=F(10,True,col=fg)
r+=len(ALERTES)+1
R_GUIDE=r

NAMES={"SEUIL_FENETRE_J":f"$C${R_PROCHE}","SEUIL_CRITIQUE":f"$C${R_CRIT}","SEUIL_VIGILANCE":f"$C${R_VIGIL}",
       "ST_NON_DEM":f"$C${R_ST}","ST_ENCOURS":f"$C${R_ST+1}","ST_ATTENTE":f"$C${R_ST+2}","ST_TERMINE":f"$C${R_ST+3}",
       "STATUTS":f"$C${R_ST}:$C${R_ST+3}",
       "PR_HAUTE":f"$C${R_PR}","PR_MOYENNE":f"$C${R_PR+1}","PR_BASSE":f"$C${R_PR+2}",
       "PRIORITES":f"$C${R_PR}:$C${R_PR+2}",
       "AL_RETARD":f"$C${R_AL}","AL_CRITIQUE":f"$C${R_AL+1}","AL_VIGIL":f"$C${R_AL+2}",
       "AL_OK":f"$C${R_AL+3}","AL_TERMINE":f"$C${R_AL+4}"}
for n in list(wb.defined_names):
    if n in NAMES: del wb.defined_names[n]
for n,ref in NAMES.items():
    wb.defined_names.add(DefinedName(n, attr_text=f"Paramètres!{ref}"))
rapport.append(f"onglet Paramètres recréé, {len(NAMES)} plages nommées repointées (elles valaient #REF!)")

pm.column_dimensions["A"].width=2; pm.column_dimensions["B"].width=40
pm.column_dimensions["C"].width=18; pm.column_dimensions["D"].width=88

# ---------------------------------------------------------------- 2. ETA saisies en texte
for row in range(FIRST, ws.max_row+1):
    c = ws.cell(row=row, column=11)
    if isinstance(c.value, str) and c.value.strip():
        brut = c.value.strip()
        try:
            j, m, a = (int(x) for x in brut.replace("-", "/").split("/"))
            import calendar
            j = min(j, calendar.monthrange(a, m)[1])          # 31/09 -> 30/09
            c.value = dt.date(a, m, j)
            c.number_format = "DD/MM/YYYY"
            rapport.append(f"ligne {row} : ETA « {brut} » n'existe pas au calendrier, "
                           f"convertie en {c.value.strftime('%d/%m/%Y')} — à vérifier")
        except Exception:
            rapport.append(f"ligne {row} : ETA « {brut} » illisible, laissée telle quelle")

# ---------------------------------------------------------------- 3. formules du suivi
PB=f"$B${FIRST}:$B${FIN_PLAGE}"; PH=f"$H${FIRST}:$H${FIN_PLAGE}"
def ratio(r):
    return (f'IF(AND($J{r}<>"",$K{r}>$J{r}),($K{r}-TODAY())/($K{r}-$J{r}),'
            f'($K{r}-TODAY())/MAX(1,SEUIL_FENETRE_J*2))')

for r in range(FIRST, DERNIERE_FORMULE+1):
    nb  = f'COUNTIF({PB},$B{r})'
    fini= f'COUNTIFS({PB},$B{r},{PH},ST_TERMINE)'
    ws.cell(row=r,column=1, value=f'=IF($B{r}="","",COUNTA($B${FIRST}:$B{r}))')
    ws.cell(row=r,column=9, value=f'=IF($B{r}="","",IF({nb}=0,"",{fini}/{nb}))')
    ws.cell(row=r,column=13,value=f'=IF(OR($B{r}="",$K{r}="",$H{r}=ST_TERMINE),"",$K{r}-TODAY())')
    ws.cell(row=r,column=14,value=f'=IF(OR($L{r}="",$K{r}=""),"",$L{r}-$K{r})')
    ws.cell(row=r,column=15,value=(
        f'=IF($B{r}="","",IF($H{r}=ST_TERMINE,AL_TERMINE,IF($K{r}="","",'
        f'IF($K{r}<TODAY(),AL_RETARD,'
        f'IF({ratio(r)}<=SEUIL_CRITIQUE,AL_CRITIQUE,'
        f'IF({ratio(r)}<=SEUIL_VIGILANCE,AL_VIGIL,AL_OK))))))'))
    ws.cell(row=r,column=17,value=(
        f'=IF($B{r}="","",IF(COUNTIF($B${FIRST}:$B{r},$B{r})=1,MAX($Q$4:$Q{r-1})+1,""))'))
    band = C_BAND if (r-FIRST)%2 else C_WHITE
    for col in range(1,18):
        c=ws.cell(row=r,column=col)
        if c.font is None or c.font.name != FONT:
            c.font=F(10)
        if not c.fill or c.fill.fgColor.rgb in (None,"00000000"):
            c.fill=fill(band)
        c.border=BORDER
    for col in (8,10,11,12,16):
        ws.cell(row=r,column=col).fill=fill(C_JAUNE)
    for col in (1,7,8,9,10,11,12,13,14,15):
        ws.cell(row=r,column=col).alignment=Alignment(horizontal="center",vertical="center")
    ws.cell(row=r,column=9).number_format="0.0%"
    for col in (10,11,12): ws.cell(row=r,column=col).number_format="DD/MM/YYYY"
    ws.cell(row=r,column=13).number_format="0"
    ws.cell(row=r,column=14).number_format="+0;-0;0"
    for col in (1,9,13,14,15,17):
        ws.cell(row=r,column=col).font=F(10,True)
    if r > 33:
        ws.row_dimensions[r].height=20
rapport.append(f"formules du suivi réécrites lignes {FIRST} à {DERNIERE_FORMULE}, "
               f"déclenchées par la colonne « Projet » et non plus par « Sous-tâche »")
rapport.append(f"plages de calcul portées de la ligne 132 à la ligne {FIN_PLAGE}")

# ---------------------------------------------------------------- 4. contrôles et couleurs
ws.data_validations.dataValidation = []
dv_s=DataValidation(type="list",formula1="=STATUTS",allow_blank=True)
dv_p=DataValidation(type="list",formula1="=PRIORITES",allow_blank=True)
dv_d=DataValidation(type="date",operator="between",
                    formula1="DATE(2020,1,1)",formula2="DATE(2100,12,31)",allow_blank=True,
                    showErrorMessage=True,errorTitle="Date invalide",
                    error="Saisir une date réelle du calendrier, au format JJ/MM/AAAA. "
                          "Une date inexistante (31/09 par exemple) est refusée.")
for d in (dv_s,dv_p,dv_d): ws.add_data_validation(d)
P=lambda c: f"{c}{FIRST}:{c}{FIN_PLAGE}"
dv_s.add(P("H")); dv_p.add(P("G"))
for col in ("J","K","L"): dv_d.add(P(col))
rapport.append("contrôle de saisie ajouté sur les trois colonnes de dates : une date "
               "inexistante est désormais refusée à la frappe")

ws.conditional_formatting._cf_rules.clear()
for nom,bg,fg in [("ST_TERMINE",C_VERT,C_VERT_TXT),("ST_ENCOURS",C_BLEU,C_BLEU_TXT),
                  ("ST_ATTENTE",C_ORANGE,C_ORANGE_TXT),("ST_NON_DEM",C_GRIS,C_GRIS_TXT)]:
    ws.conditional_formatting.add(P("H"),FormulaRule(formula=[f'$H{FIRST}={nom}'],fill=fill(bg),font=F(10,True,col=fg)))
for nom,bg,fg in [("PR_HAUTE",C_ROUGE,C_ROUGE_TXT),("PR_MOYENNE",C_JAUNE,C_JAUNE_TXT),("PR_BASSE",C_VERT,C_VERT_TXT)]:
    ws.conditional_formatting.add(P("G"),FormulaRule(formula=[f'$G{FIRST}={nom}'],fill=fill(bg),font=F(10,True,col=fg)))
for nom,bg,fg in [("AL_RETARD",C_ROUGE,C_ROUGE_TXT),("AL_CRITIQUE",C_ROUGE,C_ROUGE_TXT),
                  ("AL_VIGIL",C_ORANGE,C_ORANGE_TXT),("AL_OK",C_VERT,C_VERT_TXT),("AL_TERMINE",C_GRIS,C_GRIS_TXT)]:
    for col in ("K","O"):
        ws.conditional_formatting.add(P(col),FormulaRule(formula=[f'$O{FIRST}={nom}'],fill=fill(bg),font=F(10,True,col=fg)))
ws.conditional_formatting.add(P("N"),FormulaRule(formula=[f'AND($N{FIRST}<>"",$N{FIRST}<=0)'],fill=fill(C_VERT),font=F(10,True,col=C_VERT_TXT)))
ws.conditional_formatting.add(P("N"),FormulaRule(formula=[f'AND($N{FIRST}<>"",$N{FIRST}>0)'],fill=fill(C_ROUGE),font=F(10,True,col=C_ROUGE_TXT)))
ws.conditional_formatting.add(P("I"),DataBarRule(start_type="num",start_value=0,end_type="num",end_value=1,
    color="A9D08E",showValue=True,minLength=None,maxLength=None))

ws.auto_filter.ref=f"A4:P{DERNIERE_FORMULE}"
ws.freeze_panes="C5"
ws.column_dimensions["Q"].hidden=True
ws.cell(row=4,column=9).comment=Comment(
    "Taux d'accomplissement de la tâche principale de cette ligne, rappelé sur chacune de "
    "ses lignes. Sous-tâches terminées divisées par nombre total de sous-tâches. Rien à "
    "saisir ici.","Suivi AGL",height=100,width=300)

# ---------------------------------------------------------------- 5. tableau de bord
def RG(c): return f"{SH}!${c}${FIRST}:${c}${FIN_PLAGE}"
SB,SG,SH_ = RG("B"),RG("G"),RG("H")
SETA,SREA,SECART,SAL,SQ = RG("K"),RG("L"),RG("N"),RG("O"),RG("Q")
NBT = f'COUNTIF({SB},"<>")'

KPI=[f"={NBT}", f"=COUNTIF({SH_},ST_TERMINE)", f"=COUNTIF({SH_},ST_ENCOURS)",
     f"=COUNTIF({SAL},AL_RETARD)", f"=COUNTIF({SAL},AL_CRITIQUE)",
     (f'=IF(COUNTIFS({SH_},ST_TERMINE,{SREA},"<>")=0,"—",'
      f'COUNTIFS({SH_},ST_TERMINE,{SREA},"<>",{SECART},"<=0")/COUNTIFS({SH_},ST_TERMINE,{SREA},"<>"))'),
     f"=IF({NBT}=0,0,COUNTIF({SH_},ST_TERMINE)/{NBT})",
     (f'=IF(COUNTIFS({SB},"<>",{SH_},"<>"&ST_TERMINE,{SETA},"<>")=0,"—",'
      f'_xlfn.MINIFS({SETA},{SB},"<>",{SH_},"<>"&ST_TERMINE,{SETA},"<>"))')]
for i,f_ in enumerate(KPI):
    db.cell(row=6,column=3+i,value=f_)

P1,PL = 10,39
for n in range(PL-P1+1):
    r=P1+n; k=f"$B{r}"
    db.cell(row=r,column=2, value=f'=IFERROR(INDEX({SB},MATCH({n+1},{SQ},0)),"")')
    db.cell(row=r,column=3, value=f'=IF({k}="","",COUNTIF({SB},{k}))')
    db.cell(row=r,column=4, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SH_},ST_TERMINE))')
    db.cell(row=r,column=5, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SH_},ST_ENCOURS))')
    db.cell(row=r,column=6, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SAL},AL_RETARD))')
    db.cell(row=r,column=7, value=f'=IF({k}="","",COUNTIFS({SB},{k},{SAL},AL_CRITIQUE))')
    db.cell(row=r,column=8, value=f'=IF({k}="","",IF($C{r}=0,0,$D{r}/$C{r}))')
    db.cell(row=r,column=9, value=(
        f'=IF({k}="","",IF(COUNTIFS({SB},{k},{SH_},"<>"&ST_TERMINE,{SETA},"<>")=0,"—",'
        f'_xlfn.MINIFS({SETA},{SB},{k},{SH_},"<>"&ST_TERMINE,{SETA},"<>")))'))
    db.cell(row=r,column=10,value=(
        f'=IF({k}="","",IF($H{r}>=1,ST_TERMINE,IF($F{r}>0,AL_RETARD,'
        f'IF($H{r}=0,ST_NON_DEM,ST_ENCOURS))))'))
for i,nom in enumerate(("PR_HAUTE","PR_MOYENNE","PR_BASSE")):
    r=43+i
    db.cell(row=r,column=3,value=f"=COUNTIF({SG},{nom})")
    db.cell(row=r,column=4,value=f'=IF({NBT}=0,0,$C{r}/{NBT})')
    db.cell(row=r,column=5,value=f"=COUNTIFS({SG},{nom},{SH_},ST_TERMINE)")
    db.cell(row=r,column=6,value=f"=COUNTIFS({SG},{nom},{SAL},AL_RETARD)")
rapport.append("tableau de bord recâblé sur les mêmes plages étendues")

# ---------------------------------------------------------------- 6. guide + protection
r=R_GUIDE
titre(r,"5. GUIDE D'UTILISATION"); r+=1
for a,b in [
 ("Ne pas supprimer cet onglet","Toutes les formules du classeur renvoient aux cellules jaunes "
   "ci-dessus. Supprimer l'onglet casse toutes les références du fichier. La structure du "
   "classeur est protégée pour empêcher cette suppression."),
 ("Où saisir","Dans l'onglet de suivi, seules les cellules à fond jaune : Statut, Date de début, "
   "ETA, Date de réalisation, Commentaires."),
 ("Règle d'avancement","Une sous-tâche vaut 100 % au statut Terminé et 0 % pour tout autre statut. "
   "Le taux d'une tâche principale est le nombre de ses sous-tâches terminées divisé par leur "
   "nombre total. Quatre sous-tâches dont deux terminées donnent 50 %."),
 ("Ce qui déclenche le calcul","La colonne « Projet ». Dès qu'elle porte un nom, la ligne est prise "
   "en compte, même si la colonne « Sous-tâche » est encore vide."),
 ("Ajouter des lignes",f"Les formules sont déjà posées jusqu'à la ligne {DERNIERE_FORMULE}. Au-delà, "
   f"sélectionner les colonnes calculées de la dernière ligne et tirer vers le bas : les plages "
   f"vont jusqu'à la ligne {FIN_PLAGE}, rien ne se casse."),
 ("Dates","Les trois colonnes de dates refusent une date inexistante au calendrier. Un 31 septembre "
   "sera rejeté à la frappe au lieu d'être enregistré en texte."),
 ("Couleur de l'ETA","Part de la durée planifiée encore disponible : (ETA − aujourd'hui) ÷ "
   "(ETA − date de début). Vert au-delà du seuil de vigilance, orange entre les deux seuils, rouge "
   "au seuil critique ou en dessous. Sans date de début, la durée présumée vaut deux fois la "
   "fenêtre par défaut."),
 ("Colonne masquée","La colonne Q numérote la première occurrence de chaque tâche principale et "
   "alimente la liste du tableau de bord. La laisser telle quelle."),
]:
    ca=pm.cell(row=r,column=2,value=a); cb=pm.cell(row=r,column=3,value=b)
    ca.font=F(10,True); cb.font=F(10)
    ca.fill=fill(C_BAND); cb.fill=fill(C_WHITE)
    ca.border=BORDER; cb.border=BORDER
    ca.alignment=Alignment(vertical="center",wrap_text=True,indent=1)
    cb.alignment=Alignment(vertical="top",wrap_text=True,indent=1)
    pm.merge_cells(start_row=r,start_column=3,end_row=r,end_column=4)
    pm.cell(row=r,column=4).border=BORDER
    pm.row_dimensions[r].height=44
    r+=1

pm.sheet_properties.tabColor="FFE699"
wb.security = WorkbookProtection(lockStructure=True)     # empêche la suppression d'onglet
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)

print("RÉPARATIONS")
for x in rapport: print("  -", x)
