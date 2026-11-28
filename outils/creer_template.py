#!/usr/bin/env python3
"""Outil de PACKAGING - ne fait pas partie du projet VBA.

Cree Template_Rapport.xltx. Le template d'origine n'etait pas dans les fichiers fournis et le poste
n'avait pas Excel : il est donc fabrique ici avec openpyxl. C'est un fichier Excel ordinaire, qu'on
peut ensuite retoucher a la main dans Excel (couleurs, polices, logo, position des blocs...) sans
toucher au code : la macro ne connait que les zones nommees R_xxx, pas les adresses ni les noms d'onglets.

usage : python3 creer_template.py ../livrable/Template_Rapport.xltx
"""
import sys

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName

GRIS = PatternFill("solid", fgColor="C0C0C0")
FIN = Side(style="thin")
CADRE = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)
F_EUR, F_EUR2, F_DATE = "#,##0", "#,##0.00", "dd/mm/yyyy"


def titre(ws, texte, sous_titre):
    ws["A1"] = texte
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = sous_titre
    ws["A2"].font = Font(italic=True, size=9)


def entete(cell, texte):
    cell.value = texte
    cell.font = Font(bold=True)
    cell.fill = GRIS
    cell.border = CADRE
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def mise_en_page(ws, paysage, lignes_titre=None):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if paysage else "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.oddFooter.center.text = "&A - page &P / &N"
    ws.oddFooter.right.text = "&D"
    if lignes_titre:
        ws.print_title_rows = lignes_titre


def nommer(wb, nom, ws, adresse):
    wb.defined_names[nom] = DefinedName(nom, attr_text=f"'{ws.title}'!{adresse}")


wb = openpyxl.Workbook()

# ---------------------------------------------------------------- Synthese
ws = wb.active
ws.title = "Synthese"
titre(ws, "Rapport de risque - Book d'options couvert en delta", "Desk dérivés actions - valeurs exportées du classeur de calcul, sans formule ni lien")
ws.column_dimensions["A"].width = 46
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 3
ws.column_dimensions["D"].width = 30
ws.column_dimensions["E"].width = 18
ws.column_dimensions["F"].width = 3

entete(ws["A4"], "Paramètres de la simulation")
entete(ws["B4"], "Valeur")
for i, (lib, fmt) in enumerate([("Date de début", F_DATE), ("Date de fin", F_DATE), ("Stratégie de couverture", "@"),
                                ("Coût de transaction (bp du montant traité)", "0.0"), ("Seuil Delta Cash (EUR, stratégie Bande)", F_EUR)]):
    ws.cell(5 + i, 1, lib).border = CADRE
    c = ws.cell(5 + i, 2)
    c.number_format, c.border, c.alignment = fmt, CADRE, Alignment(horizontal="right")
nommer(wb, "R_Param", ws, "$B$5")

entete(ws["D4"], "Grecques du book final")
entete(ws["E4"], "EUR")
for i, lib in enumerate(["Delta EUR (après couverture)", "Gamma EUR (pour 1 % de spot)", "Vega EUR (pour 1 point de vol)",
                         "Theta EUR (par jour)", "Rho EUR (pour 1 % de taux)"]):
    ws.cell(5 + i, 4, lib).border = CADRE
    c = ws.cell(5 + i, 5)
    c.number_format, c.border = F_EUR, CADRE
nommer(wb, "R_Grecques", ws, "$E$5")

entete(ws["A11"], "P&L de la période")
entete(ws["B11"], "EUR")
for lig in range(12, 24):                    # 12 lignes prêtes : le book + jusqu'à 11 portefeuilles
    ws.cell(lig, 2).number_format = F_EUR2
ws["A12"].font = ws["B12"].font = Font(bold=True)
nommer(wb, "R_PnL", ws, "$A$12")

entete(ws["A25"], "Commentaire")
nommer(wb, "R_Commentaire", ws, "$A$26")     # 5 lignes : A26 à A30

entete(ws["A32"], "P&L cumulé par composante (EUR) - barres empilées, une barre par séance")

# table du P&L cumulé (source du graphique), à droite de la zone imprimée
# (coin haut-gauche vide : Excel prend alors la 1re colonne comme axe et la 1re ligne comme noms de séries)
for j, lib in enumerate([None, "Delta", "Gamma", "Vega", "Theta", "Rho", "Residuel", "Couverture", "Couts", "Portage"]):
    entete(ws.cell(4, 8 + j), lib)
    ws.column_dimensions[openpyxl.utils.get_column_letter(8 + j)].width = 13
    for lig in range(5, 400):
        ws.cell(lig, 8 + j).number_format = F_DATE if j == 0 else F_EUR
nommer(wb, "R_Cumul", ws, "$H$4")

graphique = BarChart()
graphique.type = "col"
graphique.grouping = "stacked"
graphique.overlap = 100
graphique.gapWidth = 10
graphique.height, graphique.width = 11.5, 21.5
graphique.y_axis.number_format = "#,##0"
graphique.y_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
graphique.x_axis.number_format = "dd/mm/yy"
graphique.x_axis.tickLblPos = "low"
graphique.legend.position = "b"
graphique.add_data(Reference(ws, min_col=9, max_col=17, min_row=4, max_row=5), titles_from_data=True)
graphique.set_categories(Reference(ws, min_col=8, min_row=5, max_row=5))
ws.add_chart(graphique, "A33")
ws.print_area = "A1:F56"
mise_en_page(ws, paysage=False)

# ---------------------------------------------------------------- Portefeuilles
ws = wb.create_sheet("Portefeuilles")
titre(ws, "Comparaison des portefeuilles clients", "Ce que chaque profil de client (moneyness, fréquence) laisse comme risque au desk - P&L des options hors couverture")
for debut, fin, lib in ((2, 5, "Activité sur la période"), (6, 12, "P&L cumulé des options par composante (EUR)"), (13, 17, "Grecques en fin de période (EUR)")):
    ws.merge_cells(start_row=4, start_column=debut, end_row=4, end_column=fin)
    entete(ws.cell(4, debut), lib)
    for col in range(debut, fin + 1):
        ws.cell(4, col).border = CADRE
        ws.cell(4, col).fill = GRIS
colonnes = [("Portefeuille", "@", 26), ("Nb ouvertures", "0", 12), ("Nb débouclages", "0", 12), ("Moneyness moyenne", "0.000", 12),
            ("Primes nettes", F_EUR, 14), ("Delta", F_EUR, 13), ("Gamma", F_EUR, 13), ("Vega", F_EUR, 13), ("Theta", F_EUR, 13),
            ("Rho", F_EUR, 13), ("Résiduel", F_EUR, 13), ("P&L options", F_EUR, 14), ("Delta EUR", F_EUR, 14),
            ("Gamma EUR (1 %)", F_EUR, 14), ("Vega EUR (1 pt)", F_EUR, 14), ("Theta EUR (1 jour)", F_EUR, 14), ("Rho EUR (1 %)", F_EUR, 14)]
for j, (lib, fmt, larg) in enumerate(colonnes, start=1):
    entete(ws.cell(5, j), lib)
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = larg
    for lig in range(6, 30):
        ws.cell(lig, j).number_format = fmt
ws.row_dimensions[5].height = 32
nommer(wb, "R_Portefeuilles", ws, "$A$6")
mise_en_page(ws, paysage=True)

# ---------------------------------------------------------------- les 4 onglets recopiés du classeur de calcul
for nom, zone, texte, sous in (
        ("Attribution_PnL", "R_Attribution", "Attribution du P&L, jour par jour",
         "Lignes additives du book (options par grecque, couverture, coûts, portage), contrôle = somme des lignes - variation de valeur ; puis détail par portefeuille"),
        ("Scenarios", "R_Scenarios", "Matrices de scénarios spot x vol à la date finale",
         "P&L par rapport à la situation de base, couverture incluse - vert = gain, rouge = perte"),
        ("Position_Finale", "R_Position", "Position à la date finale",
         "Options vivantes par portefeuille puis sous-jacent, couverture, cash, total du book et récapitulatif du delta résiduel par sous-jacent"),
        ("Journal", "R_Journal", "Journal des événements",
         "Trades, échéances et ajustements de couverture de la période, avec leur montant cash")):
    ws = wb.create_sheet(nom)
    titre(ws, texte, sous)
    nommer(wb, zone, ws, "$A$4")
    ws.freeze_panes = "B5" if nom == "Attribution_PnL" else "A5"
    mise_en_page(ws, paysage=True, lignes_titre="4:4")
    if nom == "Attribution_PnL":
        # une soixantaine de colonnes : illisible sur 1 page de large -> on laisse défiler, date répétée à gauche
        ws.sheet_properties.pageSetUpPr.fitToPage = False
        ws.page_setup.scale = 70
        ws.print_title_cols = "A:A"

ordre = ["Synthese", "Attribution_PnL", "Scenarios", "Position_Finale", "Journal", "Portefeuilles"]
wb._sheets = [wb[n] for n in ordre]
wb.active = 0
wb.template = True
wb.save(sys.argv[1])
print("template cree :", sys.argv[1])
