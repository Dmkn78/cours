#!/usr/bin/env python3
"""Outil de TEST - ne fait pas partie du projet VBA.

Rejoue sur le classeur livre les manipulations qu'un correcteur peut faire (renommer / deplacer des
onglets, ajouter / supprimer des lignes, changer la periode, donnees invalides, relances...) et compare
les chiffres a la replique Python independante (audit_moteur.py).

Les macros sont executees par LibreOffice, pas par Excel : voir les limites dans pilote_lo.py.

usage : python3 tests_robustesse.py <dossier livrable> <dossier de travail> [sortie.md]
"""
import datetime as dt
import os
import shutil
import sys
import time

import openpyxl

ICI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ICI)
sys.path.insert(0, os.path.dirname(ICI))
import audit_moteur  # noqa: E402
from pilote_lo import Pilote  # noqa: E402

LIVRABLE, TRAVAIL = sys.argv[1], sys.argv[2]
SORTIE = sys.argv[3] if len(sys.argv) > 3 else None
CLASSEUR = "VBQ_Book_Options.xlsm"
EPOQUE = dt.datetime(1899, 12, 30)
resultats = []


def serie(d):
    return float((d - EPOQUE).days)


def noter(nom, attendu, obtenu, ok):
    resultats.append((nom, attendu, obtenu, "OK" if ok else "ECHEC"))
    print(f"[{'OK' if ok else 'ECHEC'}] {nom}\n      attendu : {attendu}\n      obtenu  : {obtenu}", flush=True)


def copie(nom):
    d = os.path.join(TRAVAIL, nom)
    shutil.rmtree(d, ignore_errors=True)
    os.makedirs(d)
    for f in os.listdir(LIVRABLE):
        if f.endswith((".xlsm", ".xlsx", ".xltx")) and not f.startswith("Rapport_"):
            shutil.copy(os.path.join(LIVRABLE, f), d)
    return d


def ouvrir(nom):
    d = copie(nom)
    p = Pilote()
    p.ouvrir(os.path.join(d, CLASSEUR))
    return p, d


def regler(p, **params):
    for nom, v in params.items():
        cell = p.param(nom)
        if isinstance(v, dt.datetime):
            cell.setValue(serie(v))
        elif isinstance(v, (int, float)):
            cell.setValue(float(v))
        else:
            cell.setString(v)


def dernier_log(p):
    return p.valeurs("shLogs")[-1]


def bouton(p, macro):
    """lance une macro de bouton, comme l'utilisateur. Une erreur VBA ne remonte pas jusqu'a Python :
    on la lit la ou le classeur l'ecrit, dans la feuille Logs. Renvoie (message du bilan, None) ou (None, erreur)"""
    p.appeler("modPipeline." + macro)
    log = dernier_log(p)
    if log[1] == "ERREUR":
        return None, log[3]
    return log[3], None


def importer(p):
    for macro in ("BtnImporterMarche", "BtnImporterBlotter"):
        r, e = bouton(p, macro)
        assert e is None, e


def simu(p):
    return bouton(p, "BtnLancerSimu")


def bilan_simu(p):
    a = p.valeurs("shAttrib")
    j = p.valeurs("shJournal")
    return {"nb_jours": len(a) - 1, "valeur": a[-1][15], "ecarts": sum(1 for l in a[1:] if l[14] != "OK"),
            "nb_evts": len(j) - 1, "nb_couv": sum(1 for l in j[1:] if l[1] == "Couverture"),
            "frais": sum(l[8] for l in j[1:] if isinstance(l[8], float)), "premiere": a[1][0], "derniere": a[-1][0]}


def reference(strat="Quotidienne", debut=dt.datetime(2026, 1, 2), fin=dt.datetime(2026, 6, 30), cout=5, seuil=50000):
    ssj, marche = audit_moteur.charger_marche(os.path.join(LIVRABLE, "donnees_marche_delta_hedging.xlsx"))
    trades = audit_moteur.charger_blotter(os.path.join(LIVRABLE, "blotter_commun.xlsx"))
    return audit_moteur.simuler(ssj, marche, trades, debut, fin, strat, cout, seuil)


JANV = dict(P_DateDebut=dt.datetime(2026, 1, 2), P_DateFin=dt.datetime(2026, 1, 30))
DIAG = '''Option VBASupport 1
Option Explicit
Public Function EtatExcel() As String
    EtatExcel = Application.ScreenUpdating & "/" & Application.EnableEvents & "/" & (Application.Calculation = xlCalculationAutomatic) & "/" & Application.DisplayAlerts
End Function
'''

# ---------------------------------------------------------------- T01 chaine complete + rapport
t0 = time.time()
p, d = ouvrir("t01")
try:
    r, e = p.appeler("modPipeline.BtnToutExecuter")
    b = bilan_simu(p)
    ref = reference()
    noter("T01a Tout executer (bouton), periode entiere, Quotidienne : valeur finale = replique Python",
          f"{ref['valeur_finale']:.2f} EUR, 125 seances, 0 jour en ecart, {ref['nb_rebal']} ajustements",
          f"{b['valeur']:.2f} EUR, {b['nb_jours']} seances, {b['ecarts']} jour en ecart, {b['nb_couv']} ajustements",
          abs(b["valeur"] - ref["valeur_finale"]) < 0.01 and b["nb_jours"] == 125 and b["ecarts"] == 0 and b["nb_couv"] == ref["nb_rebal"])
    rapport = os.path.join(d, "Rapport_Book_20260630.xlsx")
    f, nbf, nbg = p.lire_rapport(rapport)
    s = f["Synthese"]
    noter("T01b Rapport cree, nomme d'apres la date finale, valeurs seules",
          "Rapport_Book_20260630.xlsx, 6 onglets, 0 formule, 1 graphique, PnL book = valeur finale",
          f"{os.path.basename(rapport) if os.path.exists(rapport) else 'ABSENT'}, {len(f)} onglets, {nbf} formule, {nbg} graphique, PnL book {s[11][1]:.2f}",
          os.path.exists(rapport) and len(f) == 6 and nbf == 0 and nbg == 1 and abs(s[11][1] - ref["valeur_finale"]) < 0.01)
    cum = s[128]
    noter("T01c Synthese : PnL cumule par composante = replique Python",
          ", ".join(f"{k} {ref['cumul'][k]:.0f}" for k in ("delta", "gamma", "vega", "theta", "rho", "resid", "couv", "frais", "portage")),
          ", ".join(f"{v:.0f}" for v in cum[8:17]),
          all(abs(cum[8 + i] - ref["cumul"][k]) < 0.01 for i, k in enumerate(("delta", "gamma", "vega", "theta", "rho", "resid", "couv", "frais", "portage"))))
    pos = p.valeurs("shPosition")
    recap = [l for l in pos if l[0] in ("AIR.PA", "BNP.PA", "MC.PA", "TTE.PA", "^STOXX50E")]
    noter("T01d Position finale : delta residuel nul par ssj apres couverture quotidienne, total book = valeur finale",
          "5 lignes de recap, |delta residuel| < 0.01 EUR, TOTAL BOOK = valeur finale",
          f"{len(recap)} lignes, max |residuel| = {max(abs(l[3]) for l in recap):.6f}, TOTAL BOOK = {[l for l in pos if l[0] == 'TOTAL BOOK'][0][12]:.2f}",
          len(recap) == 5 and max(abs(l[3]) for l in recap) < 0.01 and abs([l for l in pos if l[0] == "TOTAL BOOK"][0][12] - b["valeur"]) < 0.01)
    tr = p.valeurs("shTrades")
    noter("T01e Controle des prix d'exec du blotter (tolerance 1e-4)", "184 trades OK, 0 ECART",
          f"{sum(1 for l in tr[1:] if l[20] == 'OK')} OK, {sum(1 for l in tr[1:] if l[20] == 'ECART')} ECART, ecart max {max(abs(l[19]) for l in tr[1:]):.1e}",
          sum(1 for l in tr[1:] if l[20] == "OK") == 184)

    # ------------------------------------------------------------ T10 relance : 2e passage identique
    r, e = p.appeler("modPipeline.BtnToutExecuter")
    b2 = bilan_simu(p)
    logs = p.valeurs("shLogs")
    noter("T10 Relancer Tout executer une 2e fois : memes resultats, pas de lignes en double, logs conserves",
          f"valeur {b['valeur']:.2f}, {b['nb_evts']} evenements, {b['nb_jours']} seances ; 8 lignes de log (2 passages x 4 etapes)",
          f"valeur {b2['valeur']:.2f}, {b2['nb_evts']} evenements, {b2['nb_jours']} seances ; {len(logs) - 1} lignes de log",
          b2 == b and len(logs) - 1 == 8)

    # ------------------------------------------------------------ T15 tests internes + T16 fonction dans une cellule
    r, e = p.appeler("modTests.LancerTests")
    noter("T15 Tests internes du classeur (modTests.LancerTests : pricer + regles)", "Tous les tests passent.", str(dernier_log(p)[3]),
          dernier_log(p)[3] == "Tous les tests passent.")
    c = p.cellule("shLogs", "H1")
    c.setFormula('=BS_PRIX(100;105;0.5;0.02;0.2;"Call")')
    p.doc.calculateAll()
    attendu = audit_moteur.bs(100, 105, 0.5, 0.02, 0.2, "Call")[0]
    noter("T16 Fonction BS_Prix utilisee comme formule dans une cellule", f"{attendu:.6f}",
          f"{c.getValue():.6f}" + ("" if c.getError() == 0 else f" (erreur LibreOffice {c.getError()} : {c.getString()})"), abs(c.getValue() - attendu) < 1e-6)
    c.setString("")
finally:
    p.quitter()

# ---------------------------------------------------------------- T02 les 2 autres strategies
for strat, seuil in (("Hebdomadaire", 50000), ("Bande de delta", 50000)):
    p, d = ouvrir("t02")
    try:
        importer(p)
        regler(p, P_Strat=strat, P_SeuilDeltaCash=seuil)
        r, e = simu(p)
        b = bilan_simu(p)
        ref = reference(strat, seuil=seuil)
        noter(f"T02 Strategie {strat} (seuil {seuil}) : valeur finale et nb d'ajustements = replique Python",
              f"{ref['valeur_finale']:.2f} EUR, {ref['nb_rebal']} ajustements, frais {ref['frais']:.2f}, 0 jour en ecart",
              f"{b['valeur']:.2f} EUR, {b['nb_couv']} ajustements, frais {b['frais']:.2f}, {b['ecarts']} jour en ecart" + (f" [{e}]" if e else ""),
              e is None and abs(b["valeur"] - ref["valeur_finale"]) < 0.01 and b["nb_couv"] == ref["nb_rebal"] and b["ecarts"] == 0)
    finally:
        p.quitter()

# ---------------------------------------------------------------- T03/T04/T11 onglets renommes, deplaces, feuille active
p, d = ouvrir("t03")
try:
    regler(p, **JANV)
    r, e = p.appeler("modPipeline.BtnToutExecuter")
    base = bilan_simu(p)
    ref = reference(fin=JANV["P_DateFin"])
    noter("T07a Periode raccourcie (02/01 au 30/01/2026) : le nb de seances et les resultats suivent",
          f"{ref['nb_jours']} seances, valeur {ref['valeur_finale']:.2f}", f"{base['nb_jours']} seances, valeur {base['valeur']:.2f}",
          base["nb_jours"] == ref["nb_jours"] and abs(base["valeur"] - ref["valeur_finale"]) < 0.01)
    nouveaux = {"shParam": "Mes reglages", "shMarche": "Data marché", "shTrades": "Blotter du desk", "shLogs": "Trace",
                "shJournal": "Evts", "shAttrib": "PnL explique", "shPosition": "Stock final", "shScenarios": "Stress", "shNotice": "Lisez-moi"}
    for code, nom in nouveaux.items():
        p.feuille(code).Name = nom
    r, e = p.appeler("modPipeline.BtnToutExecuter")
    b = bilan_simu(p)
    noter("T03 Tous les onglets renommes puis Tout executer", f"memes resultats : {base['valeur']:.2f}, {base['nb_evts']} evenements",
          f"{b['valeur']:.2f}, {b['nb_evts']} evenements ; onglets = {list(p.doc.Sheets.ElementNames)}", b == base)
    noms = list(p.doc.Sheets.ElementNames)
    for i, nom in enumerate(reversed(noms)):
        p.doc.Sheets.moveByName(nom, i)
    p.doc.CurrentController.setActiveSheet(p.feuille("shJournal"))
    r, e = p.appeler("modPipeline.BtnToutExecuter")
    b = bilan_simu(p)
    noter("T04 + T11 Ordre des onglets inverse et feuille active = Journal, puis Tout executer", f"memes resultats : {base['valeur']:.2f}",
          f"{b['valeur']:.2f} ; ordre = {list(p.doc.Sheets.ElementNames)[:3]}...", b == base and list(p.doc.Sheets.ElementNames) == list(reversed(noms)))
    f, nbf, nbg = p.lire_rapport(os.path.join(d, "Rapport_Book_20260130.xlsx"))
    noter("T03b Le rapport garde les noms d'onglets du sujet meme si ceux du classeur ont change",
          "Synthese, Attribution_PnL, Scenarios, Position_Finale, Journal, Portefeuilles", ", ".join(f), list(f) == ["Synthese", "Attribution_PnL", "Scenarios", "Position_Finale", "Journal", "Portefeuilles"])
    p.feuille("shTrades").getCellByPosition(10, 5).setString("beaucoup")       # Quantite de la ligne 6
    r, e = simu(p)
    noter("T03c Message d'erreur : il cite le nom ACTUEL de l'onglet renomme", "ERREUR ... 'Blotter du desk ligne 6, colonne Quantite : nombre attendu.'",
          str(dernier_log(p)[1:]), dernier_log(p)[1] == "ERREUR" and "Blotter du desk ligne 6, colonne Quantite" in dernier_log(p)[3])
finally:
    p.quitter()

# ---------------------------------------------------------------- T07 periode au milieu : l'histoire est rejouee
p, d = ouvrir("t07")
try:
    importer(p)
    r, e = simu(p)
    complet = p.valeurs("shAttrib")
    cible = serie(dt.datetime(2026, 4, 30))
    valeur_3004 = [l[15] for l in complet[1:] if l[0] == cible][0]
    pnl_fenetre = sum(l[12] for l in complet[1:] if serie(dt.datetime(2026, 3, 2)) <= l[0] <= cible)
    regler(p, P_DateDebut=dt.datetime(2026, 3, 2), P_DateFin=dt.datetime(2026, 4, 30))
    r, e = simu(p)
    b = bilan_simu(p)
    a = p.valeurs("shAttrib")
    noter("T07b Periode 02/03 au 30/04/2026 : les trades d'avant sont rejoues, on retrouve le book du run complet",
          f"valeur au 30/04 = {valeur_3004:.2f}, PnL de la fenetre = {pnl_fenetre:.2f}, 0 jour en ecart",
          f"valeur au 30/04 = {b['valeur']:.2f}, PnL de la fenetre = {sum(l[12] for l in a[1:]):.2f}, {b['ecarts']} jour en ecart, {b['nb_jours']} seances",
          abs(b["valeur"] - valeur_3004) < 0.01 and abs(sum(l[12] for l in a[1:]) - pnl_fenetre) < 0.01 and b["ecarts"] == 0)
    regler(p, P_DateDebut=dt.datetime(2026, 1, 2), P_DateFin=dt.datetime(2026, 12, 31))
    r, e = simu(p)
    b = bilan_simu(p)
    noter("T07c Date de fin apres la derniere seance de marche : on s'arrete a la derniere seance, avec une alerte",
          "125 seances jusqu'au 30/06/2026 + ALERTE dans les logs",
          f"{b['nb_jours']} seances, derniere = {(EPOQUE + dt.timedelta(days=b['derniere'])).strftime('%d/%m/%Y')}, alerte = {[l[3] for l in p.valeurs('shLogs') if l[2] == 'CalerPeriode'][-1:]}",
          b["nb_jours"] == 125 and any(l[2] == "CalerPeriode" and l[1] == "ALERTE" for l in p.valeurs("shLogs")))
finally:
    p.quitter()

# ---------------------------------------------------------------- T05/T06 lignes ajoutees / supprimees
p, d = ouvrir("t05")
try:
    regler(p, **JANV)
    importer(p)
    r, e = simu(p)
    base = bilan_simu(p)
    ft = p.feuille("shTrades")
    tr = p.valeurs("shTrades")
    n = len(tr)
    # ajout d'un trade : copie de T001 (ouverture du 02/01) sous un nouvel ID
    src = ft.getCellRangeByPosition(0, 1, 17, 1).getDataArray()[0]
    ligne = list(src)
    ligne[0] = "T999"
    ft.getCellRangeByPosition(0, n, 17, n).setDataArray((tuple(ligne),))
    for col in (4, 9):
        ft.getCellByPosition(col, n).NumberFormat = ft.getCellByPosition(col, 1).NumberFormat
    r, e = simu(p)
    b = bilan_simu(p)
    noter("T05a Ajout d'une ligne dans Trades (T999, copie de T001) : prise en compte sans rien changer d'autre",
          f"{base['nb_evts'] + 1} evenements au moins (1 ouverture de plus), 0 jour en ecart, T999 dans la position finale",
          f"{b['nb_evts']} evenements, {b['ecarts']} jour en ecart, T999 present = {any(l[0] == 'T999' for l in p.valeurs('shPosition'))}" + (f" [{e}]" if e else ""),
          e is None and b["nb_evts"] >= base["nb_evts"] + 1 and b["ecarts"] == 0 and any(l[0] == "T999" for l in p.valeurs("shPosition")))
    ft.Rows.removeByIndex(n, 1)
    # suppression de 9 lignes de Trades (T020 a T028 = lignes 21 a 29) : la simu de janvier se recalcule
    ft.Rows.removeByIndex(20, 9)
    r, e = simu(p)
    b = bilan_simu(p) if e is None else None
    noter("T06a Suppression de 9 lignes de Trades (T020 a T028) : les resultats se recalculent",
          f"moins de {base['nb_evts']} evenements, 0 jour en ecart", f"{b['nb_evts']} evenements, {b['ecarts']} jour en ecart" if b else str(e)[:160],
          b is not None and b["nb_evts"] < base["nb_evts"] and b["ecarts"] == 0)
    # ... mais en allant jusqu'a fin fevrier, le debouclage T039 (10/02) ne trouve plus son ouverture T026
    regler(p, P_DateFin=dt.datetime(2026, 2, 27))
    r, e = simu(p)
    noter("T06a' Meme classeur jusqu'au 27/02 : un debouclage restant vise une ouverture supprimee",
          "arret propre avec un message qui nomme le debouclage et l'ouverture manquante (T026)", str(e)[:200],
          e is not None and "ouverture T026 introuvable" in e)
    regler(p, **JANV)
    importer(p)
    fm = p.feuille("shMarche")
    ma = p.valeurs("shMarche")
    # suppression d'une seance sans trade ni echeance (08/01 a un trade ; on prend le 09/01/2026)
    jours_trades = {l[4] for l in p.valeurs("shTrades")[1:]}
    cible = [i for i, l in enumerate(ma) if i > 0 and serie(dt.datetime(2026, 1, 5)) < l[0] < serie(dt.datetime(2026, 1, 30)) and l[0] not in jours_trades][0]
    date_suppr = EPOQUE + dt.timedelta(days=ma[cible][0])
    fm.Rows.removeByIndex(cible, 1)
    r, e = simu(p)
    b = bilan_simu(p)
    noter(f"T06b Suppression d'une seance de Marche sans trade ({date_suppr.strftime('%d/%m/%Y')})",
          f"{base['nb_jours'] - 1} seances, 0 jour en ecart (le portage et le theta couvrent 1 jour de plus)",
          f"{b['nb_jours']} seances, {b['ecarts']} jour en ecart" + (f" [{e}]" if e else ""), e is None and b["nb_jours"] == base["nb_jours"] - 1 and b["ecarts"] == 0)
    # suppression de la seance d'un trade -> on ne peut pas passer le trade : erreur claire
    ma = p.valeurs("shMarche")
    cible = [i for i, l in enumerate(ma) if i > 0 and l[0] == serie(dt.datetime(2026, 1, 8))][0]
    fm.Rows.removeByIndex(cible, 1)
    r, e = simu(p)
    noter("T06c Suppression de la seance du 08/01/2026 alors que des trades sont dates de ce jour",
          "arret propre : '... (T008) : pas de seance de marche le 08/01/2026.'", str(e)[:200], e is not None and "pas de seance de marche le 08/01/2026" in e)
    # ajout d'une seance a la fin de Marche + suppression de la seance d'une echeance
    importer(p)
    regler(p, P_DateDebut=dt.datetime(2026, 1, 2), P_DateFin=dt.datetime(2026, 2, 27))
    r, e = simu(p)
    b0 = bilan_simu(p)
    # le 20/02 il y a aussi 2 trades : on les retire d'abord, sinon c'est le cas T06c
    ft = p.feuille("shTrades")
    tr = p.valeurs("shTrades")
    for i in reversed([i for i, l in enumerate(tr) if i > 0 and l[4] == serie(dt.datetime(2026, 2, 20))]):
        ft.Rows.removeByIndex(i, 1)
    ma = p.valeurs("shMarche")
    cible = [i for i, l in enumerate(ma) if i > 0 and l[0] == serie(dt.datetime(2026, 2, 20))][0]
    p.feuille("shMarche").Rows.removeByIndex(cible, 1)
    r, e = simu(p)
    b = bilan_simu(p)
    alertes = [l[3] for l in p.valeurs("shLogs") if l[2] == "ReglerEcheances"]
    noter("T06d Suppression de la seance du 20/02/2026 (jour d'echeance de 11 options, les 2 trades de ce jour retires)",
          "les options sont reglees a la seance suivante, avec une alerte par option ; 0 jour en ecart",
          f"{b['nb_jours']} seances (au lieu de {b0['nb_jours']}), {b['ecarts']} jour en ecart, {len(alertes)} alertes, ex : {alertes[0][:110] if alertes else ''}" + (f" [{e}]" if e else ""),
          e is None and b["ecarts"] == 0 and len(alertes) > 0)
    # ajout d'une seance au bout de Marche (copie de la derniere, datee du lendemain ouvre)
    importer(p)
    fm = p.feuille("shMarche")
    ma = p.valeurs("shMarche")
    n = len(ma)
    ligne = list(fm.getCellRangeByPosition(0, n - 1, 11, n - 1).getDataArray()[0])
    ligne[0] = serie(dt.datetime(2026, 7, 1))
    fm.getCellRangeByPosition(0, n, 11, n).setDataArray((tuple(ligne),))
    regler(p, P_DateDebut=dt.datetime(2026, 6, 1), P_DateFin=dt.datetime(2026, 7, 1))
    r, e = simu(p)
    b = bilan_simu(p)
    noter("T05b Ajout d'une seance au bout de Marche (01/07/2026) et date de fin au 01/07",
          "derniere seance simulee = 01/07/2026, 0 jour en ecart",
          f"derniere = {(EPOQUE + dt.timedelta(days=b['derniere'])).strftime('%d/%m/%Y')}, {b['nb_jours']} seances, {b['ecarts']} jour en ecart" + (f" [{e}]" if e else ""),
          e is None and b["derniere"] == serie(dt.datetime(2026, 7, 1)) and b["ecarts"] == 0)
finally:
    p.quitter()

# ---------------------------------------------------------------- T08 donnees d'entree modifiees
p, d = ouvrir("t08")
try:
    regler(p, **JANV)
    importer(p)
    r, e = simu(p)
    base = bilan_simu(p)
    regler(p, P_CoutTransac=10)
    r, e = simu(p)
    b = bilan_simu(p)
    ref = reference(fin=JANV["P_DateFin"], cout=10)
    noter("T08a Cout de transaction passe de 5 a 10 bp : les frais doublent, la valeur suit la replique",
          f"frais {2 * base['frais']:.2f}, valeur {ref['valeur_finale']:.2f}", f"frais {b['frais']:.2f}, valeur {b['valeur']:.2f}",
          abs(b["frais"] - 2 * base["frais"]) < 0.01 and abs(b["valeur"] - ref["valeur_finale"]) < 0.01)
    regler(p, P_CoutTransac=5)
    # grilles de chocs allongees : 1 choc de spot et 1 choc de vol en plus
    fp = p.feuille("shParam")
    l_spot, l_vol = p.param("P_ChocsSpot").RangeAddress.StartRow, p.param("P_ChocsVol").RangeAddress.StartRow
    fp.getCellByPosition(8, l_spot).setValue(0.3)
    fp.getCellByPosition(6, l_vol).setValue(15)
    r, e = simu(p)
    sc = p.valeurs("shScenarios")
    noter("T13 Grilles de chocs allongees (+30 % de spot, +15 points de vol) : les matrices s'agrandissent",
          "6 matrices de 8 lignes x 6 colonnes, PnL nul au point (0 ; 0)",
          f"{sum(1 for l in sc if 'PnL vs base' in str(l[0]))} matrices, entete = {sc[1]}, lignes de la 1re = {sum(1 for l in sc[2:11] if isinstance(l[0], float))}, centre = {sc[5][3]}" + (f" [{e}]" if e else ""),
          e is None and len(sc[1]) == 7 and sc[1][6] == "+15 pts" and isinstance(sc[9][0], float) and sc[9][0] == 0.3 and sc[5][3] == 0)
    fp.getCellByPosition(8, l_spot).setString("")
    fp.getCellByPosition(6, l_vol).setString("")
    # un spot modifie dans Marche : les resultats changent, le controle PnL tient toujours
    fm = p.feuille("shMarche")
    ma = p.valeurs("shMarche")
    lig = [i for i, l in enumerate(ma) if i > 0 and l[0] == serie(dt.datetime(2026, 1, 15))][0]
    fm.getCellByPosition(2, lig).setValue(ma[lig][2] * 1.05)
    r, e = simu(p)
    b = bilan_simu(p)
    noter("T08b Un spot modifie a la main dans Marche (+5 % sur AIR.PA le 15/01)", "valeur finale differente, 0 jour en ecart de controle",
          f"valeur {b['valeur']:.2f} (avant {base['valeur']:.2f}), {b['ecarts']} jour en ecart", e is None and abs(b["valeur"] - base["valeur"]) > 1 and b["ecarts"] == 0)
finally:
    p.quitter()

# ---------------------------------------------------------------- T09 donnees invalides + T12 etat d'Excel apres erreur
p, d = ouvrir("t09")
try:
    lib = p.doc.BasicLibraries.getByName("VBAProject")
    lib.insertByName("ZDiag", DIAG)
    regler(p, **JANV)
    importer(p)
    r, e = simu(p)
    etat_normal, _ = p.appeler("ZDiag.EtatExcel")
    fm, ft, fp = p.feuille("shMarche"), p.feuille("shTrades"), p.feuille("shParam")
    ma = p.valeurs("shMarche")
    lig = [i for i, l in enumerate(ma) if i > 0 and l[0] == serie(dt.datetime(2026, 1, 15))][0]

    def cas(nom, casser, reparer, attendu):
        casser()
        p.appeler("modPipeline.BtnLancerSimu")
        log = dernier_log(p)
        etat, _ = p.appeler("ZDiag.EtatExcel")
        vide = len(p.valeurs("shAttrib")) <= 1
        noter(nom, f"ERREUR dans les logs avec '{attendu}', resultats vides (pas de vieux chiffres), Excel remis en etat ({etat_normal})",
              f"{log[1]} : {log[3][:150]} | resultats vides = {vide} | etat = {etat}",
              log[1] == "ERREUR" and attendu in log[3] and vide and etat == etat_normal)
        reparer()

    v = ma[lig][2]
    cas("T09a Donnee invalide : du texte dans un spot de Marche", lambda: fm.getCellByPosition(2, lig).setString("n/a"),
        lambda: fm.getCellByPosition(2, lig).setValue(v), f"Marche ligne {lig + 1}, colonne Spot AIR.PA : nombre attendu")
    cas("T09b Donnee invalide : un spot negatif", lambda: fm.getCellByPosition(2, lig).setValue(-5),
        lambda: fm.getCellByPosition(2, lig).setValue(v), "spot et vol de AIR.PA doivent etre > 0")
    cas("T09c Donnee invalide : type d'option 'Kall' dans Trades", lambda: ft.getCellByPosition(6, 2).setString("Kall"),
        lambda: ft.getCellByPosition(6, 2).setString("Call"), "type 'Kall' inconnu")
    cas("T09d Donnee invalide : une quantite vide dans Trades", lambda: ft.getCellByPosition(10, 3).setString(""),
        lambda: ft.getCellByPosition(10, 3).setValue(-5670), "colonne Quantite : nombre attendu")
    cas("T09e Parametre invalide : strategie inconnue", lambda: regler(p, P_Strat="Mensuelle"), lambda: regler(p, P_Strat="Quotidienne"), "Strategie inconnue")
    cas("T09f Parametre invalide : date de fin avant la date de debut", lambda: regler(p, P_DateFin=dt.datetime(2025, 12, 1)),
        lambda: regler(p, **JANV), "La date de fin doit etre apres la date de debut")
    c_choc = fp.getCellByPosition(3, p.param("P_ChocsSpot").RangeAddress.StartRow)
    cas("T09g Parametre invalide : un choc de spot non numerique", lambda: c_choc.setString("moins cinq"), lambda: c_choc.setValue(-0.05), "P_ChocsSpot : choc no 3 non numerique")
    cas("T09h Parametre invalide : cout de transaction negatif", lambda: regler(p, P_CoutTransac=-1), lambda: regler(p, P_CoutTransac=5), "P_CoutTransac : la valeur ne peut pas etre negative")
    id3 = ft.getCellByPosition(0, 3).getString()
    cas("T09i Donnee invalide : deux trades avec le meme ID", lambda: ft.getCellByPosition(0, 3).setString("T001"),
        lambda: ft.getCellByPosition(0, 3).setString(id3), "ID en double")
    r, e = p.appeler("modPipeline.BtnLancerSimu")
    b = bilan_simu(p)
    noter("T12 Apres ces erreurs, une fois les donnees reparees, la simu repart normalement",
          "INFO LancerSimu, 0 jour en ecart", f"{dernier_log(p)[1]} {dernier_log(p)[2]}, {b['ecarts']} jour en ecart, valeur {b['valeur']:.2f}",
          dernier_log(p)[1] == "INFO" and b["ecarts"] == 0)
    # ecart de prix : on fausse un prix d'exec -> signale, pas bloquant ; la prime suit le prix d'exec
    prix = ft.getCellByPosition(16, 1).getValue()
    ft.getCellByPosition(16, 1).setValue(prix + 0.01)
    r, e = simu(p)
    tr = p.valeurs("shTrades")
    logs = p.valeurs("shLogs")
    noter("T09j Prix d'exec fausse de 0.01 sur T001 : ecart signale (colonne Controle + alerte), simu non bloquee",
          "T001 en ECART, 1 alerte VerifPrixBlotter, 1 alerte Prime_cash, controle PnL toujours OK",
          f"T001 = {tr[1][20]} (ecart {tr[1][19]:.4f}), alertes = {[l[2] for l in logs[-4:] if l[1] == 'ALERTE']}, {bilan_simu(p)['ecarts']} jour en ecart" + (f" [{e}]" if e else ""),
          e is None and tr[1][20] == "ECART" and any(l[2] == "VerifPrixBlotter" for l in logs[-4:]) and bilan_simu(p)["ecarts"] == 0)
finally:
    p.quitter()

# ---------------------------------------------------------------- T14 fichiers source reorganises
d = copie("t14")
wb = openpyxl.load_workbook(os.path.join(d, "donnees_marche_delta_hedging.xlsx"))
for nom in ("Spots", "Vols"):
    ws = wb[nom]
    lignes = [list(r) for r in ws.iter_rows(values_only=True)]
    ordre = [0, 5, 3, 1, 4, 2]                 # colonnes des tickers melangees
    for i, l in enumerate(lignes, start=1):
        for j, k in enumerate(ordre, start=1):
            ws.cell(i, j).value = l[k]
wb.move_sheet("Taux", offset=-2)
wb.save(os.path.join(d, "donnees_marche_delta_hedging.xlsx"))
wb = openpyxl.load_workbook(os.path.join(d, "blotter_commun.xlsx"))
ws = wb["Blotter"]
lignes = [list(r) for r in ws.iter_rows(values_only=True)]
ordre = list(reversed(range(18)))              # colonnes du blotter a l'envers
formats = [ws.cell(2, j + 1).number_format for j in range(18)]
for i, l in enumerate(lignes, start=1):
    for j, k in enumerate(ordre, start=1):
        ws.cell(i, j).value = l[k]
        ws.cell(i, j).number_format = formats[k]
wb.save(os.path.join(d, "blotter_commun.xlsx"))
p = Pilote()
try:
    p.ouvrir(os.path.join(d, CLASSEUR))
    regler(p, **JANV)
    importer(p)
    r, e = simu(p)
    b = bilan_simu(p)
    ref = reference(fin=JANV["P_DateFin"])
    noter("T14 Fichiers source reorganises (tickers dans un autre ordre, onglets deplaces, colonnes du blotter a l'envers)",
          f"memes resultats : valeur {ref['valeur_finale']:.2f}, {ref['nb_jours']} seances",
          f"valeur {b['valeur']:.2f}, {b['nb_jours']} seances ; titres Marche = {p.valeurs('shMarche')[0][2:5]}..., Trades = {p.valeurs('shTrades')[0][:3]}..." + (f" [{e}]" if e else ""),
          e is None and abs(b["valeur"] - ref["valeur_finale"]) < 0.01 and p.valeurs("shTrades")[0][:3] == ["ID", "Portefeuille", "Nature"])
finally:
    p.quitter()

# ---------------------------------------------------------------- bilan
nb_ok = sum(1 for r in resultats if r[3] == "OK")
print(f"\n{nb_ok} / {len(resultats)} tests OK en {time.time() - t0:.0f} s")
if SORTIE:
    with open(SORTIE, "w", encoding="utf-8") as f:
        f.write("| Test | Attendu | Obtenu | Verdict |\n|---|---|---|---|\n")
        for nom, attendu, obtenu, verdict in resultats:
            f.write("| " + " | ".join(str(x).replace("|", "/").replace("\n", " ") for x in (nom, attendu, obtenu, verdict)) + " |\n")
