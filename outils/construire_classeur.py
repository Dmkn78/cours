#!/usr/bin/env python3
"""Outil de PACKAGING - ne fait pas partie du projet VBA.

Pourquoi cet outil : le poste ou le projet a ete restructure n'avait pas Excel. Il fallait donc un
moyen de remettre les modules VBA (dossier src/vba) dans le classeur sans passer par l'editeur VBE.

Deux usages :
  1) construction initiale a partir du classeur d'origine (VBQ_23-11-2026_scenarios.xlsm) :
       python3 construire_classeur.py --base ORIGINE.xlsm --src ../src/vba --notice ../docs/NOTICE_UTILISATEUR.txt \
               --sortie ../livrable/VBQ_Book_Options.xlsm
     -> remplace le projet VBA, renomme les CodeNames (shParam...), rebranche les boutons,
        vide les onglets de resultats, transforme Controles en Logs, ajoute l'onglet Notice.
     Les feuilles restent celles faites dans Excel : on ne retouche que le strict necessaire.
  2) mise a jour du VBA seul dans un classeur deja construit :
       python3 construire_classeur.py --maj-vba ../livrable/VBQ_Book_Options.xlsm --src ../src/vba

Dans Excel on n'a pas besoin de cet outil : on modifie le code dans VBE comme d'habitude.
Le conteneur OLE de vbaProject.bin est ecrit par LibreOffice (necessaire pour lancer l'outil).
"""
import argparse
import math
import glob
import os
import re
import subprocess
import sys
import time
import zipfile

import olefile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ovba  # noqa: E402

# CodeName, nom d'onglet, partie XML dans le classeur d'origine (None = feuille creee par l'outil)
FEUILLES = [
    ("shNotice", "Notice", None),
    ("shParam", "Parametres", "sheet1.xml"),
    ("shMarche", "Marche", "sheet2.xml"),
    ("shTrades", "Trades", "sheet3.xml"),
    ("shJournal", "Journal", "sheet5.xml"),
    ("shAttrib", "Attribution_PnL", "sheet6.xml"),
    ("shPosition", "Position_Finale", "sheet7.xml"),
    ("shScenarios", "Scenarios", "sheet8.xml"),
    ("shLogs", "Logs", "sheet4.xml"),
]
FEUILLES_RESULTATS = ("sheet2.xml", "sheet3.xml", "sheet4.xml", "sheet5.xml", "sheet6.xml", "sheet7.xml", "sheet8.xml")
MACROS_BOUTONS = {"ImportDonnees": "BtnImporterMarche", "ImporterBlotter": "BtnImporterBlotter",
                  "LancerSimulation": "BtnLancerSimu", "GenererRapport": "BtnGenererRapport",
                  "ExecuterTout": "BtnToutExecuter"}
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


# ------------------------------------------------------------------ projet VBA
def lire_sources(dossier):
    """[(nom, est_document, texte)] dans l'ordre : ThisWorkbook, feuilles, modules standard"""
    standards = sorted(os.path.basename(f)[:-4] for f in glob.glob(os.path.join(dossier, "mod*.bas")))     # ordre de VBE
    modules = [("ThisWorkbook", True)] + [(code, True) for code, _, _ in FEUILLES] + [(m, False) for m in standards]
    res = []
    for nom, est_doc in modules:
        chemin = os.path.join(dossier, nom + (".cls" if est_doc else ".bas"))
        texte = open(chemin, encoding="utf-8").read()
        assert texte.startswith(f'Attribute VB_Name = "{nom}"'), chemin
        texte.encode("ascii")           # sources 100 % ASCII : aucun souci d'accent a l'import dans VBE
        res.append((nom, est_doc, texte))
    return res


def ecrire_ole(flux_racine, flux_vba):
    """assemble le fichier compose OLE avec l'implementation de LibreOffice ; renvoie les octets"""
    import uno
    profil = "/tmp/lo_profile_build"
    port = 2019
    proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore", "--nologo", "--nodefault",
                             f"-env:UserInstallation=file://{profil}", f"--accept=socket,host=127.0.0.1,port={port};urp;"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        ctx = None
        for _ in range(120):
            try:
                ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        if ctx is None:
            raise RuntimeError("LibreOffice ne repond pas")
        smgr = ctx.ServiceManager

        def flux(data):
            s = smgr.createInstanceWithContext("com.sun.star.io.SequenceInputStream", ctx)
            s.initialize((uno.ByteSequence(data),))
            return s

        tmp_vba = smgr.createInstanceWithContext("com.sun.star.io.TempFile", ctx)
        vba = smgr.createInstanceWithArgumentsAndContext("com.sun.star.embed.OLESimpleStorage", (tmp_vba, True), ctx)
        for nom, data in flux_vba.items():
            vba.insertByName(nom, flux(data))
        vba.commit()
        tmp = smgr.createInstanceWithContext("com.sun.star.io.TempFile", ctx)
        racine = smgr.createInstanceWithArgumentsAndContext("com.sun.star.embed.OLESimpleStorage", (tmp, True), ctx)
        for nom, data in flux_racine.items():
            racine.insertByName(nom, flux(data))
        racine.insertByName("VBA", vba)
        racine.commit()
        tmp.getOutputStream().flush()
        tmp.seek(0)
        _, data = tmp.getInputStream().readBytes(None, 50_000_000)
        try:
            ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx).terminate()
        except Exception:
            pass
        return bytes(data.value)
    finally:
        time.sleep(1)
        proc.kill()


def construire_vba(vba_origine, sources):
    """nouveau vbaProject.bin : memes infos projet et references que l'original, modules de src/vba"""
    ole = olefile.OleFileIO(vba_origine)
    project = ole.openstream("PROJECT").read().decode(ovba.CP)
    entete = ovba.lire_entete_dir(ovba.decompress(ole.openstream("VBA/dir").read()))
    ole.close()
    modules = [(nom, est_doc) for nom, est_doc, _ in sources]
    flux_vba = {"dir": ovba.compress(ovba.flux_dir(entete, modules)), "_VBA_PROJECT": ovba.FLUX_VBA_PROJECT}
    for nom, _, texte in sources:
        flux_vba[nom] = ovba.compress(ovba.source_module(texte))
    flux_racine = {"PROJECT": ovba.flux_project(project, modules), "PROJECTwm": ovba.flux_projectwm(modules)}
    return ecrire_ole(flux_racine, flux_vba)


def verifier_vba(vba_bin, sources):
    """relit le projet ecrit (olefile + oletools, 2 lecteurs independants de notre code) et compare aux sources"""
    import io
    from oletools import olevba
    ole = olefile.OleFileIO(io.BytesIO(vba_bin))
    presents = {"/".join(e) for e in ole.listdir()}
    for nom, _, texte in sources:
        assert "VBA/" + nom in presents, nom
        relu = bytes(olevba.decompress_stream(bytearray(ole.openstream("VBA/" + nom).read())))
        assert relu == ovba.source_module(texte), "module different apres relecture : " + nom
    assert not [p for p in presents if "__SRP" in p]
    ole.close()


# ------------------------------------------------------------------ petites retouches XML
def echapper(texte):
    return texte.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def col_num(ref):
    lettres = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in lettres:
        n = n * 26 + ord(ch) - 64
    return n


def xml_cellule(ref, valeur, style):
    s = f' s="{style}"' if style is not None else ""
    if valeur is None:
        return f'<c r="{ref}"{s}/>'
    if isinstance(valeur, (int, float)):
        return f'<c r="{ref}"{s}><v>{valeur}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{echapper(valeur)}</t></is></c>'


def poser_cellule(xml, ref, valeur, style="garder"):
    """ecrit une cellule (texte en chaine incorporee). style="garder" = on conserve le style existant"""
    lig = int(re.search(r"\d+", ref).group(0))
    motif_c = re.compile(r'<c r="%s"(?: [^>]*?)?(?:/>|>.*?</c>)' % ref, re.S)
    m = motif_c.search(xml)
    if m:
        if style == "garder":
            ms = re.search(r' s="(\d+)"', m.group(0).split(">")[0])
            style = int(ms.group(1)) if ms else None
        return xml[:m.start()] + xml_cellule(ref, valeur, style) + xml[m.end():]
    if style == "garder":
        style = None
    nouvelle = xml_cellule(ref, valeur, style)
    mr = re.search(r'<row r="%d"(?: [^>]*?)?(?:/>|>.*?</row>)' % lig, xml, re.S)
    if mr:
        row = mr.group(0)
        ouverture = re.sub(r' spans="[^"]*"', "", row[:row.index(">") + 1].replace("/>", ">"))
        corps = row[row.index(">") + 1:-len("</row>")] if row.endswith("</row>") else ""
        cells = re.findall(r'<c r="[A-Z]+\d+"(?: [^>]*?)?(?:/>|>.*?</c>)', corps, re.S)
        avant = [c for c in cells if col_num(re.search(r'r="([A-Z]+)', c).group(1)) < col_num(ref)]
        apres = [c for c in cells if c not in avant]
        return xml[:mr.start()] + ouverture + "".join(avant) + nouvelle + "".join(apres) + "</row>" + xml[mr.end():]
    # ligne absente : on l'insere a sa place
    nouvelle_ligne = f'<row r="{lig}">{nouvelle}</row>'
    for m2 in re.finditer(r'<row r="(\d+)"', xml):
        if int(m2.group(1)) > lig:
            return xml[:m2.start()] + nouvelle_ligne + xml[m2.start():]
    return xml.replace("</sheetData>", nouvelle_ligne + "</sheetData>")


def vider_feuille(xml):
    """onglet de resultats remis a blanc : c'est la macro qui le remplit et le met en forme"""
    xml = re.sub(r"<sheetData>.*?</sheetData>|<sheetData/>", "<sheetData/>", xml, flags=re.S)
    xml = re.sub(r"<cols>.*?</cols>", "", xml, flags=re.S)
    xml = re.sub(r"<conditionalFormatting.*?</conditionalFormatting>", "", xml, flags=re.S)
    xml = re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1"/>', xml)
    xml = re.sub(r"<sheetViews>.*?</sheetViews>", '<sheetViews><sheetView workbookViewId="0"/></sheetViews>', xml, flags=re.S)
    return xml


def ajouter_styles(styles):
    """ajoute les quelques styles de la Notice a la fin des tables existantes ; renvoie (xml, indices)"""
    def compter(tag):
        return int(re.search(r'<%s count="(\d+)"' % tag, styles).group(1))

    def ajouter(tag, elements):
        nonlocal styles
        n = compter(tag)
        styles = styles.replace(f'<{tag} count="{n}"', f'<{tag} count="{n + len(elements)}"', 1)
        styles = styles.replace(f"</{tag}>", "".join(elements) + f"</{tag}>", 1)
        return n

    f0 = ajouter("fonts", ['<font><b/><sz val="14"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'])
    g0 = ajouter("fills", ['<fill><patternFill patternType="solid"><fgColor rgb="FFCCFFCC"/><bgColor indexed="64"/></patternFill></fill>',
                           '<fill><patternFill patternType="solid"><fgColor rgb="FFFF99CC"/><bgColor indexed="64"/></patternFill></fill>'])
    haut = '<alignment vertical="top" wrapText="1"/>'
    x0 = ajouter("cellXfs", [
        f'<xf numFmtId="0" fontId="{f0}" fillId="0" borderId="0" xfId="0" applyFont="1"/>',                                          # titre
        '<xf numFmtId="0" fontId="5" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>',  # section
        f'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">{haut}</xf>',                                # paragraphe
        f'<xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">{haut}</xf>',   # tableau, colonne A
        f'<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">{haut}</xf>',                 # tableau, colonne B
        f'<xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">{haut}</xf>',   # legende : saisie
        f'<xf numFmtId="0" fontId="5" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{haut}</xf>',  # legende : en-tete
        f'<xf numFmtId="0" fontId="0" fillId="{g0}" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">{haut}</xf>',      # legende : gain
        f'<xf numFmtId="0" fontId="0" fillId="{g0 + 1}" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">{haut}</xf>',  # legende : perte
    ])
    noms = ["titre", "section", "texte", "tabA", "tabB", "saisie", "entete", "gain", "perte"]
    st = {n: x0 + i for i, n in enumerate(noms)}

    # feuille Parametres : bandeau, sections, cases de saisie jaunes, aide en gris, statuts
    MARINE, BLEU, JAUNE, GRIS, TRAIT = "FF1F3864", "FFD9E1F2", "FFFFF2CC", "FFF2F2F2", "FFBFBFBF"
    calibri = '<name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'
    f1 = ajouter("fonts", [f'<font><b/><sz val="16"/><color rgb="FFFFFFFF"/>{calibri}',
                           f'<font><i/><sz val="10"/><color rgb="FF595959"/>{calibri}',
                           f'<font><b/><sz val="11"/><color rgb="{MARINE}"/>{calibri}',
                           f'<font><i/><sz val="10"/><color rgb="{MARINE}"/>{calibri}',
                           f'<font><sz val="10"/><color rgb="FF404040"/>{calibri}'])
    plein = lambda rgb: f'<fill><patternFill patternType="solid"><fgColor rgb="{rgb}"/><bgColor indexed="64"/></patternFill></fill>'    # noqa: E731
    g1 = ajouter("fills", [plein(MARINE), plein(BLEU), plein(JAUNE), plein(GRIS)])
    cote = lambda nom, mis: f'<{nom} style="thin"><color rgb="{TRAIT}"/></{nom}>' if mis else f"<{nom}/>"    # noqa: E731
    bord = lambda gauche, droite: ("<border>" + cote("left", gauche) + cote("right", droite) + cote("top", True)    # noqa: E731
                                   + cote("bottom", True) + "<diagonal/></border>")
    b1 = ajouter("borders", [bord(True, True), bord(True, False), bord(False, False), bord(False, True)])
    assert 'numFmtId="181"' not in styles
    ajouter("numFmts", ['<numFmt numFmtId="181" formatCode="\\+0.0;\\-0.0;0"/>'])
    centre = '<alignment horizontal="center" vertical="center"/>'
    retrait = '<alignment horizontal="left" vertical="center" indent="1"/>'

    def xf(police=0, fond=0, bordure=0, fmt=0, alignement=retrait):
        return (f'<xf numFmtId="{fmt}" fontId="{police}" fillId="{fond}" borderId="{bordure}" xfId="0" applyNumberFormat="1" '
                f'applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{alignement}</xf>')

    saisie = lambda fmt: xf(fond=g1 + 2, bordure=b1, fmt=fmt, alignement=centre)    # noqa: E731
    param = {
        "p_titre": xf(police=f1, fond=g1), "p_aide_haut": xf(police=f1 + 1), "p_aide": xf(police=f1 + 1),
        "p_section": xf(police=f1 + 2, fond=g1 + 1), "p_section_note": xf(police=f1 + 3, fond=g1 + 1),
        "p_libelle": xf(), "p_libelle_gras": xf(police=5),
        "p_date": saisie(169), "p_texte": saisie(0), "p_general": saisie(0), "p_milliers": saisie(3),
        "p_dec4": saisie(164), "p_dec2": saisie(2), "p_pct": saisie(10), "p_chocspot": saisie(171), "p_chocvol": saisie(181),
        "p_fichier_g": xf(fond=g1 + 2, bordure=b1 + 1), "p_fichier_m": xf(fond=g1 + 2, bordure=b1 + 2),
        "p_fichier_d": xf(fond=g1 + 2, bordure=b1 + 3),
        "p_statut": xf(police=f1 + 4, fond=g1 + 3),
    }
    x1 = ajouter("cellXfs", list(param.values()))
    st.update({n: x1 + i for i, n in enumerate(param)})
    return styles, st


def feuille_notice(chemin_notice, st):
    """feuille Notice (A4 portrait, 2 colonnes) a partir d'un texte balise tres simple :
       '# ' titre, '## ' section, 'A | B' ligne de tableau ([saisie] [entete] [gain] [perte] = case coloree), sinon paragraphe"""
    LARG_A, LARG_B = 30, 84
    lignes_xml, fusions, n = [], [], 0
    for brut in open(chemin_notice, encoding="utf-8").read().splitlines():
        ligne = brut.rstrip()
        n += 1
        if not ligne:
            lignes_xml.append(f'<row r="{n}" ht="6" customHeight="1"/>')
            continue
        if ligne.startswith("## "):
            lignes_xml.append(f'<row r="{n}" ht="18" customHeight="1">' + xml_cellule(f"A{n}", ligne[3:], st["section"])
                              + xml_cellule(f"B{n}", None, st["section"]) + "</row>")
        elif ligne.startswith("# "):
            lignes_xml.append(f'<row r="{n}" ht="22" customHeight="1">' + xml_cellule(f"A{n}", ligne[2:], st["titre"]) + "</row>")
        elif " | " in ligne:
            a, b = [x.strip() for x in ligne.split(" | ", 1)]
            style_a = st["tabA"]
            m = re.match(r"\[(saisie|entete|gain|perte)\] ?", a)
            if m:
                style_a, a = st[m.group(1)], a[m.end():]
            nb = max(math.ceil(len(a) / (LARG_A - 2)), math.ceil(len(b) / (LARG_B - 2)), 1)
            lignes_xml.append(f'<row r="{n}" ht="{15 * nb}" customHeight="1">' + xml_cellule(f"A{n}", a, style_a)
                              + xml_cellule(f"B{n}", b, st["tabB"]) + "</row>")
        else:
            nb = max(math.ceil(len(ligne) / (LARG_A + LARG_B - 4)), 1)
            lignes_xml.append(f'<row r="{n}" ht="{15 * nb}" customHeight="1">' + xml_cellule(f"A{n}", ligne, st["texte"])
                              + xml_cellule(f"B{n}", None, st["texte"]) + "</row>")
            fusions.append(f'<mergeCell ref="A{n}:B{n}"/>')
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           f'<worksheet xmlns="{NS_MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           '<sheetPr codeName="shNotice"><pageSetUpPr fitToPage="1"/></sheetPr>'
           f'<dimension ref="A1:B{n}"/>'
           '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'
           '<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/>'
           f'<cols><col min="1" max="1" width="{LARG_A}" customWidth="1"/><col min="2" max="2" width="{LARG_B}" customWidth="1"/></cols>'
           "<sheetData>" + "".join(lignes_xml) + "</sheetData>"
           + (f'<mergeCells count="{len(fusions)}">' + "".join(fusions) + "</mergeCells>" if fusions else "")
           + '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
           '<pageSetup paperSize="9" orientation="portrait" fitToHeight="0"/>'
           '<headerFooter><oddFooter>&amp;CNotice utilisateur - page &amp;P / &amp;N</oddFooter></headerFooter>'
           "</worksheet>")
    return xml, n


# ------------------------------------------------------------------ feuille Parametres
# La feuille est decrite ligne par ligne. Les plages nommees (P_ = parametre, E_ = statut), les
# validations, la place des 5 boutons et celle des notes en decoulent : le VBA ne connait que les noms.
CHOCS_SPOT = [-0.2, -0.1, -0.05, 0, 0.05, 0.1, 0.2]
CHOCS_VOL = [-10, -5, 0, 5, 10]
PARAM = [
    ("titre", "Book d'options couvert en delta"),
    ("aide", "Cellules jaunes = à saisir. Les traitements se lancent dans l'ordre, de haut en bas. Mode d'emploi : onglet Notice."),
    ("vide",),
    ("section", "Simulation", ""),
    ("param", "Date de début", "P_DateDebut", 46024, "date", "1re séance du calcul (jj/mm/aaaa)"),
    ("param", "Date de fin", "P_DateFin", 46203, "date", "dernière séance du calcul"),
    ("param", "Stratégie de couverture", "P_Strat", "Quotidienne", "texte", "liste : Quotidienne, Hebdomadaire ou Bande de delta"),
    ("param", "Coût de transaction", "P_CoutTransac", 5, "general", "bp du montant traité à chaque ajustement de couverture"),
    ("param", "Seuil Delta Cash", "P_SeuilDeltaCash", 50000, "milliers", "€, sert seulement à la stratégie Bande de delta"),
    ("vide",),
    ("section", "Contrôles", ""),
    ("param", "Tolérance prix d'exécution", "P_TolerancePrix", 0.0001, "dec4", "écart admis entre le prix du blotter et le prix Black-Scholes recalculé"),
    ("param", "Tolérance contrôle P&L", "P_ToleranceControle", 0.01, "dec2", "€, écart admis entre le P&L expliqué et la variation de valeur du book"),
    ("param", "Plancher de vol", "P_PlancherVol", 0.01, "pct", "vol minimale gardée après un choc de vol (scénarios)"),
    ("vide",),
    ("section", "Scénarios", "pour ajouter un choc : l'écrire à droite du dernier, sans case vide entre deux"),
    ("grille", "Chocs de spot (variation relative)", "P_ChocsSpot", CHOCS_SPOT, "chocspot"),
    ("grille", "Chocs de vol (points de vol)", "P_ChocsVol", CHOCS_VOL, "chocvol"),
    ("vide",),
    ("section", "Fichiers", "nom seul si le fichier est dans le dossier du classeur, sinon chemin complet"),
    ("fichier", "Données de marché", "P_FichierMarche", "donnees_marche_delta_hedging.xlsx"),
    ("fichier", "Blotter", "P_FichierBlotter", "blotter_commun.xlsx"),
    ("fichier", "Template du rapport", "P_FichierTemplate", "Template_Rapport.xltx"),
    ("fichier", "Dossier du rapport (vide = dossier du classeur)", "P_DossierRapport", None),
    ("vide",),
    ("section", "Traitements", "à droite de chaque bouton : date et bilan du dernier passage"),
    ("bouton", "1. Importer le marché", "E_Marche"),
    ("bouton", "2. Importer le blotter", "E_Blotter"),
    ("bouton", "3. Lancer la simulation", "E_Simu"),
    ("bouton", "4. Générer le rapport (relance la simulation)", "E_Rapport"),
    ("bouton", "Tout exécuter (étapes 1 à 4)", None),
]
LIBELLES_BOUTONS = ["Importer le marché", "Importer le blotter", "Lancer la simulation", "Générer le rapport", "Tout exécuter"]
HAUTEURS = {"titre": 30, "aide": 18, "vide": 9, "section": 20, "param": 19.5, "grille": 19.5, "fichier": 19.5, "bouton": 25.5}
LARGEURS = [44, 26] + [11.5] * 6            # colonnes A a H
DER_COL = "H"
# un bouton = dans la colonne B, a 6 px des bords de sa cellule (px -> EMU : x 9525)
BTN_PX = (6, 3, 181, 30)                     # gauche, haut, droite, bas
# ancienne cellule d'une note du classeur d'origine -> nom de la plage ou elle va (None = libelle en colonne A)
NOTES = {"B2": ("P_DateDebut", "B"), "B14": ("P_FichierMarche", "B"), "B15": ("P_FichierBlotter", "B"), "A17": ("P_DossierRapport", "A")}


def feuille_parametres(xml, st):
    """reconstruit la feuille Parametres ; renvoie (xml, {nom de plage: reference}, [lignes des boutons])"""
    lettres = "ABCDEFGH"
    lignes, noms, lig_boutons, n = [], {}, [], 0
    for desc in PARAM:
        n += 1
        genre = desc[0]
        c = []
        if genre == "titre":
            c = [xml_cellule(f"A{n}", desc[1], st["p_titre"])] + [xml_cellule(f"{x}{n}", None, st["p_titre"]) for x in lettres[1:]]
        elif genre == "aide":
            c = [xml_cellule(f"A{n}", desc[1], st["p_aide_haut"])]
        elif genre == "section":
            c = [xml_cellule(f"A{n}", desc[1], st["p_section"]), xml_cellule(f"B{n}", None, st["p_section"]),
                 xml_cellule(f"C{n}", desc[2] or None, st["p_section_note"])]
            c += [xml_cellule(f"{x}{n}", None, st["p_section"]) for x in lettres[3:]]
        elif genre == "param":
            _, libelle, nom, valeur, style, aide = desc
            c = [xml_cellule(f"A{n}", libelle, st["p_libelle"]), xml_cellule(f"B{n}", valeur, st["p_" + style]),
                 xml_cellule(f"C{n}", aide, st["p_aide"])]
            noms[nom] = f"$B${n}"
        elif genre == "grille":
            _, libelle, nom, valeurs, style = desc
            c = [xml_cellule(f"A{n}", libelle, st["p_libelle"])]
            c += [xml_cellule(f"{lettres[1 + i]}{n}", v, st["p_" + style]) for i, v in enumerate(valeurs)]
            noms[nom] = f"$B${n}:${lettres[len(valeurs)]}${n}"
        elif genre == "fichier":
            _, libelle, nom, valeur = desc
            c = [xml_cellule(f"A{n}", libelle, st["p_libelle"]), xml_cellule(f"B{n}", valeur, st["p_fichier_g"])]
            c += [xml_cellule(f"{x}{n}", None, st["p_fichier_m"]) for x in lettres[2:-1]]
            c += [xml_cellule(f"{DER_COL}{n}", None, st["p_fichier_d"])]
            noms[nom] = f"$B${n}"
        elif genre == "bouton":
            _, libelle, nom = desc
            c = [xml_cellule(f"A{n}", libelle, st["p_libelle_gras" if nom is None else "p_libelle"])]
            if nom:
                c += [xml_cellule(f"{x}{n}", None, st["p_statut"]) for x in lettres[2:]]
                noms[nom] = f"$C${n}"
            lig_boutons.append(n)
        lignes.append(f'<row r="{n}" ht="{HAUTEURS[genre]}" customHeight="1">' + "".join(c) + "</row>")
    assert len(lig_boutons) == len(MACROS_BOUTONS)

    cell = lambda nom: noms[nom].replace("$", "")        # noqa: E731
    dv = [
        ('type="list"', cell("P_Strat"), '<formula1>"Quotidienne,Hebdomadaire,Bande de delta"</formula1>'),
        ('type="date" operator="greaterThan"', cell("P_DateDebut") + " " + cell("P_DateFin"), "<formula1>36526</formula1>"),
        ('type="decimal" operator="greaterThanOrEqual"', cell("P_CoutTransac"), "<formula1>0</formula1>"),
        ('type="decimal" operator="greaterThan"', " ".join(cell(x) for x in ("P_SeuilDeltaCash", "P_TolerancePrix", "P_ToleranceControle")),
         "<formula1>0</formula1>"),
        ('type="decimal"', cell("P_PlancherVol"), "<formula1>0</formula1><formula2>1</formula2>"),
    ]
    validations = f'<dataValidations count="{len(dv)}">' + "".join(
        f'<dataValidation {t} allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="{ref}">{f}</dataValidation>'
        for t, ref, f in dv) + "</dataValidations>"

    # on garde l'enveloppe d'origine (espaces de noms, dessin, boutons) et on refait le contenu
    tete = xml[:xml.index("<sheetPr")]
    queue = xml[xml.index("<pageMargins"):]
    for ancienne, nouvelle in MACROS_BOUTONS.items():
        assert f'macro="[0]!{ancienne}"' in queue, ancienne
        queue = queue.replace(f'macro="[0]!{ancienne}"', f'macro="[0]!{nouvelle}"')
    queue = re.sub(r"<pageSetup [^>]*/>", '<pageSetup paperSize="9" orientation="landscape" r:id="rId1"/>', queue, count=1)
    ancres = iter(lig_boutons)
    queue, nb = re.subn(r"<from>.*?</from><to>.*?</to>", lambda m: ancre_bouton(next(ancres), ""), queue, flags=re.S)
    assert nb == len(lig_boutons), nb
    cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(LARGEURS))
    xml = (tete + '<sheetPr codeName="shParam"><pageSetUpPr fitToPage="1"/></sheetPr>'
           f'<dimension ref="A1:{DER_COL}{n}"/>'
           f'<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><selection activeCell="{cell("P_Strat")}" sqref="{cell("P_Strat")}"/></sheetView></sheetViews>'
           '<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/>'
           f"<cols>{cols}</cols><sheetData>" + "".join(lignes) + "</sheetData>" + validations + queue)
    return xml, noms, lig_boutons


def ancre_bouton(lig, prefixe="xdr:"):
    """ancre d'un bouton (dessin et controle de la feuille) : colonne B de la ligne lig"""
    g, h, d, b = (v * 9525 for v in BTN_PX)
    p = "xdr:"
    coin = lambda dx, dy: f"<{p}col>1</{p}col><{p}colOff>{dx}</{p}colOff><{p}row>{lig - 1}</{p}row><{p}rowOff>{dy}</{p}rowOff>"    # noqa: E731
    return f"<{prefixe}from>{coin(g, h)}</{prefixe}from><{prefixe}to>{coin(d, b)}</{prefixe}to>"


def replacer_boutons_et_notes(drawing, vml, notes, noms, lig_boutons):
    """deplace les 5 boutons et les 4 notes de cellule vers la nouvelle mise en page, renomme les boutons"""
    ancres = iter(lig_boutons)
    drawing, nb = re.subn(r"<xdr:from>.*?</xdr:from><xdr:to>.*?</xdr:to>", lambda m: ancre_bouton(next(ancres)), drawing, flags=re.S)
    assert nb == len(lig_boutons), nb
    anciens = re.findall(r"<a:t>([^<]*)</a:t>", drawing)
    assert len(anciens) == len(LIBELLES_BOUTONS), anciens
    for ancien, nouveau in zip(anciens, LIBELLES_BOUTONS):
        assert drawing.count(f"<a:t>{ancien}</a:t>") == 1 and vml.count(f">{ancien}</font>") == 1, ancien
        drawing = drawing.replace(f"<a:t>{ancien}</a:t>", f"<a:t>{nouveau}</a:t>")
        vml = vml.replace(f">{ancien}</font>", f">{nouveau}</font>")

    # VML : une forme par note (x:Row / x:Column, base 0) puis une par bouton, dans l'ordre du fichier
    cible = {}
    for ancienne, (nom, col) in NOTES.items():
        lig = int(re.search(r"\d+", noms[nom]).group(0))
        cible[ancienne] = (col, lig)
        assert f'<comment ref="{ancienne}"' in notes, ancienne
    notes = re.sub(r'<comment ref="([A-Z]+\d+)"', lambda m: '<comment ref="%s%d"' % cible[m.group(1)], notes)
    g, h, d, b = BTN_PX
    ancres = iter(lig_boutons)

    def forme(m):
        bloc = m.group(0)
        if 'ObjectType="Button"' in bloc:
            lig = next(ancres) - 1
            return re.sub(r"<x:Anchor>[^<]*</x:Anchor>", f"<x:Anchor>\n    1, {g}, {lig}, {h}, 1, {d}, {lig}, {b}</x:Anchor>", bloc)
        lig0, col0 = int(re.search(r"<x:Row>(\d+)</x:Row>", bloc).group(1)), int(re.search(r"<x:Column>(\d+)</x:Column>", bloc).group(1))
        col, lig = cible["AB"[col0] + str(lig0 + 1)]
        c = "AB".index(col)
        bloc = re.sub(r"<x:Anchor>[^<]*</x:Anchor>", f"<x:Anchor>\n    {c + 1}, 15, {max(lig - 2, 0)}, 10, {c + 3}, 79, {lig + 2}, 8</x:Anchor>", bloc)
        bloc = re.sub(r"<x:Row>\d+</x:Row>", f"<x:Row>{lig - 1}</x:Row>", bloc)
        return re.sub(r"<x:Column>\d+</x:Column>", f"<x:Column>{c}</x:Column>", bloc)

    vml, nb = re.subn(r"<v:shape .*?</v:shape>", forme, vml, flags=re.S)
    assert nb == len(NOTES) + len(lig_boutons), nb
    return drawing, vml, notes


# ------------------------------------------------------------------ construction initiale
def construire_initial(base, src, notice, sortie):
    z = zipfile.ZipFile(base)
    parts = {n: z.read(n) for n in z.namelist()}
    ordre = z.namelist()
    z.close()
    txt = lambda n: parts[n].decode("utf-8")        # noqa: E731

    # 1. projet VBA
    tmp_vba = sortie + ".vba.tmp"
    open(tmp_vba, "wb").write(parts["xl/vbaProject.bin"])
    sources = lire_sources(src)
    vba_bin = construire_vba(tmp_vba, sources)
    os.remove(tmp_vba)
    verifier_vba(vba_bin, sources)
    parts["xl/vbaProject.bin"] = vba_bin

    # 2. styles, puis feuilles existantes : CodeName, resultats vides, Parametres refaite, onglet actif = Parametres
    styles, st = ajouter_styles(txt("xl/styles.xml"))
    parts["xl/styles.xml"] = styles.encode("utf-8")
    for code, _, fichier in FEUILLES:
        if fichier is None:
            continue
        nom = "xl/worksheets/" + fichier
        xml = txt(nom).replace(' tabSelected="1"', "")
        xml = re.sub(r'<sheetPr codeName="[^"]*"/>', f'<sheetPr codeName="{code}"/>', xml)
        assert f'codeName="{code}"' in xml, nom
        if fichier in FEUILLES_RESULTATS:
            xml = vider_feuille(xml)
        if code == "shParam":
            xml, noms_param, lig_boutons = feuille_parametres(xml, st)
        parts[nom] = xml.encode("utf-8")

    # 3. boutons (dessin VML) et notes de cellule
    vml = txt("xl/drawings/vmlDrawing1.vml")
    for ancienne, nouvelle in MACROS_BOUTONS.items():
        assert f"[0]!{ancienne}<" in vml, ancienne
        vml = vml.replace(f"[0]!{ancienne}<", f"[0]!{nouvelle}<")
    notes = txt("xl/comments1.xml")
    remplacements = {
        "Faire attention sur la version PC fixe et PC portable.": "Saisir une vraie date (jj/mm/aaaa). L'affichage dépend du PC (FR ou EN), pas le calcul.",
        "Copier-coller le chemin complet du fichier, nom et extension inclus, dans Parametres!B14 avant de lancer l’import.":
            "Nom du fichier s'il est dans le dossier du classeur, sinon chemin complet. S'il est introuvable, la macro propose de le choisir.",
        "Copier-coller le chemin complet du blotter, extension comprise.":
            "Nom du fichier s'il est dans le dossier du classeur, sinon chemin complet. S'il est introuvable, la macro propose de le choisir.",
    }
    for debut, nouveau in remplacements.items():
        i = notes.index(debut)
        j = notes.index("</t>", i)
        notes = notes[:i] + echapper(nouveau) + notes[j:]
    i = notes.index("Solution temporaire")
    j = notes.index("</t>", i)
    notes = notes[:i] + "Vide = le rapport est rangé dans le dossier du classeur." + notes[j:]
    dessin, vml, notes = replacer_boutons_et_notes(txt("xl/drawings/drawing1.xml"), vml, notes, noms_param, lig_boutons)
    parts["xl/drawings/drawing1.xml"] = dessin.encode("utf-8")
    parts["xl/drawings/vmlDrawing1.vml"] = vml.encode("utf-8")
    parts["xl/comments1.xml"] = notes.encode("utf-8")

    # 4. feuille Notice
    xml_notice, nb_lig_notice = feuille_notice(notice, st)
    parts["xl/worksheets/sheet9.xml"] = xml_notice.encode("utf-8")
    ordre.insert(ordre.index("xl/worksheets/sheet8.xml") + 1, "xl/worksheets/sheet9.xml")
    ct = txt("[Content_Types].xml").replace(
        '<Override PartName="/xl/theme/theme1.xml"',
        '<Override PartName="/xl/worksheets/sheet9.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/theme/theme1.xml"')
    parts["[Content_Types].xml"] = ct.encode("utf-8")
    rels = txt("xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        '<Relationship Id="rId14" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet9.xml"/></Relationships>')
    assert 'Id="rId14"' not in txt("xl/_rels/workbook.xml.rels")
    parts["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")

    # 5. classeur : ordre et noms des onglets, plages nommees
    wb = txt("xl/workbook.xml")
    id_feuille = dict(re.findall(r'<sheet name="[^"]*" sheetId="(\d+)" r:id="(rId\d+)"/>', wb))    # sheetId -> rId
    id_feuille = {r: sid for sid, r in id_feuille.items()}                                              # rId -> sheetId
    par_fichier = {}                                                                                    # sheetN.xml -> rId
    for rel in re.findall(r"<Relationship [^>]*/>", rels):
        m_cible = re.search(r'Target="worksheets/(sheet\d+\.xml)"', rel)
        if m_cible:
            par_fichier[m_cible.group(1)] = re.search(r'Id="(rId\d+)"', rel).group(1)
    sheets = []
    for code, nom, fichier in FEUILLES:
        if fichier is None:
            sheets.append(f'<sheet name="{nom}" sheetId="11" r:id="rId14"/>')
        else:
            r = par_fichier[fichier]
            sheets.append(f'<sheet name="{nom}" sheetId="{id_feuille[r]}" r:id="{r}"/>')
    wb = re.sub(r"<sheets>.*?</sheets>", "<sheets>" + "".join(sheets) + "</sheets>", wb, flags=re.S)
    wb = re.sub(r'<workbookView [^>]*/>', '<workbookView xWindow="-120" yWindow="-120" windowWidth="29040" windowHeight="17520" activeTab="1"/>', wb)
    noms = dict(re.findall(r'<definedName name="([^"]+)">([^<]*)</definedName>', wb))
    noms.pop("StrategieSimulee")
    assert set(noms) <= set(noms_param), set(noms) - set(noms_param)       # tous les parametres d'origine sont repris
    noms = {k: "Parametres!" + v for k, v in noms_param.items()}
    defs = "".join(f'<definedName name="{k}">{v}</definedName>' for k, v in sorted(noms.items(), key=lambda kv: kv[0].lower()))
    defs += f'<definedName name="_xlnm.Print_Area" localSheetId="0">Notice!$A$1:$B${nb_lig_notice}</definedName>'
    wb = re.sub(r"<definedNames>.*?</definedNames>", "<definedNames>" + defs + "</definedNames>", wb, flags=re.S)
    parts["xl/workbook.xml"] = wb.encode("utf-8")

    # 6. proprietes du document (liste des onglets et des noms)
    titres = [nom for _, nom, _ in FEUILLES] + sorted(noms, key=str.lower) + ["Notice!Zone_d_impression"]
    app = txt("docProps/app.xml")
    app = re.sub(r"<HeadingPairs>.*?</HeadingPairs>",
                 '<HeadingPairs><vt:vector size="4" baseType="variant"><vt:variant><vt:lpstr>Feuilles de calcul</vt:lpstr></vt:variant>'
                 f'<vt:variant><vt:i4>{len(FEUILLES)}</vt:i4></vt:variant><vt:variant><vt:lpstr>Plages nommées</vt:lpstr></vt:variant>'
                 f'<vt:variant><vt:i4>{len(titres) - len(FEUILLES)}</vt:i4></vt:variant></vt:vector></HeadingPairs>', app, flags=re.S)
    app = re.sub(r"<TitlesOfParts>.*?</TitlesOfParts>",
                 f'<TitlesOfParts><vt:vector size="{len(titres)}" baseType="lpstr">'
                 + "".join(f"<vt:lpstr>{echapper(t)}</vt:lpstr>" for t in titres) + "</vt:vector></TitlesOfParts>", app, flags=re.S)
    parts["docProps/app.xml"] = app.encode("utf-8")

    # 7. plus aucune formule de cellule : la chaine de calcul d'origine n'a plus lieu d'etre (Excel la recree au besoin)
    del parts["xl/calcChain.xml"]
    ordre.remove("xl/calcChain.xml")
    ct = parts["[Content_Types].xml"].decode("utf-8")
    ct, nb1 = re.subn(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', "", ct)
    rels, nb2 = re.subn(r'<Relationship [^>]*Target="calcChain.xml"[^>]*/>', "", parts["xl/_rels/workbook.xml.rels"].decode("utf-8"))
    assert nb1 == 1 and nb2 == 1, (nb1, nb2)
    parts["[Content_Types].xml"] = ct.encode("utf-8")
    parts["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")

    ecrire_zip(sortie, parts, ordre)


def ecrire_zip(sortie, parts, ordre):
    with zipfile.ZipFile(sortie, "w", zipfile.ZIP_DEFLATED) as z:
        for nom in ordre:
            z.writestr(nom, parts[nom])


def maj_vba(classeur, src):
    """remplace seulement xl/vbaProject.bin dans un classeur deja construit"""
    z = zipfile.ZipFile(classeur)
    parts = {n: z.read(n) for n in z.namelist()}
    ordre = z.namelist()
    z.close()
    tmp_vba = classeur + ".vba.tmp"
    open(tmp_vba, "wb").write(parts["xl/vbaProject.bin"])
    sources = lire_sources(src)
    vba_bin = construire_vba(tmp_vba, sources)
    os.remove(tmp_vba)
    verifier_vba(vba_bin, sources)
    parts["xl/vbaProject.bin"] = vba_bin
    ecrire_zip(classeur, parts, ordre)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--base")
    ap.add_argument("--maj-vba", dest="maj")
    ap.add_argument("--src", required=True)
    ap.add_argument("--notice")
    ap.add_argument("--sortie")
    a = ap.parse_args()
    if a.maj:
        maj_vba(a.maj, a.src)
        print("VBA mis a jour dans", a.maj)
    else:
        construire_initial(a.base, a.src, a.notice, a.sortie)
        print("classeur construit :", a.sortie)
