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
import glob
import math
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
    return styles, {n: x0 + i for i, n in enumerate(noms)}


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


# ------------------------------------------------------------------ construction initiale
def retoucher_parametres(xml):
    """feuille Parametres : chemins relatifs, libelles, statuts, boutons rebranches"""
    xml = re.sub(r'<sheetPr codeName="[^"]*"/>', '<sheetPr codeName="shParam"/>', xml)
    xml = re.sub(r"<sheetView [^>]*>", '<sheetView tabSelected="1" zoomScale="110" workbookViewId="0">', xml, count=1)
    xml = re.sub(r'<selection [^>]*/>', '<selection activeCell="B4" sqref="B4"/>', xml, count=1)
    xml = re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1:H29"/>', xml)
    for ancienne, nouvelle in MACROS_BOUTONS.items():
        assert f'macro="[0]!{ancienne}"' in xml, ancienne
        xml = xml.replace(f'macro="[0]!{ancienne}"', f'macro="[0]!{nouvelle}"')
    cellules = [
        ("A1", "Paramètres : cellules colorées = à saisir (mode d'emploi : onglet Notice)", 15),
        ("A5", "Coût de transaction (bp du montant traité)", "garder"),
        ("A6", "Seuil Delta Cash (€, stratégie Bande de delta)", "garder"),
        ("C6", "P_SeuilDeltaCash", "garder"), ("C7", "P_TolerancePrix", "garder"),
        ("C8", "P_ToleranceControle", "garder"), ("C9", "P_PlancherVol", "garder"),
        ("B14", "donnees_marche_delta_hedging.xlsx", "garder"),
        ("B15", "blotter_commun.xlsx", "garder"),
        ("B16", "Template_Rapport.xltx", "garder"),
        ("A19", "1. Importer le marché", "garder"), ("A20", "2. Importer le blotter", "garder"),
        ("A21", "3. Lancer la simulation", "garder"), ("A22", "4. Générer le rapport (relance la simulation)", "garder"),
        ("A23", "Tout exécuter (étapes 1 à 4)", "garder"),
        ("A25", "Statut marché", "garder"), ("A26", "Statut blotter", "garder"), ("A27", "Statut simulation", "garder"),
        ("B27", None, "garder"), ("A28", "Statut rapport", "garder"),
        # titres de blocs sur les lignes vides, meme gris que les en-tetes ecrits par les macros (style 29)
        ("A10", "Scénarios", 29), ("B10", None, 29), ("A13", "Fichiers", 29), ("B13", None, 29),
        ("A18", "Traitements", 29), ("B18", None, 29), ("A24", "Dernier passage", 29), ("B24", None, 29),
    ]
    for ref, valeur, style in cellules:
        xml = poser_cellule(xml, ref, valeur, style)
    return xml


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

    # 2. feuilles existantes : CodeName, resultats vides, onglet actif = Parametres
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
            xml = retoucher_parametres(xml)
        parts[nom] = xml.encode("utf-8")

    # 3. boutons (dessin VML) et notes de cellule
    vml = txt("xl/drawings/vmlDrawing1.vml")
    for ancienne, nouvelle in MACROS_BOUTONS.items():
        assert f"[0]!{ancienne}<" in vml, ancienne
        vml = vml.replace(f"[0]!{ancienne}<", f"[0]!{nouvelle}<")
    parts["xl/drawings/vmlDrawing1.vml"] = vml.encode("utf-8")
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
    parts["xl/comments1.xml"] = notes.encode("utf-8")

    # 4. styles + feuille Notice
    styles, st = ajouter_styles(txt("xl/styles.xml"))
    parts["xl/styles.xml"] = styles.encode("utf-8")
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
    noms.update({"E_Marche": "Parametres!$B$25", "E_Blotter": "Parametres!$B$26", "E_Simu": "Parametres!$B$27",
                 "E_Rapport": "Parametres!$B$28"})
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
