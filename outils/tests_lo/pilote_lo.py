"""Outil de TEST - ne fait pas partie du projet VBA.

Faute d'Excel sur le poste, les macros du classeur sont executees par LibreOffice en mode de
compatibilite VBA (c'est bien le code VBA du classeur qui tourne, mais PAS dans Excel).

LibreOffice n'implemente pas tout le modele objet d'Excel. La copie de test recoit donc 3
adaptations, appliquees ici et nulle part ailleurs (le classeur livre n'est pas modifie) :
  1. 2 constantes d'Excel absentes de LibreOffice : vbObjectError est remplace par sa valeur dans modErreurs,
     xlOpenXMLWorkbook est defini dans un module ZShimLO ;
  2. CouleurGainPerte (mise en forme conditionnelle) est neutralisee : FormatConditions n'existe pas ;
  3. Workbooks.Add(Template:=...) est remplace par Workbooks.Open(...) : l'argument Template est ignore.
  4. DerLigne / DerColonne : End(xlUp) et End(xlToLeft) sont emules par LibreOffice avec le curseur de la
     vue active (resultat faux des qu'un autre classeur a ete ouvert) -> remplaces par un parcours de UsedRange.
Ces 4 points ne sont donc PAS verifies ici et restent a controler dans Excel.
Autre limite : SaveAs ... FileFormat:=xlOpenXMLWorkbook ecrit ici un fichier au format Excel 97 (LibreOffice
ignore FileFormat). Le CONTENU du rapport est donc verifie, pas son format .xlsx (a controler dans Excel).
Et le graphique : Chart.SetSourceData ne relie pas la plage sous LibreOffice (graphique vide dans le
fichier enregistre). La table source est verifiee, pas le graphique lui-meme (a controler dans Excel).
"""
import os
import re
import subprocess
import time

import uno
from com.sun.star.beans import PropertyValue

SHIM = '''Option VBASupport 1
Option Explicit
' Constante d'Excel absente de LibreOffice (copie de test uniquement)
Public Const xlOpenXMLWorkbook As Long = 51
'''


DER_LIGNE_LO = """    ' version copie de test LibreOffice (End(xlUp) depend de la vue active dans LibreOffice)
    Dim lig As Long
    lig = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    Do While lig > 1 And IsEmpty(ws.Cells(lig, col).Value)
        lig = lig - 1
    Loop
    DerLigne = lig
"""
DER_COLONNE_LO = """    ' version copie de test LibreOffice
    Dim col As Long
    col = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    Do While col > 1 And IsEmpty(ws.Cells(lig, col).Value)
        col = col - 1
    Loop
    DerColonne = col
"""


def remplacer_corps(texte, signature, nouveau_corps):
    """remplace le corps d'une procedure (entre sa ligne de signature et son End Sub / End Function)"""
    debut = texte.index(signature)
    debut_corps = texte.index("\n", debut) + 1
    fin = min(i for i in (texte.find("End Sub", debut), texte.find("End Function", debut)) if i >= 0)
    return texte[:debut_corps] + nouveau_corps + texte[fin:]


def pv(nom, valeur):
    p = PropertyValue()
    p.Name, p.Value = nom, valeur
    return p


class Pilote:
    def __init__(self, profil="/tmp/lo_profile_tests", port=2031):
        self.proc = subprocess.Popen(
            ["soffice", "--headless", "--invisible", "--norestore", "--nologo", "--nodefault",
             f"-env:UserInstallation=file://{profil}", f"--accept=socket,host=127.0.0.1,port={port};urp;"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        self.ctx = None
        for _ in range(120):
            try:
                self.ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        if self.ctx is None:
            raise RuntimeError("LibreOffice ne repond pas")
        self.desktop = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)
        self.doc = None

    def ouvrir(self, chemin):
        url = uno.systemPathToFileUrl(os.path.abspath(chemin))
        self.doc = self.desktop.loadComponentFromURL(url, "_blank", 0, (pv("Hidden", False), pv("MacroExecutionMode", 4)))
        lib = self.doc.BasicLibraries.getByName("VBAProject")
        lib.insertByName("ZShimLO", SHIM)
        erreurs = lib.getByName("modErreurs")
        assert "vbObjectError" in erreurs
        lib.replaceByName("modErreurs", erreurs.replace("vbObjectError", "-2147221504"))
        fmt = lib.getByName("modFormat")
        lib.replaceByName("modFormat", remplacer_corps(fmt, "Public Sub CouleurGainPerte(", "    ' neutralise dans la copie de test LibreOffice\n"))
        plages = lib.getByName("modPlages")
        plages = remplacer_corps(plages, "Public Function DerLigne(", DER_LIGNE_LO)
        plages = remplacer_corps(plages, "Public Function DerColonne(", DER_COLONNE_LO)
        lib.replaceByName("modPlages", plages)
        rapport = lib.getByName("modRapport")
        assert "Workbooks.Add(Template:=cheminTemplate)" in rapport
        lib.replaceByName("modRapport", rapport.replace("Workbooks.Add(Template:=cheminTemplate)", "Workbooks.Open(Filename:=cheminTemplate)"))
        return self.doc

    def appeler(self, macro, *args):
        """appelle Module.Procedure ; renvoie (resultat, None) ou (None, message d'erreur VBA)"""
        script = self.doc.getScriptProvider().getScript(
            f"vnd.sun.star.script:VBAProject.{macro}?language=Basic&location=document")
        try:
            return script.invoke(tuple(args), (), ())[0], None
        except Exception as e:
            return None, getattr(e, "Message", None) or str(e)

    def feuille(self, code_name):
        for i in range(self.doc.Sheets.Count):
            s = self.doc.Sheets.getByIndex(i)
            if s.CodeName == code_name:
                return s
        raise KeyError(code_name)

    def valeurs(self, code_name):
        """contenu utilise d'une feuille : liste de lignes (nombres en float, textes en str, vide = '')"""
        s = self.feuille(code_name)
        cur = s.createCursor()
        cur.gotoEndOfUsedArea(False)
        r, c = cur.RangeAddress.EndRow, cur.RangeAddress.EndColumn
        return [list(l) for l in s.getCellRangeByPosition(0, 0, c, r).getDataArray()]

    def cellule(self, code_name, adresse):
        return self.feuille(code_name).getCellRangeByName(adresse)

    def param(self, nom):
        return self.doc.NamedRanges.getByName(nom).getReferredCells()

    def lire_rapport(self, chemin):
        """ouvre un rapport genere et renvoie {onglet: lignes}, le nb de formules et le nb de graphiques"""
        url = uno.systemPathToFileUrl(os.path.abspath(chemin))
        doc = self.desktop.loadComponentFromURL(url, "_blank", 0, (pv("Hidden", True), pv("ReadOnly", True)))
        try:
            feuilles, nb_formules, nb_graphiques = {}, 0, 0
            for i in range(doc.Sheets.Count):
                s = doc.Sheets.getByIndex(i)
                cur = s.createCursor()
                cur.gotoEndOfUsedArea(False)
                zone = s.getCellRangeByPosition(0, 0, cur.RangeAddress.EndColumn, cur.RangeAddress.EndRow)
                feuilles[s.Name] = [list(l) for l in zone.getDataArray()]
                nb_formules += sum(1 for l in zone.getFormulaArray() for f in l if f.startswith("="))
                nb_graphiques += s.Charts.Count
            return feuilles, nb_formules, nb_graphiques
        finally:
            doc.close(True)

    def fermer_doc(self):
        if self.doc is not None:
            self.doc.close(True)
            self.doc = None

    def quitter(self):
        try:
            self.fermer_doc()
            self.desktop.terminate()
        except Exception:
            pass
        time.sleep(1)
        self.proc.kill()
