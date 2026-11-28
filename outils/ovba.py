"""Outil de PACKAGING - ne fait pas partie du projet VBA.

Fabrique un vbaProject.bin (format MS-OVBA) a partir des sources .bas / .cls, sans Excel.
Le projet est ecrit "source seule" : pas de cache compile, version 0xFFFF dans _VBA_PROJECT,
ce que la spec MS-OVBA demande a tout outil qui ecrit un projet -> Excel recompile a l'ouverture.

Le conteneur OLE est ecrit par LibreOffice (OLESimpleStorage) : on ne reinvente pas le format.
"""
import math
import struct

CP = "cp1252"


# ---------------------------------------------------------------- compression MS-OVBA 2.4.1
def _copytoken_params(pos):
    bit_count = max(int(math.ceil(math.log2(pos))), 4) if pos > 1 else 4
    length_mask = 0xFFFF >> bit_count
    return bit_count, length_mask, length_mask + 3


def _compress_chunk(chunk):
    out = bytearray()
    pos, n = 0, len(chunk)
    vus = {}                    # 3 octets -> positions deja vues (pour trouver vite les repetitions)

    def memoriser(p):
        if p + 3 <= n:
            vus.setdefault(bytes(chunk[p:p + 3]), []).append(p)

    while pos < n:
        flag_index = len(out)
        out.append(0)
        flags = 0
        for bit in range(8):
            if pos >= n:
                break
            best_len, best_off = 0, 0
            if pos > 0 and pos + 3 <= n:
                bit_count, _, max_len = _copytoken_params(pos)
                for cand in reversed(vus.get(bytes(chunk[pos:pos + 3]), [])[-48:]):
                    length = 3
                    while pos + length < n and length < max_len and chunk[cand + length] == chunk[pos + length]:
                        length += 1
                    if length > best_len:
                        best_len, best_off = length, pos - cand
                        if length == max_len:
                            break
            if best_len >= 3:
                bit_count, _, _ = _copytoken_params(pos)
                token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                out += struct.pack("<H", token)
                flags |= 1 << bit
                for p in range(pos, pos + best_len):
                    memoriser(p)
                pos += best_len
            else:
                out.append(chunk[pos])
                memoriser(pos)
                pos += 1
        out[flag_index] = flags
    if len(out) + 2 > 4098:
        # chunk incompressible : stocke brut (seulement possible pour un chunk plein)
        assert n == 4096, "chunk partiel incompressible"
        return struct.pack("<H", 0x3FFF) + bytes(chunk)
    return struct.pack("<H", 0xB000 | (len(out) + 2 - 3)) + bytes(out)


def compress(data):
    res = bytearray(b"\x01")
    for i in range(0, len(data), 4096):
        res += _compress_chunk(data[i:i + 4096])
    return bytes(res)


def decompress(data):
    """decompression de controle (independante de oletools)"""
    assert data[0] == 1
    out = bytearray()
    i = 1
    while i < len(data):
        header = struct.unpack_from("<H", data, i)[0]
        size = (header & 0x0FFF) + 3
        chunk = data[i + 2:i + size]
        start = len(out)
        if not header & 0x8000:
            out += chunk
        else:
            j = 0
            while j < len(chunk):
                flags = chunk[j]
                j += 1
                for bit in range(8):
                    if j >= len(chunk):
                        break
                    if flags & (1 << bit):
                        token = struct.unpack_from("<H", chunk, j)[0]
                        j += 2
                        bit_count, length_mask, _ = _copytoken_params(len(out) - start)
                        length = (token & length_mask) + 3
                        offset = (token >> (16 - bit_count)) + 1
                        for _ in range(length):
                            out.append(out[-offset])
                    else:
                        out.append(chunk[j])
                        j += 1
        i += size
    return bytes(out)


# ---------------------------------------------------------------- flux du projet
def _rec(rid, body):
    return struct.pack("<HI", rid, len(body)) + body


def lire_entete_dir(dir_decompresse):
    """partie du flux dir avant la liste des modules (infos projet + references), reprise telle quelle"""
    i = 0
    while i < len(dir_decompresse):
        rid, size = struct.unpack_from("<HI", dir_decompresse, i)
        if rid == 0x000F:
            return dir_decompresse[:i]
        if rid == 0x0009:
            size = 6            # PROJECTVERSION : le champ taille est reserve
        i += 6 + size
    raise ValueError("enregistrement PROJECTMODULES introuvable")


def flux_dir(entete, modules):
    """modules : liste de (nom, est_document)"""
    d = bytearray(entete)
    d += _rec(0x000F, struct.pack("<H", len(modules)))
    d += _rec(0x0013, struct.pack("<H", 0xFFFF))
    for nom, est_document in modules:
        mb, wide = nom.encode(CP), nom.encode("utf-16-le")
        d += _rec(0x0019, mb) + _rec(0x0047, wide)          # nom du module
        d += _rec(0x001A, mb) + _rec(0x0032, wide)          # nom du flux
        d += _rec(0x001C, b"") + _rec(0x0048, b"")          # docstring vide
        d += _rec(0x0031, struct.pack("<I", 0))             # offset du source = 0 (pas de cache compile)
        d += _rec(0x001E, struct.pack("<I", 0))             # help context
        d += _rec(0x002C, struct.pack("<H", 0xFFFF))        # cookie
        d += _rec(0x0022 if est_document else 0x0021, b"")  # type : document / module standard
        d += _rec(0x002B, b"")
    d += _rec(0x0010, b"")
    return bytes(d)


def flux_project(project_origine, modules):
    """PROJECT : on garde l'ID et les cles de protection d'origine, on reecrit la liste des modules"""
    garde = {}
    for ligne in project_origine.splitlines():
        for cle in ("ID", "Name", "HelpContextID", "VersionCompatible32", "CMG", "DPB", "GC"):
            if ligne.startswith(cle + "="):
                garde[cle] = ligne
    lignes = [garde["ID"]]
    for nom, est_document in modules:
        lignes.append(f"Document={nom}/&H00000000" if est_document else f"Module={nom}")
    lignes += [garde[c] for c in ("Name", "HelpContextID", "VersionCompatible32", "CMG", "DPB", "GC")]
    lignes += ["", "[Host Extender Info]", "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
               "", "[Workspace]"]
    lignes += [f"{nom}=0, 0, 0, 0, C" for nom, _ in modules]
    return ("\r\n".join(lignes) + "\r\n").encode(CP)


def flux_projectwm(modules):
    b = bytearray()
    for nom, _ in modules:
        b += nom.encode(CP) + b"\x00" + nom.encode("utf-16-le") + b"\x00\x00"
    return bytes(b + b"\x00\x00")


def source_module(texte):
    """texte du module tel que VBE le stocke : CRLF, page de code du projet"""
    lignes = texte.replace("\r\n", "\n").split("\n")
    while lignes and lignes[-1] == "":
        lignes.pop()
    return ("\r\n".join(lignes) + "\r\n").encode(CP)


FLUX_VBA_PROJECT = b"\xCC\x61\xFF\xFF\x00\x00\x00"   # entete seule : version 0xFFFF, pas de cache
