# -*- coding: utf-8 -*-
"""
LISTADO DE SEÑALES  —  tablero de interconexión (Excel o PDF) o esquemas funcionales (PDF)  ->  listado
--------------------------------------------------------------------------------------------
Ventana:   doble clic en ListadoSenales.exe (o: python ListadoSenales.py)
Consola:   ListadoSenales.exe TABLERO.xlsx | TABLERO.pdf
           ListadoSenales.exe --funcionales rtac|normalizado FUNCIONAL1.pdf FUNCIONAL2.pdf ...
Funcionales (funcionales.py): se eligen todos los PDF juntos y se pregunta el modo:
  - RTAC: Excel con módulos, DI/DO por nivel, DNP y CAMPOS + .txt de mapeo (lo de E.T. Alvear).
  - Normalizado: el listado de siempre (reglas.xlsx), armado con las señales del funcional.
Reglas:    reglas.xlsx en la misma carpeta (si no existe se crea). Se edita sin reinstalar.

Listado:   ITEM | NIVEL | CAMPO | FUNCIÓN | TAG | OFFSET | SCADA | SEÑAL EN TABLERO (ORIGINAL)
  - OFFSET (point RTAC): arranca en OFFSET_INICIAL, estado doble (abierto/cerrado) = 2 filas y 2 números seguidos, cambio de campo = último + SALTO_CAMPO.
  - TAG: nomenclatura del dump SCADA (C1_Int-Linea_I3_AbCe, C1_TR01_TRA_Int_AbCe, C1_TR01_TRA_Buch-Ds...).
  - SCADA: lineamientos EPEN  NCC.VVB[C]  (mediciones: NCC.VV + AR/AS/AT/AU/AV/AW/AF/AFP/AP/AQ; TPn = transformador).
  - Campo: el del Excel, tal cual y en el mismo orden. Cada fila es una señal de ese campo.
  - Señal nueva (no está en reglas.xlsx): igual sale con función, offset y un tag armado del texto (en amarillo).
"""
import os
import re
import sys
import tempfile
import unicodedata

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ---------------------------------------------------------------------------
# Reglas de fábrica (se usan para crear reglas.xlsx la primera vez)
# ---------------------------------------------------------------------------
OFFSET_INICIAL = 200
SALTO_CAMPO = 11
NIVEL_DIGITO = {"132": "3", "66": "2", "33": "2", "13": "1"}
REGLAS_VERSION = 6
NIVEL_TEXTO = {"132": "132kV", "66": "66kV", "33": "33kV", "13": "13_2kV"}

# ---------------------------------------------------------------------------
# Reconocimiento de señales:  (patrón en el texto del tablero, clave, mitad del doble)
# ---------------------------------------------------------------------------
REGLAS_TRAFO = [
    (r"ALARMA IMAGEN TERMICA AT", "ITAT_AL", None), (r"DISPARO IMAGEN TERMICA AT", "ITAT_DS", None),
    (r"ALARMA IMAGEN TERMICA MT", "ITMT_AL", None), (r"DISPARO IMAGEN TERMICA MT", "ITMT_DS", None),
    (r"ALARMA IMAGEN TERMICA BT", "ITBT_AL", None), (r"DISPARO IMAGEN TERMICA BT", "ITBT_DS", None),
    (r"ALARMA (DE )?TEMPERATURA", "TEMP_AL", None), (r"DISPARO (DE )?TEMPERATURA", "TEMP_DS", None),
    (r"ALARMA NIVEL DE ACEITE (DEL )?CBC", "CBCNIV_AL", None),
    (r"DISPARO NIVEL DE ACEITE (DEL )?CBC", "CBCNIV_DS", None),
    (r"ALARMA NIVEL DE ACEITE", "NIV_AL", None), (r"DISPARO NIVEL DE ACEITE", "NIV_DS", None),
    (r"ALARMA (DE )?BUCHHOLT?Z", "BUCH_AL", None), (r"DISPARO (DE )?BUCHHOLT?Z", "BUCH_DS", None),
    (r"SOBREPRESION", "SPRES_DS", None), (r"RELE DE FLUJO", "FLUJO_DS", None),
    (r"DISPARO CUBA", "CUBA_DS", None), (r"CBC LIMITE INFERIOR", "CBC_LINF", None),
    (r"CBC LIMITE SUPERIOR", "CBC_LSUP", None), (r"CBC ESCALON INCOMPLETO", "CBC_ESC", None),
    (r"FALTA VCA (DEL )?\(?CBC", "CBC_FVCA", None), (r"FALTA VCA PRINCIPAL", "TRA_FVCA", None),
    (r"FALTA TENSION DE COMANDO (DEL )?CBC", "CBC_FCMD", None),
    (r"FALTA TENSION DE COMANDO (DE )?VENTILACION", "VENT_CMD", None),
    (r"ALIMENTACION GENERAL", "ALIM_GRAL", None),
]
REGLAS = [
    (r"COMANDO DE APERTURA|INTERRUPTOR APERTURA", "CMD_ABRIR", None),
    (r"COMANDO DE CIERRE|INTERRUPTOR CIERRE", "CMD_CERRAR", None),
    (r"POSITIVO DE COMANDO", "POS_CMD", None),
    (r"^ALIMENTAC\w*N (PLC|FASE|NEUTRO)", "ALIMENTACION", None),
    (r"SUBIR (TAP|PUNTO)", "CMD_SUBIR", None), (r"BAJAR (TAP|PUNTO)", "CMD_BAJAR", None),
    (r"PROT\.? PPAL FALLA INTERNA", "PROT_FINT", None),
    (r"PROT\.? PPAL DISP", "PROT_DSG", None),
    (r"(SEC|PAT).*(PAT|TIERRA).*ABIERT|^PAT ABIERT", "SECT_ABCE", 0),
    (r"(SEC|PAT).*(PAT|TIERRA).*CERRAD|^PAT CERRAD", "SECT_ABCE", 1),
    (r"SECCIONADOR.*BY.?PASS.*ABIERT", "SECBP_ABCE", 0), (r"SECCIONADOR.*BY.?PASS.*CERRAD", "SECBP_ABCE", 1),
    (r"SECCIONADOR.*MEDICION.*ABIERT", "SECM_ABCE", 0), (r"SECCIONADOR.*MEDICION.*CERRAD", "SECM_ABCE", 1),
    (r"SECCIONADOR (DE )?T\d+ ABIERT", "SECTR_ABCE", 0), (r"SECCIONADOR (DE )?T\d+ CERRAD", "SECTR_ABCE", 1),
    (r"SECCIONADOR.*LINEA.*TRANSF.*ABIERT", "SECLT_ABCE", 0), (r"SECCIONADOR.*LINEA.*TRANSF.*CERRAD", "SECLT_ABCE", 1),
    (r"SECCIONADOR.*BARRA.*TRANSF.*ABIERT", "SECBT_ABCE", 0), (r"SECCIONADOR.*BARRA.*TRANSF.*CERRAD", "SECBT_ABCE", 1),
    (r"SECCIONADOR.*LINEA.*ABIERT", "SECL_ABCE", 0), (r"SECCIONADOR.*LINEA.*CERRAD", "SECL_ABCE", 1),
    (r"SECCIONADOR.*BARRA.*ABIERT", "SECB_ABCE", 0), (r"SECCIONADOR.*BARRA.*CERRAD", "SECB_ABCE", 1),
    (r"INTERRUPTOR.*ABIERTO", "INT_ABCE", 0), (r"INTERRUPTOR.*CERRADO", "INT_ABCE", 1),
    (r"INTERRUPTOR.*LOCAL", "INT_TELEM", 0), (r"INTERRUPTOR.*REMOTO", "INT_TELEM", 1),
    (r"INTERRUPTOR.*EXTRAIDO", "INT_EXT", 0), (r"INTERRUPTOR.*INSERTADO", "INT_EXT", 1),
    (r"RESORTE", "INT_RES", None), (r"FUERZA MOTRIZ", "INT_FMOT", None),
    (r"DISCREPANCIA DE POLOS", "INT_POLOS", None),
    (r"SF6 BLOQUEO|BLOQUEO.*SF6", "SF6_BLQ", None),
    (r"SF6 ALARMA|ALARMA.*SF6", "SF6_AL", None), (r"SF6 DISPARO|DISPARO.*SF6", "SF6_DS", None),
    (r"CALEFACCION", "INT_CALEF", None), (r"PUERTA ABIERTA", "INT_PTA", None),
    (r"FALTA TENSION (DE )?COMANDO", "INT_FCMD", None),
]

# clave -> (equipo, final del TAG, es estado doble)
# Nomenclatura del TAG (dump SCADA La Paz):
#   celda MT (13,2 kV):        C1_ + TAG CELDA MT          ej. C1_Int-Linea_I3_AbCe
#   campo AT de trafo n:       C1_TR0n_TRA_ + TAG AT       ej. C1_TR01_TRA_Int_AbCe
#   campo AT sin trafo:        C1_ + TAG AT                ej. C1_Sec-Linea_AbCe
#   transformador n:           C1_TR0n_ + TAG AT           ej. C1_TR01_TRA_Buch-Ds, C1_TR01_CBC_Lim-Inf
# {AT} {MT} {BT} = tensiones del trafo (de su nombre, ej. 66/13.2 KV -> 66 / 33 / 13)
KV_AT_DESDE = 66              # desde esta tensión el campo usa la nomenclatura de AT
IT_MT_DEFECTO = "33"          # tensión MT de la imagen térmica si el nombre del trafo no la trae
PREFIJO_MT = "C1_"
PREFIJO_AT = "C1_"
PREFIJO_AT_TRAFO = "C1_TR{n}_TRA_"
PREFIJO_TRAFO = "C1_TR{n}_"
TAG_COMANDO_TAP = "RBC_Sub-Baj"

# clave -> (TAG celda MT, TAG campo AT / trafo, doble)
# función fija de algunas claves (las demás: doble -> SEÑALIZACION, simple -> ALARMAS)
FUNCION_CLAVE = {"POS_CMD": "COMANDO"}

SENALES = {
    "INT_ABCE":   ("Int-Linea_I3_AbCe",            "Int_AbCe",              True),
    "INT_TELEM":  ("Int-Linea_I3_Telem",           "Int_Telem",             True),
    "INT_EXT":    ("Int-Linea_I3_Ext",             "Int_Ext",               True),
    "INT_RES":    ("Int-Linea_I3_Resorte",         "Int_F-Res",             False),
    "INT_FMOT":   ("Int-Linea_I3_F-Mot",           "Int_F-Mot",             False),
    "INT_FCMD":   ("Int-Linea_I3_F-Cmd",           "Int_F-Cmd",             False),
    "INT_POLOS":  ("Int-Linea_I3_Ds_Polos",        "Int_Ds_Polos",          False),
    "SF6_AL":     ("Int-Linea_I3_Al_B-Pres_SF6",   "Int_Al_B-Pres_SF6",     False),
    "SF6_DS":     ("Int-Linea_I3_Ds_B-Pres_SF6",   "Int_Ds_B-Pres_SF6",     False),
    "SF6_BLQ":    ("Int-Linea_I3_Bq_B-Pres_SF6",   "Int_Bq_B-Pres_SF6",     False),
    "INT_CALEF":  ("Int-Linea_I3_F-Calef",         "Int_F-Calef",           False),
    "INT_PTA":    ("Int-Linea_I3_Pta-ab",          "Int_Pta-ab",            False),
    "PROT_FINT":  ("Rele_PROT_F-Intern",           "Prot_F-Int",            False),
    "PROT_DSG":   ("Rele_PROT_Ds-Gral",            "Prot_Ds-Gral",          False),
    "SECT_ABCE":  ("Sec-Tierra_S3_AbCe",           "Sec-Tierra_S3_AbCe",    True),
    "SECB_ABCE":  ("Sec-Barra_AbCe",               "Sec-Barra_AbCe",        True),
    "SECL_ABCE":  ("Sec-Linea_AbCe",               "Sec-Linea_AbCe",        True),
    "SECLT_ABCE": ("Sec-Linea-Transf_AbCe",        "Sec-Linea-Transf_AbCe", True),
    "SECBT_ABCE": ("Sec-Barra-Transf_AbCe",        "Sec-Barra-Transf_AbCe", True),
    "SECBP_ABCE": ("Sec-ByPass_AbCe",              "Sec-ByPass_AbCe",       True),
    "SECM_ABCE":  ("Sec-Medicion_AbCe",            "Sec-Medicion_AbCe",     True),
    "SECTR_ABCE": ("Sec-Trafo_AbCe",               "Sec-Trafo_AbCe",        True),
    "NIV_AL":     ("TRA_Niv-Al",                   "TRA_Niv-Al",            False),
    "NIV_DS":     ("TRA_Niv-Ds",                   "TRA_Niv-Ds",            False),
    "TEMP_AL":    ("TRA_Temp-Al",                  "TRA_Temp-Al",           False),
    "TEMP_DS":    ("TRA_Temp-Ds",                  "TRA_Temp-Ds",           False),
    "CUBA_DS":    ("TRA_Cuba-Ds",                  "TRA_Cuba-Ds",           False),
    "ITAT_AL":    ("TRA_IT{AT}-Al",                "TRA_IT{AT}-Al",         False),
    "ITAT_DS":    ("TRA_IT{AT}-Ds",                "TRA_IT{AT}-Ds",         False),
    "ITMT_AL":    ("TRA_IT{MT}-Al",                "TRA_IT{MT}-Al",         False),
    "ITMT_DS":    ("TRA_IT{MT}-Ds",                "TRA_IT{MT}-Ds",         False),
    "ITBT_AL":    ("TRA_IT{BT}-Al",                "TRA_IT{BT}-Al",         False),
    "ITBT_DS":    ("TRA_IT{BT}-Ds",                "TRA_IT{BT}-Ds",         False),
    "BUCH_AL":    ("TRA_Buch-Al",                  "TRA_Buch-Al",           False),
    "BUCH_DS":    ("TRA_Buch-Ds",                  "TRA_Buch-Ds",           False),
    "ALIM_GRAL":  ("TRA_Alim-Gral",                "TRA_Alim-Gral",         False),
    "CBCNIV_AL":  ("CBC_Niv-Al",                   "CBC_Niv-Al",            False),
    "CBCNIV_DS":  ("CBC_Niv-Ds",                   "CBC_Niv-Ds",            False),
    "SPRES_DS":   ("TRA_SPres-Ds",                 "TRA_SPres-Ds",          False),
    "FLUJO_DS":   ("TRA_Flujo-Ds",                 "TRA_Flujo-Ds",          False),
    "CBC_LINF":   ("CBC_Lim-Inf",                  "CBC_Lim-Inf",           False),
    "CBC_LSUP":   ("CBC_Lim-Sup",                  "CBC_Lim-Sup",           False),
    "CBC_ESC":    ("CBC_Esc-Inc",                  "CBC_Esc-Inc",           False),
    "CBC_FVCA":   ("CBC_F-VCA",                    "CBC_F-VCA",             False),
    "TRA_FVCA":   ("TRA_F-VCA",                    "TRA_F-VCA",             False),
    "CBC_FCMD":   ("CBC_F-Cmd",                    "CBC_F-Cmd",             False),
    "VENT_CMD":   ("TRA_Cmd-Vent",                 "TRA_Cmd-Vent",          False),
    "POS_CMD":    ("Pos-Cmd",                      "Pos-Cmd",               False),
}

# Mediciones (lineamientos EPEN): código que va al final del tag SCADA en lugar de los bits
CODIGOS_MEDICION = [
    (r"CORRIENTE.*\bR\b|\bIR\b", "AR"), (r"CORRIENTE.*\bS\b|\bIS\b", "AS"), (r"CORRIENTE.*\bT\b|\bIT\b", "AT"),
    (r"TENSION.*\bR\b|\bVR\b", "AU"), (r"TENSION.*\bS\b|\bVS\b", "AV"), (r"TENSION.*\bT\b|\bVT\b", "AW"),
    (r"FRECUENCIA", "AF"), (r"ANGULO|COS ?FI|FACTOR DE POTENCIA", "AFP"), (r"POTENCIA ACTIVA", "AP"),
    (r"POTENCIA APARENTE", "AS"), (r"POTENCIA REACTIVA", "AQ"),
]


def _es_clave_trafo(k):
    return k in SENALES and SENALES[k][1].startswith(("TRA_", "CBC_", "RBC_"))


def norm(t):
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().upper()
    t = t.replace("TRENSION", "TENSION").replace("TENS.", "TENSION").replace("INTERR.", "INTERRUPTOR")
    return re.sub(r"\s+", " ", t).strip()


def reconocer(texto, es_trafo):
    n = norm(texto)
    for patron, clave, mitad in (REGLAS_TRAFO + REGLAS if es_trafo else REGLAS + REGLAS_TRAFO):
        if re.search(patron, n, re.IGNORECASE):
            return clave, mitad
    return None, None


# ---------------------------------------------------------------------------
# 1. Leer el tablero
# ---------------------------------------------------------------------------
ULTIMA_LECTURA = {"leidas": [], "sin_tabla": []}


def _encabezado(ws):
    """Busca la fila de títulos ('NOMBRE DE LA SEÑAL') en las primeras 20 filas de una hoja."""
    for row in ws.iter_rows(min_row=1, max_row=20):
        if any(norm(c.value).startswith("NOMBRE DE LA SE") for c in row):
            cols = {}
            for c in row:
                v = norm(c.value)
                for clave, txt in (("campo", "CAMPO"), ("senal", "NOMBRE DE LA SE"), ("medalla", "MEDALLA")):
                    if v.startswith(txt) and clave not in cols:
                        cols[clave] = c.column
            if "campo" in cols and "senal" in cols:
                return row[0].row, cols
    return None, None


def leer_tablero(path):
    """Lee todas las hojas que tengan la tabla del tablero (en el orden del libro)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    filas, campo, leidas, sin_tabla = [], None, [], []
    for ih, ws in enumerate(wb.worksheets):
        fila_hdr, cols = _encabezado(ws)
        if not fila_hdr:
            sin_tabla.append(ws.title)
            continue
        leidas.append(ws.title)
        medalla = None
        del_pdf = str(ws["A1"].value or "").startswith("TABLERO DE INTERCONEXIÓN (leído del PDF")
        for r in range(fila_hdr + 1, ws.max_row + 1):
            c_val = ws.cell(r, cols["campo"]).value
            s_val = ws.cell(r, cols["senal"]).value
            m_val = ws.cell(r, cols["medalla"]).value if "medalla" in cols else None
            if c_val not in (None, ""):
                campo = str(c_val).strip()
            if m_val not in (None, ""):
                medalla = str(m_val)
            if s_val in (None, "") or not campo:
                continue
            hoja = f"{ws.cell(r, 9).value} del PDF" if del_pdf and ws.cell(r, 9).value else ws.title
            filas.append({"fila": ih * 1000000 + r, "hoja": hoja, "campo": campo,
                          "senal": re.sub(r"\s+", " ", str(s_val)).strip(), "medalla": medalla})
    ULTIMA_LECTURA["leidas"], ULTIMA_LECTURA["sin_tabla"] = leidas, sin_tabla
    if not leidas:
        raise ValueError("No encontré la tabla del tablero (columnas 'CAMPO' y 'NOMBRE DE LA SEÑAL') en ninguna hoja.")
    return filas


# ---------------------------------------------------------------------------
# 2. Agrupar por campo y numerar campos
# ---------------------------------------------------------------------------
def _kv(texto):
    """'13,2 KV' -> '13', '132 KV' -> '132'."""
    m = re.search(r"(\d+)(?:[.,]\d+)? ?KV\b", texto)
    return m.group(1) if m else None


def _es_trafo(filas_campo):
    """Un campo es transformador si la mayoría de sus señales son de trafo (alarmas de trafo o comandos de TAP)."""
    claves = [reconocer(f["senal"], True)[0] for f in filas_campo]
    claves = [k for k in claves if k and k not in ("IGNORAR", "ALIMENTACION")]
    de_trafo = [k for k in claves if k in ("CMD_SUBIR", "CMD_BAJAR") or _es_clave_trafo(k)]
    return bool(claves) and len(de_trafo) * 2 > len(claves), bool(claves)


def funcion_por_palabras(texto):
    """Función de una señal por sus palabras (sirve para señales que no están en las reglas)."""
    n = norm(texto)
    if re.search(r"\bCOMANDO\b|\bAPERTURA\b|\bCIERRE\b|\bSUBIR\b|\bBAJAR\b|\bABRIR\b|\bCERRAR\b", n) and \
            not re.search(r"\bFALTA\b|\bFALLA\b", n):
        return "COMANDO"
    if re.search(r"ABIERT|CERRAD|\bLOCAL\b|\bREMOTO\b|EXTRAID|INSERTAD|\bMANUAL\b|\bAUTOMATICO\b|CONECTAD|"
                 r"HABILITAD|\bTELECONTROL\b|\bDISTANCIA\b|\bMARCHA\b|\bPARADA\b|\bOPER[OÓ]\b|\bEN SERVICIO\b|"
                 r"FUERA DE SERVICIO", n):
        return "SEÑALIZACION"
    if re.search(r"\bMEDICION\b|\bCORRIENTE\b|\bPOTENCIA\b|\bFRECUENCIA\b|\bCOS ?FI\b|^TENSION\b", n):
        return "MEDICION"
    return "ALARMAS"


ESTADOS = r"\b(ABIERT[OA]S?|CERRAD[OA]S?|LOCAL|REMOTO|EXTRAID[OA]|INSERTAD[OA]|EN)\b"


def _separar_equipos(fs, doble):
    """Agrupa las filas de un mismo tipo de señal por equipo.
    Simple: una fila = un equipo. Doble: junta cada 'abierto' con su 'cerrado' (mismo texto sin la palabra de
    estado; si no hay coincidencia exacta, por orden de aparición)."""
    if not fs:
        return []
    if not doble:
        return [[f] for f in fs]
    m0 = [f for f in fs if f.get("mitad") == 0]
    m1 = [f for f in fs if f.get("mitad") == 1]
    otras = [f for f in fs if f.get("mitad") not in (0, 1)]
    if len(m0) <= 1 and len(m1) <= 1 and not otras:
        return [fs]
    base = lambda f: " ".join(re.sub(ESTADOS, " ", norm(f["senal"])).split())
    grupos, libres = [], list(m1)
    sin_par = []
    for f0 in m0:                                      # 1º: pares con el mismo texto
        par = next((f1 for f1 in libres if base(f1) == base(f0)), None)
        if par:
            libres.remove(par)
            grupos.append([f0, par])
        else:
            sin_par.append(f0)
    for f0 in sin_par:                                 # 2º: lo que queda, por orden
        if libres:
            grupos.append([f0, libres.pop(0)])
        else:
            grupos.append([f0])
    grupos += [[f] for f in libres + otras]
    return sorted(grupos, key=lambda g: min(f["fila"] for f in g))


def _pares(a, b):
    """Junta comandos de a dos por orden (apertura 1 con cierre 1, etc.)."""
    return [[f for f in par if f] for par in
            (lambda n: [(a[i] if i < len(a) else None, b[i] if i < len(b) else None) for i in range(n)])(max(len(a), len(b)))]


def tag_desde_texto(texto):
    """'INTERRUPTOR BAJA PRESIÓN SF6 BLOQUEO' -> 'Interruptor_Baja_Presion_SF6_Bloqueo'."""
    palabras = re.findall(r"[A-Z0-9]+", norm(texto))
    return "_".join(w.capitalize() if w.isalpha() else w for w in palabras) or "Senal"


def armar_campos(filas):
    """Cada nombre de campo del tablero es un campo (tal cual está escrito). Solo se juntan nombres idénticos."""
    campos = {}
    for f in filas:
        k = norm(f["campo"])
        if k not in campos:
            campos[k] = {"nombre": f["campo"], "filas": []}
        campos[k]["filas"].append(f)
    lista = list(campos.values())

    # tipo y tensión: por las señales y por el número de kV del nombre (si no lo trae, hereda el del campo anterior)
    kv_anterior, n_trafos = None, 0
    for c in lista:
        trafo, tiene_senales = _es_trafo(c["filas"])
        c["tipo"] = "TRAFO" if trafo else "CAMPO"
        kv = _kv(norm(c["nombre"]))
        if c["tipo"] == "TRAFO":
            sin_tension = re.sub(r"\d+(?:[.,]\d+)?(?:/\d+(?:[.,]\d+)?)*\s*KV\b", "", norm(c["nombre"]))
            m = re.search(r"(\d+)", sin_tension)
            n_trafos += 1
            c["trafo"], c["kv"] = (int(m.group(1)) if m else n_trafos), None
        else:
            c["kv"] = kv or kv_anterior
            c["kv_origen"] = "nombre" if kv else ("heredado" if kv_anterior else None)
            if kv and c["tipo"] == "CAMPO":
                kv_anterior = kv

    # campo sin kV en el nombre: si hay otro campo que se llama igual + algo más ("CELDA 1" y "CELDA 1 (T1 13,2KV)")
    # toma el nivel de ese; si no, queda el del campo anterior. En los dos casos se avisa.
    for c in lista:
        if c["tipo"] != "CAMPO" or c.get("kv_origen") == "nombre":
            continue
        n = norm(c["nombre"])
        parecidos = [o for o in lista if o is not c and o["tipo"] == "CAMPO" and o.get("kv")
                     and re.match(re.escape(n) + r"\s*[ (\-]", norm(o["nombre"]))]
        if len({o["kv"] for o in parecidos}) == 1:
            c["kv"], c["kv_origen"], c["kv_de"] = parecidos[0]["kv"], "parecido", parecidos[0]["nombre"]

    usados = set()
    # número de campo: por medalla (A02 -> 02), si no por código del interruptor (25201 -> 01), si no correlativo
    for c in sorted(lista, key=lambda c: 0 if re.search(r"\b\d52\d\d\b", " ".join(norm(f["senal"]) for f in c["filas"])) else 1):
        txt = " ".join(norm(f["senal"]) for f in c["filas"])
        if c["tipo"] == "TRAFO":
            c["id"], c["num"] = f"TP{c['trafo']}", f"{c['trafo']:02d}"
            continue
        dig = NIVEL_DIGITO.get(c["kv"], "?")
        m = (re.search(r"\bA(\d\d)\b", " ".join(f["medalla"] or "" for f in c["filas"])) or
             re.search(r"\b\d52(\d\d)\b", txt) or re.search(r"\b\d29[A-Z]{1,2}(\d\d)\b", txt))
        num = m.group(1) if m else None
        if not num or (dig, num) in usados:
            n = 1
            while (dig, f"{n:02d}") in usados:
                n += 1
            num = f"{n:02d}"
        usados.add((dig, num))
        c["id"], c["num"] = f"{dig}{num}", num
    return lista                                   # mismo orden que en el Excel


# ---------------------------------------------------------------------------
# 3. Generar filas del listado
# ---------------------------------------------------------------------------
PALABRAS_AO = r"CONSIGNA|SET ?POINT|SETPOINT"      # comando con valor (salida analógica)


def entrada_salida(funcion, texto=""):
    """Lo que el RTAC lee (entrada) o lo que manda (salida): DI / DO / AI / AO."""
    if funcion == "COMANDO":
        return "SALIDA (AO)" if re.search(PALABRAS_AO, norm(texto)) else "SALIDA (DO)"
    return "ENTRADA (AI)" if funcion == "MEDICION" else "ENTRADA (DI)"


def _dos_filas(p):
    """Doble con sus dos mitades en el tablero (abierto/cerrado, apertura/cierre, subir/bajar):
    va en 2 filas con 2 offsets seguidos."""
    return p["funcion"] in ("SEÑALIZACION", "COMANDO") and p["bits"] == 2 and len(p["filas"]) == 2


def generar(filas, offset_inicial=None, salto=None):
    salida = []
    offset = OFFSET_INICIAL if offset_inicial is None else offset_inicial
    salto = SALTO_CAMPO if salto is None else salto
    vv_por_campo = {}                       # si dos campos comparten código (ej. trafo y su RBC) la variable sigue
    for c in armar_campos(filas):
        es_trafo = c["tipo"] == "TRAFO"
        txt = " ".join(norm(f["senal"]) for f in c["filas"])
        dig = c["id"][0] if not es_trafo else "0"
        num = c["num"]
        kvt = NIVEL_TEXTO.get(c["kv"], "")
        nivel = "TRAFO" if es_trafo else ("13,2kV" if c["kv"] == "13" else f"{c['kv']}kV" if c["kv"] else "?")
        # nomenclatura del dump: prefijo según el campo
        nom = norm(c["nombre"])
        m_tr = re.search(r"\bT(?:RANSFORMADOR)?\s*(\d+)\b", nom)
        es_at = (not es_trafo) and c["kv"] is not None and int(c["kv"]) >= KV_AT_DESDE
        if es_trafo:
            n_tr = f"{int(c['trafo']):02d}"
            prefijo = PREFIJO_TRAFO.replace("{n}", n_tr)
        elif es_at and m_tr:
            n_tr = f"{int(m_tr.group(1)):02d}"
            prefijo = PREFIJO_AT_TRAFO.replace("{n}", n_tr)
        else:
            n_tr = f"{int(m_tr.group(1)):02d}" if m_tr else num
            prefijo = PREFIJO_AT if es_at else PREFIJO_MT
        tensiones = re.findall(r"(\d+)(?:[.,]\d+)?", re.search(r"[\d.,/]+(?= ?KV)", nom).group(0)) \
            if (es_trafo and re.search(r"\d+(?:[.,]\d+)?/[\d.,/]+ ?KV", nom)) else []
        it = {"AT": tensiones[0] if tensiones else str(KV_AT_DESDE),
              "MT": tensiones[1] if len(tensiones) == 3 else IT_MT_DEFECTO,
              "BT": tensiones[-1] if len(tensiones) >= 2 else "13"}

        def tag_de(clave):
            tag_mt, tag_at, _ = SENALES[clave]
            t = tag_at if (es_trafo or es_at or _es_clave_trafo(clave)) else tag_mt
            if _es_clave_trafo(clave) and not es_trafo:          # alarma de trafo en otro campo
                t = PREFIJO_TRAFO.replace("{n}", n_tr) + t
            else:
                t = prefijo + t
            return t.replace("{AT}", it["AT"]).replace("{MT}", it["MT"]).replace("{BT}", it["BT"])

        # 1) cada fila del campo: señal conocida (por reglas) o nueva (nombre armado del texto original)
        senales, comandos, nuevas, a_mano, puntos_alim = {}, {}, [], [], []
        for f in c["filas"]:
            if f.get("tag_manual"):                      # agregada a mano con función y TAG elegidos
                a_mano.append(f)
                continue
            clave, mitad = reconocer(f["senal"], es_trafo)
            if clave == "IGNORAR":                       # no va al listado
                continue
            if clave == "ALIMENTACION":                  # alimentación del RTAC: va como referencia, sin offset
                puntos_alim.append(f)
                continue
            if clave is None or (not clave.startswith("CMD_") and clave not in SENALES):
                nuevas.append(f)
            elif clave.startswith("CMD_"):
                comandos.setdefault(clave, []).append(f)
            else:
                senales.setdefault(clave, []).append(dict(f, mitad=mitad))

        # 2) armar los puntos; si un mismo tipo de señal aparece en más de un equipo, se separa (_1, _2...)
        AVISO_REP = "Equipo repetido en el campo ({n} veces): se separó en puntos _1 a _{n}. Revisar nombre"
        puntos = []
        int_grupos = _separar_equipos(senales.get("INT_ABCE", []), True)
        cmd_int = _pares(comandos.get("CMD_ABRIR", []), comandos.get("CMD_CERRAR", []))
        for k, fs in senales.items():
            doble = SENALES[k][2]
            grupos = int_grupos if k == "INT_ABCE" else _separar_equipos(fs, doble)
            for i, g in enumerate(grupos):
                rep_n = len(grupos)
                bits = 2 if (doble and len(g) == 2) else 1     # doble con una sola mitad (ej. solo "EN LOCAL"): 1 bit
                puntos.append({"funcion": FUNCION_CLAVE.get(k) or ("SEÑALIZACION" if doble else "ALARMAS"),
                               "tag": tag_de(k) + (f"_{i + 1}" if rep_n > 1 else ""), "bits": bits,
                               "c": "C" if (k == "INT_ABCE" and i < len(cmd_int)) else "", "filas": g,
                               "clave": k, "idx": i, "obs": AVISO_REP.format(n=rep_n) if rep_n > 1 else "",
                               "revisar": rep_n > 1})
        for f in nuevas:
            puntos.append({"funcion": funcion_por_palabras(f["senal"]),
                           "tag": f"{prefijo}{tag_desde_texto(f['senal'])}", "bits": 1, "c": "", "filas": [f],
                           "clave": None, "idx": 0, "revisar": True, "nueva": True,
                           "obs": "Señal nueva (no está en reglas.xlsx): nombre armado del texto original y "
                                  "función deducida por sus palabras"})
        grupos_mano = {}
        for f in a_mano:
            grupos_mano.setdefault(f.get("grupo", f["fila"]), []).append(f)
        for g in grupos_mano.values():
            fn = g[0].get("funcion_manual") or "ALARMAS"
            puntos.append({"funcion": fn, "tag": g[0]["tag_manual"],
                           "bits": 2 if fn == "COMANDO" or (fn == "SEÑALIZACION" and len(g) == 2) else 1,
                           "c": "C" if fn == "COMANDO" else "", "filas": g, "clave": "MANUAL", "idx": 0,
                           "revisar": False, "obs": ""})
        for i, g in enumerate(cmd_int):
            rep_n = len(cmd_int)
            puntos.append({"funcion": "COMANDO", "tag": tag_de("INT_ABCE") + (f"_{i + 1}" if rep_n > 1 else ""),
                           "bits": 2, "c": "C", "filas": g, "clave": "CMD_INT", "idx": i,
                           "obs": AVISO_REP.format(n=rep_n) if rep_n > 1 else "", "revisar": rep_n > 1})
        cmd_tap = _pares(comandos.get("CMD_SUBIR", []), comandos.get("CMD_BAJAR", []))
        for i, g in enumerate(cmd_tap):
            rep_n = len(cmd_tap)
            puntos.append({"funcion": "COMANDO", "tag": PREFIJO_TRAFO.replace("{n}", n_tr) + TAG_COMANDO_TAP +
                           (f"_{i + 1}" if rep_n > 1 else ""), "bits": 2, "c": "C", "filas": g, "clave": "CMD_TAP",
                           "idx": i, "obs": AVISO_REP.format(n=rep_n) if rep_n > 1 else "", "revisar": rep_n > 1})

        # tags repetidos dentro del campo (ej. dos señales nuevas con el mismo texto): se numeran
        usados_tag = {}
        tags_estado = {p["tag"] for p in puntos if p["funcion"] == "SEÑALIZACION"}
        for p in sorted(puntos, key=lambda p: min(f["fila"] for f in p["filas"])):
            if p["clave"] == "CMD_INT" or (p["clave"] == "MANUAL" and p["funcion"] == "COMANDO"
                                           and p["tag"] in tags_estado):
                continue
            if p["tag"] in usados_tag:
                usados_tag[p["tag"]] += 1
                p["tag"] += f"_{usados_tag[p['tag']]}"
                p["revisar"] = True
                p["obs"] = (p["obs"] + ". " if p["obs"] else "") + "Tag repetido en el campo: se le agregó un número"
            else:
                usados_tag[p["tag"]] = 1

        # 3) orden dentro del campo: alarmas, señalización, comandos, mediciones (cada grupo en el orden del Excel)
        for f in puntos_alim:
            puntos.append({"funcion": "ALIMENTACION", "tag": "", "bits": 0, "c": "", "filas": [f],
                           "clave": "ALIMENTACION", "idx": 0, "revisar": False, "obs": ""})
        orden_funcion = {"ALIMENTACION": -1, "ALARMAS": 0, "SEÑALIZACION": 1, "COMANDO": 2, "MEDICION": 3}
        puntos.sort(key=lambda p: (orden_funcion[p["funcion"]], min(f["fila"] for f in p["filas"])))

        # 4) offset y tag SCADA
        vv, inicio = vv_por_campo.get(c["id"], 1), offset
        estado_int, estado_tag = {}, {}
        if c.get("kv_origen") == "heredado":
            obs_campo = "Nivel tomado del campo anterior (el nombre del campo no trae kV)"
        elif c.get("kv_origen") == "parecido":
            obs_campo = f"Nivel tomado de «{c['kv_de']}» (el nombre del campo no trae kV)"
        elif not es_trafo and c["kv"] is None:
            obs_campo = "Sin nivel de tensión (el nombre del campo no trae kV): completar a mano"
        else:
            obs_campo = ""
        for p in puntos:
            if p["funcion"] == "ALIMENTACION":          # sin offset ni SCADA, no corre la numeración
                salida.append({"nivel": nivel, "campo": c["nombre"], "funcion": "ALIMENTACION", "es": "",
                               "tag": "", "offset": "", "scada": "", "original": p["filas"][0]["senal"],
                               "obs": "Alimentación del RTAC: sin offset", "nueva": False,
                               "manual": bool(p["filas"][0].get("manual")), "filas": [p["filas"][0]["fila"]],
                               "filas_punto": [p["filas"][0]["fila"]], "revisar": False, "cod": c["id"], "bits": "",
                               "nivel_origen": ""})
                continue
            if p["clave"] == "CMD_INT" and p["idx"] in estado_int:   # el comando usa el mismo offset que su estado
                off, scada = estado_int[p["idx"]]
            elif p["clave"] == "MANUAL" and p["funcion"] == "COMANDO" and p["tag"] in estado_tag:
                off, scada = estado_tag[p["tag"]]
            else:
                if p["funcion"] == "MEDICION":
                    texto = norm(" ".join(f["senal"] for f in p["filas"]))
                    cod = next((cd for pat, cd in CODIGOS_MEDICION if re.search(pat, texto)), "A")
                    off, scada = offset, f"{c['id']}.{vv:02d}{cod}"
                else:
                    off, scada = offset, f"{c['id']}.{vv:02d}{p['bits']}{p['c']}"
                offset += 2 if _dos_filas(p) else 1
                vv += 1
            if p["clave"] == "INT_ABCE":
                estado_int[p["idx"]] = (off, scada)
            if p["funcion"] == "SEÑALIZACION":
                estado_tag.setdefault(p["tag"], (off, scada))
            manual = any(f.get("manual") for f in p["filas"])
            obs = ". ".join(x for x in ("Agregada a mano" if manual else "", p["obs"], obs_campo) if x)
            fila_salida = {"nivel": nivel, "campo": c["nombre"], "funcion": p["funcion"], "es": entrada_salida(p["funcion"], " ".join(f["senal"] for f in p["filas"])),
                           "tag": p["tag"],
                           "offset": off, "scada": scada, "original": " | ".join(f["senal"] for f in p["filas"]),
                           "obs": obs, "nueva": p.get("nueva", False), "manual": manual,
                           "filas": [f["fila"] for f in p["filas"]], "filas_punto": [f["fila"] for f in p["filas"]],
                           "revisar": p["revisar"] or (not es_trafo and c["kv"] is None),
                           "cod": c["id"], "bits": scada.split(".", 1)[1][2:],
                           "nivel_origen": obs_campo if c.get("kv_origen") in ("heredado", "parecido") else ""}
            if _dos_filas(p):
                # doble: 1ª fila con TAG y SCADA, 2ª fila solo con su offset (el siguiente) y su texto.
                # Comando de un interruptor: apertura = offset de "abierto", cierre = el siguiente
                a, b = sorted(p["filas"], key=lambda f: f["fila"])
                salida.append(dict(fila_salida, original=a["senal"], filas=[a["fila"]]))
                salida.append(dict(fila_salida, tag="", scada="", bits="", offset=off + 1, original=b["senal"],
                                   filas=[b["fila"]], segunda=True))
            else:
                salida.append(fila_salida)

        vv_por_campo[c["id"]] = vv
        if offset > inicio:
            offset = offset - 1 + salto
    return salida


# ---------------------------------------------------------------------------
# 4. Escribir el Excel
# ---------------------------------------------------------------------------
FUNCIONES = ("ALARMAS", "SEÑALIZACION", "COMANDO", "MEDICION")

# Fórmulas del listado (fila 2; Excel las copia solas en cada fila nueva de la tabla).
#  K = 1 si es un comando que usa el offset de su estado (mismo campo, mismo TAG, fila SEÑALIZACION arriba)
#  F = OFFSET: comando con estado -> el de su estado; mismo campo -> último del campo + 1;
#      campo nuevo -> mayor offset de arriba + salto (el primero = offset inicial)
#  G = SCADA: código del campo . variable (correlativa por código) + bits (columna J o según la función)
#  L = código SCADA del campo (de la hoja CAMPOS)
_F_COMPARTE = '=IF(AND($D2="COMANDO",$F2="",$L1=1),1,IF(AND($D2="COMANDO",$F2<>"",COUNTIFS($C$1:$C1,$C2,$F$1:$F1,$F2,$D$1:$D1,"SEÑALIZACION")>0),1,0))'
_F_ESTADO = 'LOOKUP(2,1/(($C$1:$C1=$C2)*($F$1:$F1=$F2)*($D$1:$D1="SEÑALIZACION")),{col}$1:{col}1)'
_F_OFFSET = ('=IF(OR($C2="",$D2="ALIMENTACION"),"",IF($L2=1,IF($F2="",$G1+1,' + _F_ESTADO.format(col="$G") + '),'
             'IF(COUNTIFS($C$1:$C1,$C2,$D$1:$D1,"<>ALIMENTACION")>0,'
             'LOOKUP(2,1/(($C$1:$C1=$C2)*($L$1:$L1=0)*($D$1:$D1<>"ALIMENTACION")),$G$1:$G1)+1,'
             'IF(COUNT($G$1:$G1)=0,CAMPOS!$F$2,MAX($G$1:$G1)+CAMPOS!$F$3))))')
_F_SCADA = ('=IF(OR($C2="",$F2=""),"",IF($L2=1,' + _F_ESTADO.format(col="$H") + ',$M2&"."&TEXT(COUNTIFS($M$1:$M1,$M2,'
            '$L$1:$L1,0,$F$1:$F1,"<>")+1,"00")&IF($K2<>"",$K2,IF($D2="SEÑALIZACION","2",IF($D2="COMANDO","2C",'
            'IF($D2="MEDICION","A","1"))))))')
_F_ES = ('=IF(OR($C2="",$D2="ALIMENTACION"),"",IF($D2="COMANDO",IF(OR(ISNUMBER(SEARCH("CONSIGNA",$I2)),'
         'ISNUMBER(SEARCH("SETPOINT",$I2)),ISNUMBER(SEARCH("SET POINT",$I2))),"SALIDA (AO)","SALIDA (DO)"),'
         'IF($D2="MEDICION","ENTRADA (AI)",IF($D2="","","ENTRADA (DI)"))))')
_F_NIVEL = '=IFERROR(INDEX(CAMPOS!$C:$C,MATCH($C2,CAMPOS!$A:$A,0)),"?")'
_F_COD = '=IFERROR(INDEX(CAMPOS!$B:$B,MATCH($C2,CAMPOS!$A:$A,0)),"?")'
_F_ITEM = '=ROW()-1'


def _hoja_control(wb, salida, filas):
    """Para comparar de un vistazo contra el tablero: por campo, cuántas señales se leyeron y cuántas se listaron."""
    wk = wb.create_sheet("CONTROL")
    cab = ["CAMPO", "LEÍDAS DEL TABLERO", "AGREGADAS A MANO", "FILAS EN EL LISTADO", "CON OFFSET", "SIN OFFSET",
           "PARA REVISAR", "FALTAN EN EL LISTADO", "OFFSETS"]
    for i, t in enumerate(cab, 1):
        c = wk.cell(1, i, t)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        wk.column_dimensions[chr(64 + i)].width = 40 if i == 1 else 14
    en_listado = {x for s in salida for x in s.get("filas", [])}
    campos = list(dict.fromkeys([f["campo"] for f in filas] + [s["campo"] for s in salida]))
    rojo = PatternFill("solid", fgColor="F8CBAD")
    tot = [0] * 7
    for r, campo in enumerate(campos, 2):
        fs = [f for f in filas if f["campo"] == campo]
        ss = [s for s in salida if s["campo"] == campo]
        offs = [s["offset"] for s in ss if isinstance(s["offset"], int)]
        v = [sum(1 for f in fs if not f.get("manual")), sum(1 for f in fs if f.get("manual")), len(ss), len(offs),
             len(ss) - len(offs), sum(1 for s in ss if s.get("revisar")),
             sum(1 for f in fs if f["fila"] not in en_listado)]
        tot = [a + b for a, b in zip(tot, v)]
        for i, x in enumerate([campo] + v + [f"{min(offs)}–{max(offs)}" if offs else ""], 1):
            c = wk.cell(r, i, x)
            c.font = Font(name="Arial", size=9)
            if i > 1:
                c.alignment = Alignment(horizontal="center")
            if i == 8 and x:
                c.fill = rojo
    r = len(campos) + 2
    for i, x in enumerate(["TOTAL"] + tot, 1):
        c = wk.cell(r, i, x)
        c.font = Font(name="Arial", size=10, bold=True)
        if i > 1:
            c.alignment = Alignment(horizontal="center")
    hojas = {}
    for f in filas:
        hojas[str(f.get("hoja", ""))] = hojas.get(str(f.get("hoja", "")), 0) + 1
    r += 2
    wk.cell(r, 1, "SEÑALES LEÍDAS POR HOJA DEL TABLERO").font = Font(name="Arial", size=10, bold=True)
    for k, (h, n) in enumerate(hojas.items(), 1):
        wk.cell(r + k, 1, f"Hoja {h}").font = Font(name="Arial", size=9)
        wk.cell(r + k, 2, n).alignment = Alignment(horizontal="center")
    r += len(hojas) + 2
    for k, t in enumerate([
            "Foto del momento en que se generó el listado (no se actualiza si después cambiás filas en el Excel).",
            "FALTAN EN EL LISTADO tiene que dar 0: es una señal del tablero que el programa no pasó al listado.",
            "Una señal doble (abierto/cerrado) son 2 filas del tablero y 2 filas del listado."]):
        wk.cell(r + k, 1, t).font = Font(name="Arial", size=9, italic=True, color="808080")
    wk.freeze_panes = "B2"


def escribir(salida, path, offset_inicial=None, salto=None, filas=None):
    """Listado con OFFSET y SCADA como fórmulas: si se agrega o borra una fila, todo se renumera solo."""
    from openpyxl.worksheet.table import Table, TableStyleInfo, TableFormula
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter
    inicio = offset_inicial if offset_inicial is not None else next(
        (x["offset"] for x in salida if isinstance(x["offset"], int)), OFFSET_INICIAL)
    salto = SALTO_CAMPO if salto is None else salto
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LISTADO"
    cab = [("ITEM", 6), ("NIVEL", 9), ("CAMPO", 36), ("FUNCIÓN", 15), ("ENTRADA / SALIDA", 14), ("TAG", 40), ("OFFSET", 9),
           ("SCADA", 11), ("SEÑAL EN TABLERO (ORIGINAL)", 62), ("OBSERVACIONES", 55), ("BITS SCADA", 8),
           ("AUX COMANDO", 6), ("AUX CÓDIGO", 6)]
    borde = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    for i, (t, w) in enumerate(cab, 1):
        c = ws.cell(1, i, t)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 30
    gris = PatternFill("solid", fgColor="EDF3FA")
    amarillo = PatternFill("solid", fgColor="FFF2CC")
    verde = PatternFill("solid", fgColor="E2EFDA")
    formulas = {1: _F_ITEM, 2: _F_NIVEL, 5: _F_ES, 7: _F_OFFSET, 8: _F_SCADA, 12: _F_COMPARTE, 13: _F_COD}
    campo_ant, alterna = None, False
    n = 0
    for n, s in enumerate(salida, 1):
        if s["campo"] != campo_ant:
            alterna, campo_ant = not alterna, s["campo"]
        r = n + 1
        vals = {3: s["campo"], 4: s["funcion"], 6: s["tag"], 9: s["original"], 10: s.get("obs", ""),
                11: str(s.get("bits", ""))}
        for i in range(1, 14):
            if i in formulas:
                v = _ajustar_fila(formulas[i], r)
            else:
                v = vals[i]
            c = ws.cell(r, i, v)
            alim = s["funcion"] == "ALIMENTACION"
            c.font = Font(name="Arial", size=9, bold=(i == 4), italic=alim,
                          color="808080" if (i >= 11 or alim) else "000000")
            c.border = borde
            if i in (1, 2, 5, 7, 8, 11):
                c.alignment = Alignment(horizontal="center")
            if i in (8, 11):
                c.number_format = "@"
            if s.get("revisar"):
                c.fill = amarillo
            elif s.get("manual"):
                c.fill = verde
            elif alterna:
                c.fill = gris
    ultima = max(n + 1, 2)
    # tabla de Excel: al insertar una fila dentro, Excel copia solo las fórmulas
    tabla = Table(displayName="Listado", ref=f"A1:M{ultima}")
    tabla.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    tabla._initialise_columns()
    for i, col in enumerate(tabla.tableColumns, 1):
        col.name = cab[i - 1][0]                  # Excel exige el mismo nombre que el título de la columna
        if i in formulas:
            col.calculatedColumnFormula = TableFormula(attr_text=formulas[i][1:])
    ws.add_table(tabla)
    dv = DataValidation(type="list", formula1='"' + ",".join(FUNCIONES + ("ALIMENTACION",)) + '"', allow_blank=True,
                        error="Elegí ALARMAS, SEÑALIZACION, COMANDO, MEDICION o ALIMENTACION", showErrorMessage=True)
    ws.add_data_validation(dv)
    dv.add(f"D2:D{ultima + 500}")
    ws.column_dimensions["L"].hidden = True
    ws.column_dimensions["M"].hidden = True
    ws.freeze_panes = "A2"

    # ---- hoja CAMPOS: código SCADA y nivel de cada campo + configuración de offsets ----
    wc = wb.create_sheet("CAMPOS")
    for i, (t, w) in enumerate([("CAMPO", 40), ("CÓDIGO SCADA", 14), ("NIVEL", 10), ("", 3),
                                ("CONFIGURACIÓN", 30), ("VALOR", 10)], 1):
        c = wc.cell(1, i, t if t else None)
        if t:
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
            c.fill = PatternFill("solid", fgColor="1F3864")
        wc.column_dimensions[get_column_letter(i)].width = w
    editable = PatternFill("solid", fgColor="FFFF00")
    vistos = []
    for s in salida:
        if s["campo"] not in [v[0] for v in vistos]:
            vistos.append((s["campo"], s.get("cod", "?"), s["nivel"], s.get("nivel_origen", "")))
    for r, (campo, cod, nivel, origen) in enumerate(vistos, 2):
        for i, v in enumerate((campo, cod, nivel), 1):
            c = wc.cell(r, i, v)
            c.font = Font(name="Arial", size=9, color="0000FF" if i > 1 else "000000")
            c.number_format = "@"
            if i > 1 and ("?" in str(v) or origen):
                c.fill = editable            # amarillo: revisar (sin nivel, o nivel que no salió del nombre)
        if origen:
            wc.cell(r, 8, origen).font = Font(name="Arial", size=9, italic=True, color="808080")
    wc.cell(1, 8, "POR QUÉ ESTÁ EN AMARILLO").font = Font(name="Arial", bold=True, size=10)
    wc.column_dimensions["H"].width = 60
    for r, (k, v, nota) in enumerate([("Offset inicial", inicio, "primer point number del RTAC"),
                                      ("Salto al cambiar de campo", salto, "último offset del campo + este valor")], 2):
        wc.cell(r, 5, k).font = Font(name="Arial", size=10, bold=True)
        c = wc.cell(r, 6, v)
        c.font = Font(name="Arial", size=10, color="0000FF")
        c.fill = editable
        wc.cell(r, 7, nota).font = Font(name="Arial", size=9, italic=True, color="808080")
    wc.freeze_panes = "A2"

    # ---- hoja CONTROL: lo leído del tablero contra lo que quedó en el listado ----
    if filas is not None:
        _hoja_control(wb, salida, filas)

    # ---- hoja AYUDA ----
    wa = wb.create_sheet("CÓMO AGREGAR")
    for linea in [
        "CÓMO AGREGAR O SACAR UNA SEÑAL",
        "",
        "1. En LISTADO, hacé clic derecho en una fila del campo -> Insertar -> Filas de la tabla arriba.",
        "2. Completá CAMPO (igual que las otras filas del campo), FUNCIÓN (de la lista), TAG y la señal original.",
        "3. OFFSET, SCADA, ITEM y NIVEL se calculan solos, y se renumeran todos los campos que siguen.",
        "   Para sacar una señal: borrá la fila (clic derecho -> Eliminar -> Filas de la tabla).",
        "",
        "Reglas que usan las fórmulas:",
        "  - El primer offset y el salto entre campos están en la hoja CAMPOS (celdas amarillas).",
        "  - Dentro de un campo: offset anterior + 1. Al cambiar de campo: mayor offset + salto.",
        "  - Un COMANDO con el mismo TAG que una SEÑALIZACION de arriba (mismo campo) usa su mismo offset y SCADA.",
        "    Comando doble (apertura/cierre): 2 filas, la 2ª sin TAG; apertura = offset de abierto, cierre = el de cerrado.",
        "  - SCADA = código del campo (hoja CAMPOS) . número de variable + bits.",
        "    Bits: columna BITS SCADA si tiene algo; si no: SEÑALIZACION = 2, COMANDO = 2C, ALARMAS = 1, MEDICION = A.",
        "  - Estado doble (abierto/cerrado): 2 filas. La 1ª con TAG (toma su offset y el SCADA); la 2ª con el TAG",
        "    vacío (toma el offset siguiente, sin SCADA). Para agregar uno: dos filas seguidas, la 2ª sin TAG.",
        "  - Las filas de un campo tienen que estar juntas, y el comando debajo de su estado.",
        "  - FUNCIÓN ALIMENTACION (alimentación del RTAC): sin offset ni SCADA, no corre la numeración.",
        "  - ENTRADA / SALIDA sale de la FUNCIÓN: COMANDO = SALIDA (DO); ALARMAS y SEÑALIZACION = ENTRADA (DI);",
        "    MEDICION = ENTRADA (AI).",
        "",
        "Campo nuevo: agregá una fila en la hoja CAMPOS con su nombre, código SCADA (ej. 105) y nivel.",
        "Nivel o código mal: corregilo en la hoja CAMPOS y se actualizan todas las filas de ese campo.",
        "",
        "Para pegar en el RTAC: copiá las columnas TAG y OFFSET y pegá con 'Pegar valores'.",
    ]:
        wa.append([linea])
    wa["A1"].font = Font(name="Arial", bold=True, size=13)
    wa.column_dimensions["A"].width = 110

    wb.calculation.fullCalcOnLoad = True          # Excel recalcula todo al abrir
    wb.save(path)


def _ajustar_fila(formula, r):
    """Pasa la fórmula escrita para la fila 2 a la fila r (solo las referencias relativas de fila)."""
    def cambiar(m):
        col, fila_abs, fila = m.group(1), m.group(2), int(m.group(3))
        return f"{col}{fila_abs}{fila if fila_abs else fila + r - 2}"
    # referencias tipo $C2, $C1, C$1, $C$1 (no toca textos entre comillas)
    partes = formula.split('"')
    for i in range(0, len(partes), 2):
        partes[i] = re.sub(r"(\$?[A-Z]{1,3})(\$?)(\d+)(?![\d(])", cambiar, partes[i])
    return '"'.join(partes)


# ===========================================================================
# LECTURA DE TABLERO EN PDF (impreso desde Excel, sin texto): OCR celda por celda
# ===========================================================================
DPI = 300
TESSERACT_WINDOWS = [r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                     r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"]
TITULOS_TABLERO = ["CAMPO", "NOMBRE DE LA SEÑAL", "MEDALLA", "NUMERO DEL CABLE", "NOMBRE DEL CABLE",
                   "NOMBRE DE BORNERA", "NUMERO DE BORNERA", "OBSERVACIONES", "HOJA PDF"]


_LIBS_OCR = []


def _ocr_libs():
    if _LIBS_OCR:                                   # la prueba de Tesseract se hace una sola vez
        return _LIBS_OCR[0]
    try:
        import cv2
        import numpy as np
        import pytesseract
    except ImportError as e:
        raise SystemExit(f"Para leer PDF falta instalar: pip install opencv-python pytesseract pymupdf  ({e})")
    import funcionales
    propio = os.path.join(carpeta_programa(), "tesseract")
    tessdata = None
    if os.path.exists(os.path.join(propio, "tesseract.exe")):          # Tesseract que viene con el .exe
        pytesseract.pytesseract.tesseract_cmd = os.path.join(propio, "tesseract.exe")
        tessdata = os.path.join(propio, "tessdata")
    else:
        for ruta in TESSERACT_WINDOWS:
            if os.path.exists(ruta):
                pytesseract.pytesseract.tesseract_cmd = ruta
    ocr = funcionales.TesseractSeguro(pytesseract, cv2)
    ocr.preparar(tessdata)
    problema = ocr.probar(np)                       # una lectura de prueba antes de empezar
    if problema:
        raise RuntimeError(
            "El lector de texto (Tesseract) no funciona en esta PC, y sin él no se pueden leer los planos.\n\n"
            f"Problema: {problema}\n\nTesseract: {ocr.cmd}\nIdiomas: {ocr.tessdata or '(los de Tesseract)'}")
    _LIBS_OCR.append((cv2, np, ocr))
    return cv2, np, ocr


def _pdf_a_imagenes(pdf, carpeta):
    """Convierte cada hoja a PNG (gris). Si la hoja tiene texto real, devuelve también sus palabras
    con posición en píxeles de la imagen: así no hace falta OCR. Devuelve [(png, palabras o None)]."""
    escala = DPI / 72.0
    hojas = []
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        doc = fitz.open(pdf)
        for i, pagina in enumerate(doc, 1):
            ruta = os.path.join(carpeta, f"p{i:03d}.png")
            pagina.get_pixmap(dpi=DPI, colorspace=fitz.csGRAY).save(ruta)
            m = pagina.rotation_matrix * fitz.Matrix(escala, escala)
            palabras = []
            for w in pagina.get_text("words"):
                r = fitz.Rect(w[:4]) * m
                palabras.append(((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2, w[4]))
            hojas.append((ruta, palabras if len(palabras) >= 15 else None))
        return hojas
    except ImportError:
        import subprocess
        import html
        info = subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout
        n = int(re.search(r"Pages:\s+(\d+)", info).group(1))
        for i in range(1, n + 1):
            base = os.path.join(carpeta, f"p{i:03d}")
            subprocess.run(["pdftoppm", "-r", str(DPI), "-gray", "-png", "-singlefile", "-f", str(i), "-l", str(i),
                            pdf, base], check=True)
            xml = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), "-bbox", pdf, "-"],
                                 capture_output=True, text=True).stdout
            palabras = [((float(x0) + float(x1)) / 2 * escala, (float(y0) + float(y1)) / 2 * escala, html.unescape(t))
                        for x0, y0, x1, y1, t in re.findall(
                            r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]*)</word>', xml)]
            hojas.append((base + ".png", palabras if len(palabras) >= 15 else None))
        return hojas


def _posiciones(np, suma, minimo):
    idx = np.where(suma > minimo)[0]
    pos, ini = [], None
    for i, v in enumerate(idx):
        ini = v if ini is None else ini
        if i == len(idx) - 1 or idx[i + 1] != v + 1:
            pos.append(int((ini + v) // 2))
            ini = None
    return pos


def _tabla_de_imagen(png, giro, palabras=None):
    """Detecta la grilla, une celdas combinadas y lee cada celda (texto del PDF si hay, si no OCR).
    Devuelve matriz de (texto, bloque)."""
    cv2, np, pytesseract = _ocr_libs()
    im = cv2.imdecode(np.fromfile(png, dtype=np.uint8), cv2.IMREAD_GRAYSCALE)   # rutas con acentos
    h0, w0 = im.shape
    if giro is not None:
        im = cv2.rotate(im, giro)
    if palabras is not None:                                   # llevar las palabras al mismo giro que la imagen
        if giro == cv2.ROTATE_90_CLOCKWISE:
            palabras = [(h0 - 1 - y, x, t) for x, y, t in palabras]
        elif giro == cv2.ROTATE_90_COUNTERCLOCKWISE:
            palabras = [(y, w0 - 1 - x, t) for x, y, t in palabras]
    _, bw = cv2.threshold(im, 140, 255, cv2.THRESH_BINARY)          # el gris de fondo desaparece
    inv = 255 - bw
    h, w = inv.shape
    horiz = cv2.morphologyEx(inv, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (60, 1)))
    vert = cv2.morphologyEx(inv, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, 60)))
    xs = _posiciones(np, (vert > 0).sum(axis=0), h * 0.10)
    ys = _posiciones(np, (horiz > 0).sum(axis=1), w * 0.10)
    xs = [x for i, x in enumerate(xs) if i == 0 or x - xs[i - 1] > 25]
    ys = [y for i, y in enumerate(ys) if i == 0 or y - ys[i - 1] > 25]
    if len(xs) < 4 or len(ys) < 4:
        return []
    limpio = cv2.bitwise_or(bw, cv2.bitwise_or(horiz, vert))         # imagen sin las líneas de la grilla
    nf, nc = len(ys) - 1, len(xs) - 1

    def hay_linea(mask, y0, y1, x0, x1):
        seg = mask[max(y0, 0):y1, max(x0, 0):x1]
        return seg.size and (seg > 0).any(axis=0 if (y1 - y0) < (x1 - x0) else 1).mean() > 0.5

    padre = {(i, j): (i, j) for i in range(nf) for j in range(nc)}

    def raiz(a):
        while padre[a] != a:
            padre[a] = padre[padre[a]]
            a = padre[a]
        return a

    for i in range(nf):
        for j in range(nc):
            if i + 1 < nf and not hay_linea(horiz, ys[i + 1] - 4, ys[i + 1] + 5, xs[j] + 6, xs[j + 1] - 6):
                padre[raiz((i + 1, j))] = raiz((i, j))
            if j + 1 < nc and not hay_linea(vert, ys[i] + 6, ys[i + 1] - 6, xs[j + 1] - 4, xs[j + 1] + 5):
                padre[raiz((i, j + 1))] = raiz((i, j))
    bloques = {}
    for c in padre:
        bloques.setdefault(raiz(c), []).append(c)
    texto = {}
    for celdas in bloques.values():
        i0, i1 = min(c[0] for c in celdas), max(c[0] for c in celdas)
        j0, j1 = min(c[1] for c in celdas), max(c[1] for c in celdas)
        img = limpio[ys[i0] + 4:ys[i1 + 1] - 3, xs[j0] + 4:xs[j1 + 1] - 3]
        t = ""
        if palabras is not None:                                     # texto real del PDF
            dentro = [(y, x, w) for x, y, w in palabras
                      if xs[j0] <= x <= xs[j1 + 1] and ys[i0] <= y <= ys[i1 + 1]]
            dentro.sort()
            renglones = []
            for y, x, w in dentro:
                if renglones and abs(y - renglones[-1][0]) < 15:
                    renglones[-1][1].append((x, w))
                else:
                    renglones.append([y, [(x, w)]])
            t = " ".join(w for _, ws in renglones for _, w in sorted(ws))
        elif (img < 128).sum() >= 40:                                # si no, celda vacía
            g = cv2.copyMakeBorder(img, 15, 15, 15, 15, cv2.BORDER_CONSTANT, value=255)
            t = pytesseract.image_to_string(g, lang="spa", config="--psm 6" if img.shape[0] > 120 else "--psm 7")
            t = " ".join(t.replace("|", " ").split())
        for c in celdas:
            texto[c] = (t, (i0, j0))
    return [[texto[(i, j)] for j in range(nc)] for i in range(nf)]


def _leer_hoja(args):
    """Prueba la hoja girada a la derecha, a la izquierda y derecha hasta encontrar el encabezado."""
    n, png, palabras = args
    cv2, _, _ = _ocr_libs()
    giros = (None, cv2.ROTATE_90_CLOCKWISE, cv2.ROTATE_90_COUNTERCLOCKWISE) if palabras else \
            (cv2.ROTATE_90_CLOCKWISE, cv2.ROTATE_90_COUNTERCLOCKWISE, None)
    for giro in giros:
        tabla = _tabla_de_imagen(png, giro, palabras)
        if any("NOMBRE DE LA" in t[0].upper() for f in tabla for t in f):
            return n, tabla
    return n, []


def _arreglar_ocr(col, t):
    t = t.strip(" .,;:-_'\"")
    if col == 5:                                     # nombre de bornera: X2, X0, XDB1, FCM2...
        t = t.upper().replace(" ", "")
        t = re.sub(r"^XX", "X", t)
        if re.match(r"^X[O0-9]", t):
            t = re.sub(r"(?<=[A-Z])O(?=\d|$)", "0", t)
            t = re.sub(r"^X0O$", "X0", t)
    if col in (3, 6):                                # números
        t2 = t.replace("O", "0").replace("o", "0").replace("l", "1").replace("I", "1")
        t = t2 if re.fullmatch(r"\d+", t2) else t
    return t


def leer_pdf(pdf, progreso=None):
    import difflib
    from concurrent.futures import ThreadPoolExecutor, as_completed
    _ocr_libs()
    avisar_progreso = progreso or (lambda texto: print(texto))
    with tempfile.TemporaryDirectory() as carpeta:
        avisar_progreso("Convirtiendo el PDF a imágenes...")
        pngs = _pdf_a_imagenes(pdf, carpeta)
        hojas = {}
        with ThreadPoolExecutor(max_workers=max(2, (os.cpu_count() or 2))) as ex:
            tareas = [ex.submit(_leer_hoja, (n, png, pal)) for n, (png, pal) in enumerate(pngs, 1)]
            for i, t in enumerate(as_completed(tareas), 1):
                n, tabla = t.result()
                hojas[n] = tabla
                avisar_progreso(f"Leyendo PDF: hoja {i} de {len(pngs)}")

    filas, campo, medalla, sin_tabla = [], None, None, []
    sin_nombre = None              # campo cuyo recuadro quedó vacío al pie de una hoja (el nombre está en la siguiente)

    def renombrar(viejo, nuevo):
        for fx in filas:
            if fx["campo"] == viejo:
                fx["campo"] = nuevo

    def es_pedacito(t):
        return len(t) <= 8 and (not re.search(r"\d", t) or re.fullmatch(r"[\d.,/ ]*KV", t.upper()))

    for n in sorted(hojas):
        tabla = hojas[n]
        hdr = next((i for i, f in enumerate(tabla) if any("NOMBRE DE LA" in t[0].upper() for t in f)), None)
        if hdr is None:
            sin_tabla.append(n)
            continue
        j0 = next(j for j, t in enumerate(tabla[hdr]) if "NOMBRE DE LA" in t[0].upper()) - 1
        primera, bloque = True, None
        for f in tabla[hdr + 1:]:
            celdas = f[j0:j0 + 7]
            if len(celdas) < 2 or not celdas[1][0]:
                continue
            # si en esta hoja no se vio alguna raya de columna (bornera, cable...), igual se toma la señal
            celdas = list(celdas) + [("", None)] * (7 - len(celdas))
            vals = [c[0] for c in celdas]
            nombre, b = vals[0], celdas[0][1]          # b = recuadro (celda combinada) del campo
            if primera:
                # primera fila de la hoja: puede ser el mismo campo que venía de la hoja anterior
                if sin_nombre and nombre and not es_pedacito(nombre):
                    renombrar(sin_nombre, nombre)      # el recuadro vacío del pie era este campo
                    campo = nombre
                elif nombre and campo and es_pedacito(nombre):
                    nuevo = f"{campo} {nombre}"        # pedacito del nombre que pasó a esta hoja
                    renombrar(campo, nuevo)
                    campo = nuevo
                elif nombre and nombre != campo:
                    campo, medalla = nombre, None
                sin_nombre = None
            elif b != bloque:
                # recuadro nuevo dentro de la hoja = campo nuevo
                if nombre:
                    if nombre != campo:
                        campo, medalla = nombre, None
                else:                                  # recuadro vacío: el nombre aparece en la hoja siguiente
                    campo = sin_nombre = f"CAMPO SIN NOMBRE (hoja {n})"
                    medalla = None
            bloque, primera = b, False
            if vals[2]:
                medalla = re.sub(r"^TC\s*[O0]\s*([A-Z]+)\s*", r"TC 0 \1 ", vals[2].upper()).strip()
            obs = ""
            if "FUTURO" in " ".join(vals[3:]).upper():
                obs = "SEÑAL A FUTURO"
                vals[3:] = [v if not re.search(r"SE.AL|FUTURO", v.upper()) else "" for v in vals[3:]]
            vals = [_arreglar_ocr(j, v) for j, v in enumerate(vals)]
            filas.append({"hoja": n, "campo": campo, "senal": vals[1], "medalla": medalla, "ncable": vals[3],
                          "cable": vals[4], "bornera": vals[5], "borne": vals[6], "obs": obs})
    return filas, sin_tabla


def guardar_tablero_leido(filas, path):
    """Guarda lo leído del PDF con el mismo formato que el tablero en Excel."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TABLERO DE INTERCONEXION"
    ws["A1"] = "TABLERO DE INTERCONEXIÓN (leído del PDF con OCR — revisar)"
    for i, t in enumerate(TITULOS_TABLERO, 1):
        ws.cell(3, i, t).font = Font(bold=True)
    campo_ant, med_ant = None, None
    for r, f in enumerate(filas, 4):
        ws.cell(r, 1, f["campo"] if f["campo"] != campo_ant else None)
        ws.cell(r, 2, f["senal"])
        ws.cell(r, 3, f["medalla"] if (f["medalla"] != med_ant or f["campo"] != campo_ant) else None)
        for j, k in enumerate(["ncable", "cable", "bornera", "borne", "obs", "hoja"], 4):
            v = f[k]
            ws.cell(r, j, int(v) if isinstance(v, str) and v.isdigit() else v)
        campo_ant, med_ant = f["campo"], f["medalla"]
    for col, w in zip("ABCDEFGHI", (34, 50, 14, 10, 16, 12, 12, 18, 9)):
        ws.column_dimensions[col].width = w
    wb.save(path)



# ===========================================================================
# REGLAS (se leen de reglas.xlsx, al lado del programa; si no existe se crea con estos valores)
# ===========================================================================
def carpeta_programa():
    if getattr(sys, "frozen", False):                 # corriendo como .exe
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


RUTA_REGLAS = None


def _fila_hoja(ws, valores, negrita=False, fondo=None):
    r = ws.max_row + 1 if ws.max_row > 1 or ws.cell(1, 1).value else 1
    for i, v in enumerate(valores, 1):
        c = ws.cell(r, i, v)
        c.font = Font(name="Arial", size=10, bold=negrita, color="FFFFFF" if fondo else "000000")
        if fondo:
            c.fill = PatternFill("solid", fgColor=fondo)


def crear_reglas(path):
    """Escribe reglas.xlsx con las reglas actuales."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AYUDA"
    for linea in [
        "REGLAS DEL PROGRAMA 'LISTADO DE SEÑALES'",
        "",
        "Este archivo tiene que estar en la misma carpeta que ListadoSenales.exe. Si lo cambiás, cerrá y volvé a abrir el programa.",
        "",
        "CONFIG: offset inicial, salto entre campos y dígito de nivel de tensión para el tag SCADA.",
        "RECONOCIMIENTO: cómo se reconoce cada texto del tablero. Se revisa de arriba hacia abajo y gana la primera fila que coincide.",
        "   APLICA: TRAFO = solo en campos de transformador; TODOS = en cualquier campo.",
        "   TEXTO A BUSCAR: en mayúsculas y sin acentos. '.*' = cualquier cosa en el medio; 'A|B' = A o B; '(DE )?' = 'DE ' opcional.",
        "   CLAVE: a qué señal corresponde (ver hoja SEÑALES). CMD_ABRIR / CMD_CERRAR / CMD_SUBIR / CMD_BAJAR = comandos; IGNORAR = no va al listado; ALIMENTACION = va sin offset (alimentación del RTAC).",
        "   MITAD: para señales dobles, 0 = abierto/local/extraído, 1 = cerrado/remoto/insertado. Vacío en las simples.",
        "SEÑALES: cómo se arma el TAG de cada clave (nomenclatura del dump SCADA).",
        "   TAG CELDA MT: se usa en campos de menos de KV_AT_DESDE kV, con PREFIJO_MT delante (C1_Int-Linea_I3_AbCe).",
        "   TAG CAMPO AT / TRAFO: campos de KV_AT_DESDE kV o más, y transformadores (C1_TR01_TRA_Int_AbCe, C1_TR01_TRA_Buch-Ds).",
        "   {AT} {MT} {BT}: tensiones del trafo tomadas de su nombre (66/13.2 KV -> 66, IT_MT_DEFECTO, 13).",
        "   DOBLE: SI = estado doble (abierto/cerrado): 2 filas y 2 offsets seguidos, un solo TAG y un solo tag SCADA (2 bits).",
        "   FUNCIÓN: vacío = automática (doble -> SEÑALIZACION, simple -> ALARMAS); si no, ALARMAS / SEÑALIZACION / COMANDO / MEDICION.",
        "PREFIJOS (hoja CONFIG): {n} = número de trafo con 2 dígitos (01, 02...).",
        "",
        "Para agregar un texto nuevo del tablero: agregá una fila en RECONOCIMIENTO con una CLAVE que ya exista en SEÑALES.",
    ]:
        ws.append([linea])
    ws["A1"].font = Font(name="Arial", bold=True, size=13)
    ws.column_dimensions["A"].width = 140

    ws = wb.create_sheet("CONFIG")
    _fila_hoja(ws, ["PARAMETRO", "VALOR", "DESCRIPCIÓN"], True, "1F3864")
    _fila_hoja(ws, ["VERSION_REGLAS", REGLAS_VERSION, "No cambiar: lo usa el programa"])
    _fila_hoja(ws, ["OFFSET_INICIAL", OFFSET_INICIAL, "Primer point number del RTAC"])
    _fila_hoja(ws, ["SALTO_CAMPO", SALTO_CAMPO, "Al cambiar de campo: último offset usado + este valor"])
    for kv, dig in NIVEL_DIGITO.items():
        _fila_hoja(ws, [f"NIVEL_{kv}", dig, f"Dígito del tag SCADA para campos de {kv} kV"])
    _fila_hoja(ws, ["KV_AT_DESDE", KV_AT_DESDE, "Desde esta tensión (kV) el campo usa la nomenclatura de AT"])
    _fila_hoja(ws, ["IT_MT_DEFECTO", IT_MT_DEFECTO, "Tensión MT de la imagen térmica si el nombre del trafo no la trae"])
    _fila_hoja(ws, ["PREFIJO_MT", PREFIJO_MT, "Prefijo del TAG en celdas MT"])
    _fila_hoja(ws, ["PREFIJO_AT", PREFIJO_AT, "Prefijo del TAG en campos AT que no son de un trafo (líneas)"])
    _fila_hoja(ws, ["PREFIJO_AT_TRAFO", PREFIJO_AT_TRAFO, "Prefijo del TAG en campos AT de un trafo"])
    _fila_hoja(ws, ["PREFIJO_TRAFO", PREFIJO_TRAFO, "Prefijo del TAG en el transformador"])
    _fila_hoja(ws, ["TAG_COMANDO_TAP", TAG_COMANDO_TAP, "TAG del comando subir/bajar TAP (va después del PREFIJO_TRAFO)"])
    for col, w in zip("ABC", (20, 12, 60)):
        ws.column_dimensions[col].width = w

    ws = wb.create_sheet("RECONOCIMIENTO")
    _fila_hoja(ws, ["APLICA", "TEXTO A BUSCAR", "CLAVE", "MITAD"], True, "1F3864")
    for patron, clave, mitad in REGLAS_TRAFO:
        _fila_hoja(ws, ["TRAFO", patron, clave, mitad])
    for patron, clave, mitad in REGLAS:
        _fila_hoja(ws, ["TODOS", patron, clave, mitad])
    for col, w in zip("ABCD", (10, 70, 14, 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("SEÑALES")
    _fila_hoja(ws, ["CLAVE", "TAG CELDA MT", "TAG CAMPO AT / TRAFO", "DOBLE", "FUNCIÓN"], True, "1F3864")
    for clave, (tag_mt, tag_at, doble) in SENALES.items():
        _fila_hoja(ws, [clave, tag_mt, tag_at, "SI" if doble else "NO", FUNCION_CLAVE.get(clave, "")])
    for col, w in zip("ABCDE", (14, 32, 32, 8, 16)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def cargar_reglas(path):
    """Lee reglas.xlsx y reemplaza las reglas internas. Devuelve un texto con lo que cargó."""
    global OFFSET_INICIAL, SALTO_CAMPO, NIVEL_DIGITO, NIVEL_TEXTO, REGLAS, REGLAS_TRAFO, SENALES, FUNCION_CLAVE
    global KV_AT_DESDE, IT_MT_DEFECTO, PREFIJO_MT, PREFIJO_AT, PREFIJO_AT_TRAFO, PREFIJO_TRAFO, TAG_COMANDO_TAP
    wb = openpyxl.load_workbook(path, data_only=True)
    falta = [h for h in ("CONFIG", "RECONOCIMIENTO", "SEÑALES") if h not in wb.sheetnames]
    if falta:
        raise ValueError(f"A reglas.xlsx le faltan las hojas: {', '.join(falta)}")

    nivel_dig, nivel_txt = {}, {}
    for fila in wb["CONFIG"].iter_rows(min_row=2, values_only=True):
        if not fila or fila[0] is None:
            continue
        clave, valor = str(fila[0]).strip().upper(), fila[1]
        if clave == "VERSION_REGLAS":
            continue
        if clave == "OFFSET_INICIAL":
            OFFSET_INICIAL = int(valor)
        elif clave == "SALTO_CAMPO":
            SALTO_CAMPO = int(valor)
        elif clave == "KV_AT_DESDE":
            KV_AT_DESDE = int(valor)
        elif clave == "IT_MT_DEFECTO":
            IT_MT_DEFECTO = str(valor).strip()
        elif clave in ("PREFIJO_MT", "PREFIJO_AT", "PREFIJO_AT_TRAFO", "PREFIJO_TRAFO", "TAG_COMANDO_TAP"):
            globals()[clave] = "" if valor is None else str(valor).strip()
        elif clave.startswith("NIVEL_"):
            nivel_dig[clave[6:]] = str(valor).strip()
        elif clave.startswith("TEXTO_"):
            nivel_txt[clave[6:]] = str(valor).strip()
    if nivel_dig:
        NIVEL_DIGITO = nivel_dig
    if nivel_txt:
        NIVEL_TEXTO = nivel_txt

    trafo, todos = [], []
    for n, fila in enumerate(wb["RECONOCIMIENTO"].iter_rows(min_row=2, values_only=True), 2):
        if not fila or not fila[1] or not fila[2]:
            continue
        texto = str(fila[1]).strip()
        if re.search(r"[\\()|.*?\[\]^$]", texto):        # tiene símbolos de búsqueda: se respeta tal cual
            patron = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
        else:                                             # texto simple
            patron = re.escape(norm(texto))
        try:
            re.compile(patron)
        except re.error as e:
            raise ValueError(f"reglas.xlsx, hoja RECONOCIMIENTO, fila {n}: el texto '{fila[1]}' tiene un error ({e})")
        mitad = None if fila[3] in (None, "") else int(fila[3])
        regla = (patron, str(fila[2]).strip().upper(), mitad)
        (trafo if str(fila[0] or "").strip().upper() == "TRAFO" else todos).append(regla)
    REGLAS_TRAFO, REGLAS = trafo, todos

    senales, funciones = {}, {}
    for fila in wb["SEÑALES"].iter_rows(min_row=2, values_only=True):
        if not fila or not fila[0]:
            continue
        clave = str(fila[0]).strip().upper()
        senales[clave] = (str(fila[1] or "").strip(), str(fila[2] or "").strip(),
                          str(fila[3] or "").strip().upper() in ("SI", "SÍ", "S", "1", "TRUE"))
        fn = norm(fila[4]) if len(fila) > 4 and fila[4] else ""
        fn = "SEÑALIZACION" if fn.startswith("SE") else fn
        if fn in FUNCIONES:
            funciones[clave] = fn
    SENALES, FUNCION_CLAVE = senales, funciones
    return f"{len(trafo) + len(todos)} reglas de reconocimiento, {len(senales)} señales"


def _version_reglas(path):
    try:
        for fila in openpyxl.load_workbook(path, read_only=True, data_only=True)["CONFIG"].iter_rows(values_only=True):
            if fila and str(fila[0]).strip().upper() == "VERSION_REGLAS":
                return int(fila[1])
    except Exception:
        pass
    return 1


def preparar_reglas():
    """Usa reglas.xlsx si está al lado del programa; si no está, lo crea con las reglas de fábrica."""
    global RUTA_REGLAS
    RUTA_REGLAS = os.path.join(carpeta_programa(), "reglas.xlsx")
    if os.path.exists(RUTA_REGLAS) and _version_reglas(RUTA_REGLAS) < REGLAS_VERSION:
        respaldo = os.path.join(carpeta_programa(), f"reglas_anteriores_v{_version_reglas(RUTA_REGLAS)}.xlsx")
        try:
            os.replace(RUTA_REGLAS, respaldo)
        except OSError:
            pass
    if not os.path.exists(RUTA_REGLAS):
        try:
            crear_reglas(RUTA_REGLAS)
        except OSError:
            return "reglas internas (no pude crear reglas.xlsx)"
    return cargar_reglas(RUTA_REGLAS)


# ===========================================================================
# PROCESO COMPLETO (lo usan la ventana y el modo consola)
# ===========================================================================
def leer_cualquier_tablero(tablero, progreso=None):
    """Excel o PDF -> (filas del tablero, aviso). Si es PDF deja al lado lo leído, para revisar."""
    aviso = ""
    if tablero.lower().endswith(".pdf"):
        filas_pdf, sin_tabla = leer_pdf(tablero, progreso)
        if not filas_pdf:
            raise ValueError("No pude leer ninguna señal del PDF. ¿Es un tablero de interconexión?")
        nombre = re.sub(r"\.pdf$", "", os.path.basename(tablero), flags=re.I)
        leido = os.path.join(os.path.dirname(os.path.abspath(tablero)), f"{nombre}_leido_del_PDF.xlsx")
        guardar_tablero_leido(filas_pdf, leido)
        aviso = f"Lo leído del PDF quedó en {os.path.basename(leido)} (conviene revisarlo)."
        if sin_tabla:
            aviso += f" No encontré tabla en las hojas {sin_tabla}."
        tablero = leido
    filas = leer_tablero(tablero)
    if ULTIMA_LECTURA["sin_tabla"] and not tablero.lower().endswith("_leido_del_pdf.xlsx"):
        aviso = (aviso + " " if aviso else "") + (
            f"Se leyeron las hojas: {', '.join(ULTIMA_LECTURA['leidas'])}. "
            f"Sin tabla de tablero (no se usaron): {', '.join(ULTIMA_LECTURA['sin_tabla'])}.")
    return filas, aviso


def registrar(carpeta, texto):
    """Agrega una línea a ListadoSenales_log.txt (al lado del tablero / los PDF), para saber qué pasó si algo falla."""
    import datetime
    try:
        with open(os.path.join(carpeta, "ListadoSenales_log.txt"), "a", encoding="utf-8") as fh:
            fh.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {texto}\n")
    except OSError:
        pass


def leer_funcionales_pdf(pdfs, progreso=None):
    """Esquemas funcionales -> lecturas (una por PDF). Deja al lado LECTURA_FUNCIONALES.xlsx para revisar."""
    import time
    import funcionales
    carpeta = os.path.dirname(os.path.abspath(pdfs[0]))
    registrar(carpeta, f"--- Funcionales: {', '.join(os.path.basename(p) for p in pdfs)}")
    libs = _ocr_libs()
    registrar(carpeta, f"Tesseract: {libs[2].cmd}  |  idiomas: {libs[2].tessdata or '(los de Tesseract)'}"
                       + (f"  (copiados a {libs[2].idiomas_copiados} porque la ruta tenía ñ o tildes)"
                          if libs[2].idiomas_copiados else "") + "  |  prueba de lectura: OK")
    ultimo = [0.0]

    def avance(texto):
        if progreso:
            progreso(texto)
        if time.time() - ultimo[0] > 20 or "hoja" not in texto:      # al log, cada 20 s como mucho
            ultimo[0] = time.time()
            registrar(carpeta, texto)
    t0 = time.time()
    lecturas = funcionales.leer_funcionales(pdfs, libs, avance)
    registrar(carpeta, f"Lectura terminada en {time.time() - t0:.0f} s: "
                       + ", ".join(f"{os.path.basename(l['pdf'])} {len(l['filas'])} canales" for l in lecturas))
    aviso = ""
    try:
        ruta = funcionales.guardar_lectura(lecturas, os.path.join(carpeta, "LECTURA_FUNCIONALES.xlsx"))
        aviso = f"Lo leído de los funcionales quedó en {os.path.basename(ruta)} (para revisar)."
    except OSError:
        aviso = "No pude guardar LECTURA_FUNCIONALES.xlsx (¿está abierto en Excel?)."
    return lecturas, aviso


def filas_de_funcionales(lecturas, pdfs):
    """Modo normalizado: señales del funcional -> filas del tablero para generar()."""
    import funcionales
    return funcionales.filas_normalizadas(lecturas, reconocer, _es_clave_trafo, funcionales.ruta_campos(pdfs))


def modo_consola_funcionales(modo, pdfs):
    import funcionales
    print(f"Reglas: {preparar_reglas()}")
    lecturas, aviso = leer_funcionales_pdf(pdfs, progreso=print)
    if modo.lower().startswith("n"):
        filas = filas_de_funcionales(lecturas, pdfs)
        salida = generar(filas)
        destino = os.path.join(os.path.dirname(os.path.abspath(pdfs[0])),
                               f"LISTADO_{funcionales.nombre_estacion(pdfs)}.xlsx")
        escribir(salida, destino, filas=filas)
        print(f"Listo (normalizado): {len(salida)} filas -> {destino}")
    else:
        res, archivos, corregidos = funcionales.generar_rtac(lecturas, pdfs,
                                                             nombre=funcionales.nombre_estacion(pdfs))
        rev = sum(1 for t in ("DI", "DO") for f in res[t] if funcionales.amarilla(f["obs"]))
        print(f"Listo (RTAC): {len(res['DI'])} DI, {len(res['DO'])} DO, {len(res['BO'])} BO DNP"
              + (f", {rev} filas para revisar (amarillo)" if rev else ""))
        if corregidos:
            print(f"Se usaron {corregidos} nombres de campo corregidos en CAMPOS_RTAC.xlsx")
        for a in archivos:
            print("   ", a)
    if aviso:
        print(aviso)


def archivo_cambios(tablero):
    nombre = re.sub(r"\.(xlsx?|xlsm|pdf)$", "", os.path.basename(tablero), flags=re.I)
    return os.path.join(os.path.dirname(os.path.abspath(tablero)), f"{nombre}_cambios.json")


def cambios_vacios():
    return {"renombres": {}, "quitadas": [], "agregadas": []}


def leer_cambios(tablero):
    import json
    try:
        with open(archivo_cambios(tablero), encoding="utf-8") as fh:
            c = json.load(fh)
        return {"renombres": dict(c.get("renombres", {})), "quitadas": [list(q) for q in c.get("quitadas", [])],
                "agregadas": list(c.get("agregadas", []))}
    except (OSError, ValueError):
        return cambios_vacios()


def guardar_cambios(tablero, cambios):
    import json
    ruta = archivo_cambios(tablero)
    if not any(cambios.values()):
        if os.path.exists(ruta):
            os.remove(ruta)
        return
    with open(ruta, "w", encoding="utf-8") as fh:
        json.dump(cambios, fh, ensure_ascii=False, indent=1)


def clave_quitada(filas, fila):
    """Cómo se recuerda una señal del tablero que se quitó: campo, texto y cuál de las repetidas es."""
    iguales = [f["fila"] for f in filas if norm(f["campo"]) == norm(fila["campo"]) and f["senal"] == fila["senal"]]
    return [fila["campo"], fila["senal"], iguales.index(fila["fila"])]


def aplicar_cambios(filas, cambios):
    """Tablero leído + cambios a mano (campos renombrados, señales quitadas y agregadas) -> filas para el listado."""
    ren = {norm(k): v for k, v in cambios.get("renombres", {}).items()}
    filas = [dict(f, campo=ren.get(norm(f["campo"]), f["campo"])) for f in filas]
    cuenta, quitar = {}, {(norm(q[0]), q[1], q[2]) for q in cambios.get("quitadas", [])}
    quedan = []
    for f in filas:
        k = (norm(f["campo"]), f["senal"])
        n = cuenta.get(k, 0)
        cuenta[k] = n + 1
        if (k[0], k[1], n) not in quitar:
            quedan.append(f)
    return sorted(quedan + [dict(a) for a in cambios.get("agregadas", [])], key=lambda f: f["fila"])


def nombre_listado(tablero):
    nombre = re.sub(r"\.(xlsx?|xlsm|pdf)$", "", os.path.basename(tablero), flags=re.I)
    return os.path.join(os.path.dirname(os.path.abspath(tablero)), f"LISTADO_{nombre}.xlsx")


def modo_consola(tablero):
    print(f"Reglas: {preparar_reglas()}")
    filas, aviso = leer_cualquier_tablero(tablero)
    cambios = leer_cambios(tablero)
    if any(cambios.values()):
        filas = aplicar_cambios(filas, cambios)
        print(f"Se aplicaron los cambios a mano de {os.path.basename(archivo_cambios(tablero))}")
    salida = generar(filas)
    destino = nombre_listado(tablero)
    escribir(salida, destino, filas=filas)
    rev = sum(1 for s in salida if s.get("revisar"))
    print(f"Listo: {len(salida)} filas -> {destino}" + (f"  ({rev} para revisar, en amarillo)" if rev else ""))
    if aviso:
        print(aviso)


# ===========================================================================
# VENTANA
# ===========================================================================
ICONO_32 = "iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAGWUlEQVR4XqWXXWycRxWGn5n5vv12vbbj+Ke2azduUWgTB5SqDXKIUhqqqmpKuQCpuQWVitJy05tIcEPk3paLXjUqglwhECxNgZY6qBdcNUqqtmkIpPzlxy7YCf63s7/fNzNoZtd2nN21Tf1KK1lre94z73nPOXMEIDhxQjA6aoYOPf8U1r6EtSNAG1j877cHWztiGSHOI8Sr42dff4cTJySjo1bwzDOKXE7vOvjca0qFL1hrsUZTI//MkMIiaqFbC8ZKhFQIIdA6Pjlx7qcvOm7/J7sOPvtaELa+oCt54xmFkJ+Z2f+7pVgJSUw1AiUtmTABa/35KpWVSXzr5MS5Uy+KoYPfeVKq1JhJ4gSB2q7kjrySKIb7Z+jJlnwSl0opLk32eFW8tBYtgzAwunI0AI5bp7vwud5Wvp3ksVZ0Zkv8/Ntv09tagTSc+tNezl4doCtbJDHSMQnPCccliBFrtCN2t98WlDDkyyHfGrlE744KcwVF6ZbkzYv3EyqDtav3U1VOMeICyG7XcNW8Q0Ur7morcOyhv1EuQ2ukmVxM8/ebXaTDBLNOYCeAyErnjDuv7ZwqpdzSZwXu9rfKKY7uu8o9nUUKFUUqhHPXBpnJZwiVbsBkrfNAXd7L5TJa62oZ1YVXhY9fCKIoQkjhcktrKubZL1/EGLzh3NX++Mm9VfOtyX87hAtgFe7AJEkY3vdFenv7/M/uu0ZwChUKef588QLCJiyW0zz+wHWG+xfIlwWZlGFiNsP71+8mk4rvkH8NawH4BqHJZFp48ujTtLXtQOvGAVSLyRIEATPT01y/9k9SQcR3D19ASdBGkgo1710d5OZylp0tRf9dw4s0/Pb/gJSW5XLIgV03ePTzU+RLzj/GJ/aDiX4vvxJ2pQfUYU0Ba1FKUSwWODP2Nr19/SRxvGkKpib/jQrSHHvorygF2grSgeHGfMSZy5/DWMFSKUIb4SshUFVvrEAMHXyuzmZxHG9sQlGtnUAKtGxhd88CY9/P+Vs6AzqShWKKv0z2oKQh0ZL2FsNbF+/l9fcepD2q+EAd1pmwmtrqEAnDcNNEKJGwUAh4+gv/IhtZ5guS0BEa6EhXeHzPf3ygQsFiXvHSPx4l5crxtsJrGMCRx55gYGDQK9GwCiwoJVlcLnH5/RzfO/wxQlo6M+5wKFQgsbBUFH4KtmU0x08f4fJUNz2tBV+yK1hXBUZrWlqyHDgw4uvb+LHcuAwFhpgd7DJvcunTbsqEYA1RqNk/8F8/Ad1/d2Q1pz+6jzc+3kN3q58F65St6wPu1svLi0RRL8aszfQ74WSUdoHTH/Ty4/Gvk0kHLBZTfPX+cX73/O99L0iHMDmfZnTsEdJhfPssaKCAtb65xJUyv8n9ko6OTq9IEwGQQlIsFZmZnmRnqyCQZcqJ5OjwVVRg0SXl1Xh57BAT8210tdTfvs6EzoAqCJidmeHG1FQt/416cbUMpFLVVFlLbBSR0nxpaIokho6WqvS5j/bS2VKqk77eAzW4bphKpWhvb2+agpU54PpEqVQiDBXFimJP7xx7e+fRBmbzES+PHW4qfdMAlFR845vH6L970BOsPuzWwXlDUnHp+vUvWFqYppyk2T94k2xaIwW8+s7DjM+1rzxC6jzUtAqy2VZ2Dd3n+7xNR02rwBhDV1cXnZ3dzM5MISU8fM9NZAbevTDAqbP72bmB9PUB1ExYKhaZGL+2JQUWFxeYm5vGiojOTJGv7J5gaTHgR394pDoPtgBXhj6lqx4wmtNv/IooSntTNoNrUHESoyslEpvhgbsmGeor8sPcIT650U13dn3DaQL3IHGNd43IlaIjdrN+M7ggUqFiphDw1L4rfHili5+cfZDOJiVXD+EeJDbf6F3oJuMGAtS8aYm1K7kSe/tm+cFvjxBsUfqq6Dbv3oTnhVROAtc5V1GVv/lnJT3FOGC4b5a3Lu3mw0/7aIsqfgRvAl3ltOedB14RQjzmNjLEej9sCoufblNLrVyZ2UlbVG7acG6/m1tNhHArDK/I8XM/O6N1+aRKtQT+WrX1aStw+gTSslCI/Brm6n9DuLOttY7LcTpu6RZEt6MlceGkDFJSqNDtClvh91gJYoMHdA0Cd7bjcFyO03FLcjnjVmW3rRprvmatedetc+AXueZ1uE7Tje9dO2vJne04/Gbs1vNczvwP5z4Aor7eU9MAAAAASUVORK5CYII="
ICONO_64 = "iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAL10lEQVR4Xu1ba2xUxxX+Zu5j764XG2MnNmAIJjxiCAFKIOCQZ5uXEtFHilTRRK3apn8qVVV/Vkpcp1KkNlIfUaWqUYIitUkfqZpKQQohUZqKxBCgOA0FKyaAAZvaQIxf+7h7752pztxds2vW3rtrr71R+0krLGPv+jvnzDffOXOH4VowoI0B7YL+q7n1O3dIwb8GyG1SynVg0PP8TuVAwmWMHQPYAcbFH890vLDf/+PaONAuAdBrHCz3L1c/pIjfsPW7D4KxHwFiO+c6k1JACq9yiE4BxjUwxiGEKwH+HqR85uzB5/dmBUJxJFwNQFsbR3u7WLHl69WuVvVzpunfhpQQnkMx88AkAxj/TEQAlC0mwaBxzQAYg/TcF3Uv9sNPDr08kuGaFQA/80u376plXnSvpplbPCfpp5tB+2yQngSUPACaYWmelzoktbEHz733ypX0khCUUYY2oOGWx6qYG32Ta8YW1004ivhnnXwmgQwacSJuxJG4EmfizrFzpyr9UCT0a80IbfbcpMPAjErNOmMSOhd5XxMELQfEibgRR+JKnIm7+p1lrd+6n/Hwm8JJumCsYlWeyDuehtGkqb6+KmESUjLMs1IwuMiV+YmQ0uWGpUuReKCnY/c+ndaCEL3tGoRUalGh4Ewi6ehorh/Czo0nYbtMfS+zp+kceLVzFc4NVsPUBen3JGAMQkghWDvQ9ra+dNuFrRzaZiFSxL9iBY8ynnR1fO/Oo9h110kgkS4AIqoBdgJ45XBL4fQxaEKkJGfaZuKucyEeZ3pIk67wKlX0aKHGUwbWLryMHbecxugg7fF+ADzJUG1J7Otagp7BGlRbNgTt2FNBMsE0XeOu/TiXnN1OJsff5ysTnAkkHAM71p1ENOypxapraSEkUdQE3um+AUL4y6IgmPSNHWe361LIFjDX3xEqEKRKtqvjhtoRPLblBGwb0Ni4kVO7QSzJ0dnbgJDhQsggNBiXwoWUsoWzClZ9ZWCYwJht4L6WM1hYm0TS5eNSTeVvmUDn+evQPbAAluFXR1AQ9yDhmlM4gmN+xMY3tx6D6yCnxGnr4xpw4MxixB0jpzKCoqIDQOU9mgzh4bWf4OamIcRTPCcAGvkCB+g4sxim5qmAFIuKDgCpuaEJfGXDx1CNaJbAUamHDYnugRp0nm9A2HTUkigWFRsAyu6obeLulWdx18r/IGYz9b0MSOyo0fuwtwHDyZCqllIQ2PYyxtRLTm6xSsKk78ckXE/Doxs+hqZBVUP2FkdfU1Xs61rmB6aE7BMCBYCIe54Hx3HA+cwUTYZ4KBS6JghEjozP55b046G1PYgnWU6GKQemJnFxxERnbyMs2v6mbIUmR4AA+OTD4TAefOgR1MxfAOF52aOUkkCB/LDznzhx/BhM08wJgh8AU639eVUehsc4dJ5V/mAwDYmjvY3oH6lCNJQq7P4mQcEAUPYp8w889Ai2tt6BeDwOPgM9E+McS5cuw+VLF3Hp0kXoOnXgUu3x5Pmb64bwpfUnYSdzjY+CpOUo8VbXMrievzMUtL+lBoD+KMpWzfxaxGMxpFIpFZTpQggBy7JQXV2DgYF+RZxKm4zPYNLCE63/wuK6ZDr7uQJXmvvLj4IVkEE5RDCfqJLxWVCVVOXvpnKND4G2umhIouNUae5vIgIEgEEKgXM9Z7B6dQu4RhPXaVaAlNA0HZcvX0qXv66yT5kdjIex69bjWLdkCCMxDm1C9n33J8fdX8R04Aby/yVWAHVNZiiEgx37MTIyjNoFdRCeap6mtQooiF0n/o3R0REYhqFEcCrjkwFtea4LfNCzCGHDUUsn2x9kI4gxClABPki0Puw8QsOUaVJP6xgA0zTGyROJEdvEvavyGx8CBShiShzrq8W7J5eq7w0leM5RR2ZQ5v+so3aPqfqjwAEghMORaWV9Iijr40aogPEhKHIM+DQWwbbmvkm3PyIf0gU+6rsOV+LkEicPQlEBIOUuBzLGZ2NTfuOTXf7xFNC6vA/3ru4bz3ZO2QtADwFd56ux47dfVdMkVbKTlEFRAfDFb4p3KxKZ7PsDTwPf2HoM8yIehmO5xicb9OnUCI3Z12oQCanarVyGH/zlC7gSt1ATtuGJyfUqcAAyhsh3gdMTwAxI/DTOlPFZWjuM+1rOXjPxmQz5Rl+O5JhfJfCLfetxsGcRrovG4aqzn8kRKABEngzQ9dc3KOPiqfnp9IJAq/JCXy/gpRBLRfH9u49gUW0ynf3ilxqt+6gp0H2hGr/Zvymd+cJ9S8EAKPK2jTU334IdX3wUnEYwUx89BAL5gNOnuvHqn/+AqGnj4bWnkbS5KuOJWWOQ0LJ6gfzw7fFTe7bj07iF2rANd4rSz6BgADLqu37DJuXX4/HYjHSEUtpYuXIF5tUvx8NNf8LaVUNADLBCE+ipRQ/EkpPHlYjWVAm8sL8Fe7uWo76qcOkXFQDyAGSIPM+dEfIZIU2lXFSZEsOJEH65ZxNsdTaT6zOoGuqqEth164mck6AMqPTpPbr7q/HTt7apcwGvCGcYrAI8D57rImRZcN2ZCgIHpw7Qi+PlI+vAOi0/1VnaQo3RUMJSfcET249jNJk7FcqAQvbU69uV6s8PWPpFVQD5//f2/wPza2sRiUSVH5jORqC6Pl3DkcMH0dvXi/pqDob4NdpCfQB9zv039ahTCzX0zBqL+aUv8coHK7H3xHLUB1D9iShYAbRX03bV338BL+1+HlY4DFnM8D0fVOsrERsbg67rWft01s7CAMflyu3d1twHaj/ohOhq6QOWAfQNWvjZW1sRtVJFlX5RFZAJAv1LM4GZwsRJUDZoA0s4Gm5qHMSK+hHYdCaQ9QNScoQMgZ+80Yqzg9VKJwrt+flQsALG11l6GKpp2hRHzwGhzGRWH5AHHAK2F8LGpgFELIGR+NXWWJV+ROCvR5vx6tEWNT8ohTwhcAAmBmJaCHB8RcJGbu+eVef8j0qvfVp9VPoXrlhof+MOWIZT0oFIUUtAff4sjsVJ+NRkKJLEmoWX1OkPmSGCKn1d4Ok3WnHuyjzURUor/aICMOtjcUjEHH8svmRBHLbjV0Om9F/rTJd+pPTSLyIAsz8WJzOU8jRsv7FXjb8TKa4GJqYGXIkZePbt22DqdLw9rYUYTANmeyxO8AcaHjYuGaBHHlVAPMERrRJ4+rXNONFfh/oSVX8iAojg7I7Faf1T9q+PxtDS+ClS9KBqWvXf6VqE3QfWK20oVfVLCEBahMsggvnG4rT+6WmwTav70VhtYyzJYeoSQ3EDT75+Z44ZmgkEqIDZG4v7u41f7jTzo86bhK86XfrH++uL6vSCoGAAZnMsTqBOjsbdG5ouqidCaiIe9nc3YncHlf70trx8KBiADMo9FifQAFPZ34ZBrFk4iBQdP3COZ97cpozQ9GZQ+RE4AISyjsVVAARsN4T1TQOIhjzVAT67bwM6Ti8ONN8rBUUFoFxj8Qwy2/qmJf1gFnDo43o89+6tqI0klS6UA+V51xKg7K+nqUyTAUomGJ7ccydsV1PzwBnwPHnBpZS00uYc5PVtR8OyumE0N8bx3Nsb1WhbjbgCDDdLAXHnjLMuxmklkOeaO6jDEVfH51f3oPdyGL+i0g+Xq/SlIM7EnTMh36cLRuqOzRyC7K+pe7hrxXn8eM/t6tngspW+ZJI4E3cuOP+dFC5dipozPaD1n3B0rGm8jPdPNeFvH61KC185Nj41W6BnhT3izs8dWHRQSO8w56Z/O2wuQJfbmFQPRb/0wc3+U1/lIi/hEVfiTNzVbTHOZRs42ZCZaDCLh3pWQBPoHZqnxuD0dGj51qOk7o4pzsQdO3dqdHfGc5MvaWZEl5BO8RSmDyJM932o7y9XGogbcSSuxJm4++fdbW2s4bVTYSsS+TvXjYq/OVYKFHndMoTrHE7G4/cMfPnGBNrblfBJtAMDH/0+JvWxB4TnHNL1sKH0YK40YSaR5kGciBtxJK7Embinlb9d0HVSulFpeLH7hJd6kRumxnXDv0SlAjG3PqE40H0YX9CJA3EhTsRN3Rqla8LpO9L/vzydJ7L/U9fn/wv0YS3OpXEKdQAAAABJRU5ErkJggg=="


def _dpi_nitido():
    """En Windows con pantallas escaladas (125 %, 150 %) la ventana se ve borrosa si no se avisa esto."""
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


class Ventana:
    COLUMNAS = [("item", "#", 46), ("nivel", "Nivel", 62), ("funcion", "Función", 116), ("es", "E/S", 48),
                ("tag", "Tag", 330),
                ("offset", "Offset", 74), ("scada", "SCADA", 112), ("original", "Señal en tablero (original)", 360)]
    TITULOS_FUNCIONAL = {"tag": "Nombre RTAC", "scada": "Módulo · canal", "original": "Señal en el funcional"}

    # colores (los mismos azules que el Excel)
    AZUL_OSC, AZUL, AZUL_CLARO, FONDO, BLANCO = "#1F3864", "#2F5597", "#DCE6F4", "#F2F4F8", "#FFFFFF"
    BORDE, TEXTO, GRIS, AMBAR, VERDE = "#D5DBE5", "#1E2530", "#6B7280", "#C98A00", "#2E7D32"

    def __init__(self, tk, ttk, filedialog, messagebox):
        self.tk, self.ttk, self.filedialog, self.messagebox = tk, ttk, filedialog, messagebox
        _dpi_nitido()
        self.raiz = tk.Tk()
        try:
            self.esc = max(1.0, float(self.raiz.winfo_fpixels("1i")) / 96)
        except Exception:
            self.esc = 1.0
        self.raiz.title("Listado de señales")
        try:
            ancho = min(self.px(1340), self.raiz.winfo_screenwidth() - 40)
            alto = min(self.px(800), self.raiz.winfo_screenheight() - 80)
        except Exception:
            ancho, alto = self.px(1340), self.px(800)
        self.raiz.geometry(f"{ancho}x{alto}")
        self.raiz.minsize(self.px(1000), self.px(580))
        self.tablero, self.filas, self.salida = None, None, []
        self.trabajando, self.resultado, self.mensaje = False, None, ""
        self.modo, self.pdfs, self.lecturas, self.estacion = "TABLERO", [], None, "ET"
        self.ultimo_excel, self._buscar_id = None, None
        self.filas_tablero, self.cambios = [], cambios_vacios()
        self.senal_de_item, self.campo_de_item = {}, {}

        try:
            info_reglas = preparar_reglas()
        except Exception as e:
            info_reglas = "reglas internas"
            self.messagebox.showwarning("Reglas", f"No pude leer reglas.xlsx, uso las reglas de fábrica.\n\n{e}")

        self._fuente()
        self._icono()
        self._estilos()
        self.var_offset = tk.StringVar(value=str(OFFSET_INICIAL))
        self.var_campo = tk.StringVar(value="Todos")
        self.var_solo_rev = tk.BooleanVar(value=False)
        self.var_buscar = tk.StringVar(value="")
        self.var_estado = tk.StringVar(value="Listo para empezar")
        self.var_cuenta = tk.StringVar(value="")

        self._armar_encabezado()
        self._armar_archivo()
        self._armar_resumen()
        self._armar_pie(info_reglas)              # el pie va antes que la tabla para que la tabla no lo tape
        self._armar_tabla()
        self._vacio(True)
        self.raiz.bind("<Control-o>", lambda _: self.elegir())
        self.raiz.bind("<Control-f>", lambda _: self.e_buscar.focus_set())

    # ----- aspecto -----
    def px(self, n):
        return int(round(n * self.esc))

    def _fuente(self):
        self.F = "Segoe UI"
        try:
            familias = {str(x).lower() for x in self.raiz.tk.call("font", "families")}
            if self.F.lower() not in familias:
                self.F = next((f for f in ("Segoe UI", "Helvetica Neue", "DejaVu Sans", "Arial", "Liberation Sans")
                               if f.lower() in familias), "TkDefaultFont")
        except Exception:
            pass
        try:
            for nombre in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
                self.raiz.tk.call("font", "configure", nombre, "-family", self.F, "-size", 10)
        except Exception:
            pass

    def f(self, tam=10, *estilo):
        return (self.F, tam) + estilo

    def _icono(self):
        self.img_icono = self.img_icono_chico = None
        try:
            self.img_icono = self.tk.PhotoImage(data=ICONO_64)
            self.img_icono_chico = self.tk.PhotoImage(data=ICONO_32)
            self.raiz.iconphoto(True, self.img_icono, self.img_icono_chico)
        except Exception:
            pass

    def _estilos(self):
        ttk, c = self.ttk, self
        self.raiz.configure(bg=c.FONDO)
        s = self.estilo = ttk.Style(self.raiz)
        try:
            s.theme_use("clam")
        except Exception:
            pass
        s.configure(".", background=c.FONDO, foreground=c.TEXTO, font=self.f(10), bordercolor=c.BORDE,
                    lightcolor=c.BORDE, darkcolor=c.BORDE, troughcolor="#E6EAF0", focuscolor=c.AZUL)
        s.configure("TFrame", background=c.FONDO)
        s.configure("Card.TFrame", background=c.BLANCO)
        s.configure("TLabel", background=c.FONDO)
        s.configure("Card.TLabel", background=c.BLANCO)
        s.configure("Fuerte.Card.TLabel", background=c.BLANCO, font=self.f(11, "bold"))
        s.configure("Gris.Card.TLabel", background=c.BLANCO, foreground=c.GRIS, font=self.f(9))
        s.configure("TCheckbutton", background=c.BLANCO, indicatorbackground=c.BLANCO, indicatorforeground=c.AZUL)
        s.map("TCheckbutton", background=[("active", c.BLANCO)], indicatorbackground=[("pressed", c.AZUL_CLARO)])
        # botones
        s.configure("TButton", padding=(self.px(12), self.px(5)), background="#EEF1F6", relief="flat",
                    bordercolor=c.BORDE, lightcolor="#EEF1F6", darkcolor="#EEF1F6")
        s.map("TButton", background=[("disabled", "#F3F4F6"), ("pressed", "#D9E0EB"), ("active", "#E2E8F1")],
              foreground=[("disabled", "#A3AAB5")], lightcolor=[("active", "#E2E8F1")], darkcolor=[("active", "#E2E8F1")])
        s.configure("Chico.TButton", padding=(self.px(9), self.px(4)))
        s.configure("Accent.TButton", background=c.AZUL, foreground="white", bordercolor=c.AZUL,
                    lightcolor=c.AZUL, darkcolor=c.AZUL, font=self.f(10, "bold"), padding=(self.px(16), self.px(6)))
        s.map("Accent.TButton", background=[("disabled", "#AEBBD2"), ("pressed", "#1F3F78"), ("active", "#264B8C")],
              foreground=[("disabled", "#EEF2F8")], bordercolor=[("disabled", "#AEBBD2")],
              lightcolor=[("disabled", "#AEBBD2"), ("active", "#264B8C")],
              darkcolor=[("disabled", "#AEBBD2"), ("active", "#264B8C")])
        # campos de texto
        for w in ("TEntry", "TCombobox"):
            s.configure(w, fieldbackground=c.BLANCO, padding=self.px(4), bordercolor=c.BORDE, lightcolor=c.BLANCO,
                        arrowcolor=c.AZUL_OSC, background="#EEF1F6")
            s.map(w, bordercolor=[("focus", c.AZUL)], lightcolor=[("focus", c.AZUL)])
        s.map("TCombobox", fieldbackground=[("readonly", c.BLANCO)], selectbackground=[("readonly", c.BLANCO)],
              selectforeground=[("readonly", c.TEXTO)])
        self.raiz.option_add("*TCombobox*Listbox.font", self.f(10))
        self.raiz.option_add("*TCombobox*Listbox.selectBackground", c.AZUL)
        # tabla
        s.configure("Treeview", background=c.BLANCO, fieldbackground=c.BLANCO, rowheight=self.px(25),
                    bordercolor=c.BLANCO, lightcolor=c.BLANCO, darkcolor=c.BLANCO, font=self.f(10))
        s.map("Treeview", background=[("selected", c.AZUL)], foreground=[("selected", "white")])
        s.configure("Treeview.Heading", background="#E9EDF4", foreground=c.AZUL_OSC, font=self.f(9, "bold"),
                    relief="flat", padding=(self.px(6), self.px(6)), bordercolor=c.BORDE, lightcolor="#E9EDF4",
                    darkcolor=c.BORDE)
        s.map("Treeview.Heading", background=[("active", "#DDE4EF")])
        s.configure("Horizontal.TProgressbar", background=c.AZUL, troughcolor="#E3E8F0", bordercolor="#E3E8F0",
                    lightcolor=c.AZUL, darkcolor=c.AZUL, thickness=self.px(8))
        s.configure("TScrollbar", background="#E3E8F0", troughcolor=c.BLANCO, bordercolor=c.BLANCO,
                    arrowcolor=c.GRIS, lightcolor="#E3E8F0", darkcolor="#E3E8F0")
        s.map("TScrollbar", background=[("active", "#C9D2DF")])

    def _tarjeta(self, padre, **kw):
        return self.tk.Frame(padre, bg=self.BLANCO, highlightthickness=1, highlightbackground=self.BORDE,
                             highlightcolor=self.BORDE, **kw)

    # ----- partes de la ventana -----
    def _armar_encabezado(self):
        tk, c = self.tk, self
        cab = tk.Frame(self.raiz, bg=c.AZUL_OSC)
        cab.pack(fill="x")
        if self.img_icono:
            tk.Label(cab, image=self.img_icono, bg=c.AZUL_OSC).pack(side="left", padx=(self.px(18), self.px(12)),
                                                                     pady=self.px(10))
        txt = tk.Frame(cab, bg=c.AZUL_OSC)
        txt.pack(side="left", pady=self.px(10), padx=(0 if self.img_icono else self.px(18), 0))
        tk.Label(txt, text="Listado de señales", font=self.f(16, "bold"), fg="white", bg=c.AZUL_OSC).pack(anchor="w")
        tk.Label(txt, text="Esquemas funcionales o tablero de interconexión  →  Excel para el RTAC o normalizado",
                 font=self.f(9), fg="#B9C7E0", bg=c.AZUL_OSC).pack(anchor="w")
        self.lbl_modo = tk.Label(cab, text="", font=self.f(9, "bold"), bg=c.AZUL_OSC, padx=self.px(10), pady=self.px(3))
        self.lbl_modo.pack(side="right", padx=(self.px(10), self.px(20)))
        self.var_estacion = tk.StringVar(value="")
        tk.Label(cab, textvariable=self.var_estacion, font=self.f(14, "bold"), fg="white",
                 bg=c.AZUL_OSC).pack(side="right")

    def _poner_modo(self):
        colores = {"RTAC": ("MODO RTAC", "#F4B400"), "NORMALIZADO": ("NORMALIZADO", "#9DC3E6"),
                   "TABLERO": ("TABLERO", "#A9D18E")}
        texto, fondo = colores.get(self.modo, ("", self.AZUL_OSC))
        self.lbl_modo.configure(text=texto, bg=fondo, fg=self.AZUL_OSC)
        self.var_estacion.set(self.estacion.replace("_", " ") if self.modo != "TABLERO" else "")
        funcional = self.modo != "TABLERO"
        self.tabla.heading("#0", text="Campo")
        for clave, titulo, _ in self.COLUMNAS:
            self.tabla.heading(clave, text=self.TITULOS_FUNCIONAL.get(clave, titulo) if funcional and (
                self.modo == "RTAC" or clave == "original") else titulo)
        if self.modo == "RTAC":
            self.f_edicion.pack_forget()
            self.f_rtac.pack(side="right")
        else:
            self.f_rtac.pack_forget()
            self.f_edicion.pack(side="right")

    def _armar_archivo(self):
        tk, ttk = self.tk, self.ttk
        t = self._tarjeta(self.raiz)
        t.pack(fill="x", padx=self.px(18), pady=(self.px(16), self.px(8)))
        fila = ttk.Frame(t, style="Card.TFrame", padding=(self.px(16), self.px(12)))
        fila.pack(fill="x")
        self.btn_elegir = ttk.Button(fila, text="Elegir archivos…", style="Accent.TButton", command=self.elegir)
        self.btn_elegir.pack(side="left")
        info = ttk.Frame(fila, style="Card.TFrame")
        info.pack(side="left", fill="x", expand=True, padx=self.px(16))
        self.var_archivo = tk.StringVar(value="Todavía no elegiste archivos")
        ttk.Label(info, textvariable=self.var_archivo, style="Fuerte.Card.TLabel").pack(anchor="w")
        self.var_archivo_det = tk.StringVar(value="Funcionales: elegí todos los PDF juntos   ·   Tablero de "
                                                   "interconexión: un Excel o un PDF   ·   Ctrl+O")
        ttk.Label(info, textvariable=self.var_archivo_det, style="Gris.Card.TLabel").pack(anchor="w")
        off = ttk.Frame(fila, style="Card.TFrame")
        off.pack(side="right")
        ttk.Label(off, text="Offset inicial", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        e = ttk.Entry(off, textvariable=self.var_offset, width=6, justify="center")
        e.grid(row=0, column=1, padx=self.px(8))
        e.bind("<Return>", lambda _: self.regenerar())
        ttk.Button(off, text="Aplicar", command=self.regenerar).grid(row=0, column=2)
        ttk.Label(off, text=f"campo nuevo: último + {SALTO_CAMPO}", style="Gris.Card.TLabel").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(self.px(3), 0))

    def _armar_resumen(self):
        tk, ttk, c = self.tk, self.ttk, self
        fr = ttk.Frame(self.raiz)
        fr.pack(fill="x", padx=self.px(18), pady=self.px(4))
        self.var_resumen, self.lbl_resumen, self.franja_resumen, self.sub_resumen = {}, {}, {}, {}
        for i, (clave, titulo) in enumerate((("senales", "SEÑALES"), ("campos", "CAMPOS"),
                                             ("revisar", "PARA REVISAR"), ("offsets", "OFFSETS"))):
            t = self._tarjeta(fr)
            t.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else self.px(12), 0))
            fr.columnconfigure(i, weight=1, uniform="resumen")
            franja = tk.Frame(t, bg=c.AZUL if clave != "revisar" else c.BORDE, width=self.px(5))
            franja.pack(side="left", fill="y")
            cuerpo = tk.Frame(t, bg=c.BLANCO)
            cuerpo.pack(side="left", fill="both", expand=True, padx=self.px(14), pady=self.px(8))
            tk.Label(cuerpo, text=titulo, font=self.f(8, "bold"), fg=c.GRIS, bg=c.BLANCO).pack(anchor="w")
            self.var_resumen[clave] = tk.StringVar(value="—")
            lbl = tk.Label(cuerpo, textvariable=self.var_resumen[clave], font=self.f(17, "bold"), fg=c.TEXTO,
                           bg=c.BLANCO)
            lbl.pack(anchor="w")
            sub = tk.Label(cuerpo, text="", font=self.f(8), fg=c.GRIS, bg=c.BLANCO)
            sub.pack(anchor="w")
            self.lbl_resumen[clave], self.franja_resumen[clave], self.sub_resumen[clave] = lbl, franja, sub

    def _pintar_resumen(self, sub=None):
        """Colores de la tarjeta 'Para revisar' (ámbar si hay algo, verde si no) y los subtítulos."""
        n = str(self.var_resumen["revisar"].get())
        if n.isdigit() and int(n) > 0:
            color, texto = self.AMBAR, "filas en amarillo"
        elif n == "0":
            color, texto = self.VERDE, "todo coherente"
        else:
            color, texto = self.BORDE, ""
        self.franja_resumen["revisar"].configure(bg=color)
        self.lbl_resumen["revisar"].configure(fg=color if color != self.BORDE else self.TEXTO)
        self.sub_resumen["revisar"].configure(text=texto)
        for clave, texto in (sub or {}).items():
            self.sub_resumen[clave].configure(text=texto)

    def _armar_tabla(self):
        tk, ttk, c = self.tk, self.ttk, self
        t = self._tarjeta(self.raiz)
        t.pack(fill="both", expand=True, padx=self.px(18), pady=(self.px(8), self.px(14)))
        barra = ttk.Frame(t, style="Card.TFrame", padding=(self.px(14), self.px(10), self.px(14), self.px(10)))
        barra.pack(fill="x")
        ttk.Label(barra, text="Campo", style="Card.TLabel").pack(side="left")
        self.combo = ttk.Combobox(barra, textvariable=self.var_campo, state="readonly", width=30, values=["Todos"])
        self.combo.pack(side="left", padx=(self.px(6), self.px(16)))
        self.combo.bind("<<ComboboxSelected>>", lambda _: self.mostrar())
        ttk.Label(barra, text="Buscar", style="Card.TLabel").pack(side="left")
        self.e_buscar = ttk.Entry(barra, textvariable=self.var_buscar, width=18)
        self.e_buscar.pack(side="left", padx=(self.px(6), self.px(16)))
        self.e_buscar.bind("<KeyRelease>", lambda _: self._buscar_luego())
        self.e_buscar.bind("<Escape>", lambda _: (self.var_buscar.set(""), self.mostrar()))
        ttk.Checkbutton(barra, text="Solo para revisar", variable=self.var_solo_rev,
                        command=self.mostrar).pack(side="left")
        # a la derecha: edición a mano (tablero / normalizado) o el aviso de CAMPOS_RTAC (RTAC)
        self.f_edicion = ttk.Frame(barra, style="Card.TFrame")
        self.btn_quitar = ttk.Button(self.f_edicion, text="Quitar", command=self.quitar, state="disabled",
                                     style="Chico.TButton")
        self.btn_quitar.pack(side="right")
        self.btn_agregar = ttk.Button(self.f_edicion, text="+ Agregar", command=self.agregar, state="disabled",
                                      style="Chico.TButton")
        self.btn_agregar.pack(side="right", padx=self.px(6))
        self.btn_renombrar = ttk.Button(self.f_edicion, text="Renombrar campo", command=self.renombrar,
                                        state="disabled", style="Chico.TButton")
        self.btn_renombrar.pack(side="right")
        self.btn_descartar = ttk.Button(self.f_edicion, text="Descartar", command=self.descartar,
                                        state="disabled", style="Chico.TButton")
        self.btn_descartar.pack(side="right", padx=self.px(6))
        self.f_edicion.pack(side="right")
        self.f_rtac = ttk.Frame(barra, style="Card.TFrame")
        self.btn_bien = ttk.Button(self.f_rtac, text="✓ Está bien", command=self.marcar_bien, style="Chico.TButton")
        self.btn_bien.pack(side="left")
        ttk.Button(self.f_rtac, text="Editar nombre", command=self.editar_nombre, style="Chico.TButton").pack(
            side="left", padx=self.px(6))
        ttk.Button(self.f_rtac, text="Nombres de campo", command=self.abrir_campos, style="Chico.TButton").pack(
            side="left")
        tk.Frame(t, bg=c.BORDE, height=1).pack(fill="x")

        # pie de la tarjeta: referencias de colores y cuántas se ven
        ref = tk.Frame(t, bg=c.BLANCO)
        ref.pack(side="bottom", fill="x")
        tk.Frame(ref, bg=c.BORDE, height=1).pack(fill="x", side="top")
        dentro = tk.Frame(ref, bg=c.BLANCO)
        dentro.pack(fill="x", padx=self.px(14), pady=self.px(5))
        for color, texto in (("#FFF2CC", "Para revisar"), ("#E2EFDA", "Hecha / revisada a mano"), (c.AZUL_OSC, "Campo")):
            tk.Label(dentro, text="  ", bg=color, highlightthickness=1, highlightbackground=c.BORDE).pack(
                side="left", padx=(0, self.px(5)))
            tk.Label(dentro, text=texto, font=self.f(8), fg=c.GRIS, bg=c.BLANCO).pack(side="left",
                                                                                     padx=(0, self.px(16)))
        tk.Label(dentro, textvariable=self.var_cuenta, font=self.f(8), fg=c.GRIS, bg=c.BLANCO).pack(side="right")
        self.var_detalle = tk.StringVar(value="")
        self.lbl_detalle = tk.Label(dentro, textvariable=self.var_detalle, font=self.f(9, "bold"), fg="#8A5A00",
                                    bg=c.BLANCO, anchor="w")
        self.lbl_detalle.pack(side="left", fill="x", expand=True, padx=(self.px(8), self.px(8)))

        f5 = tk.Frame(t, bg=c.BLANCO)
        f5.pack(fill="both", expand=True)
        self.tabla = ttk.Treeview(f5, columns=[x[0] for x in self.COLUMNAS], show="tree headings")
        self.tabla.heading("#0", text="Campo")
        self.tabla.column("#0", width=self.px(250), stretch=False)
        for clave, titulo, ancho in self.COLUMNAS:
            self.tabla.heading(clave, text=titulo)
            self.tabla.column(clave, width=self.px(ancho), anchor="center" if clave in (
                "item", "nivel", "es", "offset", "scada") else "w", stretch=clave in ("tag", "original"))
        self.tabla.tag_configure("par", background="#F7F9FC")
        self.tabla.tag_configure("revisar", background="#FFF2CC")
        self.tabla.tag_configure("manual", background="#E2EFDA")
        self.tabla.tag_configure("campo", background=c.AZUL_OSC, foreground="white", font=self.f(10, "bold"))
        self.tabla.bind("<Double-1>", lambda _: self.agregar() if self.modo != "RTAC" else self.editar_nombre())
        self.tabla.bind("<<TreeviewSelect>>", lambda _: self._mostrar_detalle())
        sy = ttk.Scrollbar(f5, orient="vertical", command=self.tabla.yview)
        sx = ttk.Scrollbar(f5, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tabla.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        f5.rowconfigure(0, weight=1)
        f5.columnconfigure(0, weight=1)
        self._armar_vacio(f5)

    def _armar_vacio(self, padre):
        """Lo que se ve en la tabla antes de elegir archivos: los 3 pasos."""
        tk, ttk, c = self.tk, self.ttk, self
        v = self.f_vacio = tk.Frame(padre, bg=c.BLANCO)
        tk.Label(v, text="Empezá eligiendo los archivos", font=self.f(15, "bold"), fg=c.AZUL_OSC,
                 bg=c.BLANCO).pack(anchor="w", pady=(0, self.px(12)))
        for n, titulo, texto in (
                ("1", "Elegí los PDF", "Los esquemas funcionales, todos juntos (o un tablero de interconexión)."),
                ("2", "Elegí el modo", "RTAC (Campo_kV_Señal, offsets, DNP, .txt) o Normalizado (reglas.xlsx)."),
                ("3", "Revisá y listo", "El Excel y los .txt quedan al lado de los PDF. Empezá por la hoja REVISAR.")):
            fila = tk.Frame(v, bg=c.BLANCO)
            fila.pack(anchor="w", pady=self.px(4))
            tk.Label(fila, text=n, font=self.f(10, "bold"), fg="white", bg=c.AZUL, width=2).pack(
                side="left", padx=(0, self.px(10)), ipady=self.px(2))
            tk.Label(fila, text=titulo, font=self.f(10, "bold"), fg=c.TEXTO, bg=c.BLANCO).pack(side="left")
            tk.Label(fila, text="  " + texto, font=self.f(10), fg=c.GRIS, bg=c.BLANCO).pack(side="left")
        ttk.Button(v, text="Elegir archivos…", style="Accent.TButton", command=self.elegir).pack(
            anchor="w", pady=(self.px(16), 0))
        le = self.f_leyendo = tk.Frame(padre, bg=c.BLANCO)
        tk.Label(le, text="Leyendo…", font=self.f(15, "bold"), fg=c.AZUL_OSC, bg=c.BLANCO).pack()
        tk.Label(le, textvariable=self.var_estado, font=self.f(10), fg=c.GRIS, bg=c.BLANCO).pack(pady=self.px(6))
        tk.Label(le, text="Podés minimizar la ventana; avisa cuando termina.", font=self.f(9), fg=c.GRIS,
                 bg=c.BLANCO).pack()

    def _vacio(self, mostrar, leyendo=False):
        """Pantalla de bienvenida (sin datos) o de 'Leyendo…' encima de la tabla."""
        for fr, si in ((self.f_vacio, mostrar and not leyendo), (self.f_leyendo, leyendo)):
            if si:
                fr.place(relx=0.5, rely=0.42, anchor="center")
                fr.lift()
            else:
                fr.place_forget()

    def _armar_pie(self, info_reglas):
        tk, ttk, c = self.tk, self.ttk, self
        pie = tk.Frame(self.raiz, bg=c.BLANCO)
        pie.pack(side="bottom", fill="x")
        tk.Frame(pie, bg=c.BORDE, height=1).pack(fill="x", side="top")
        d = ttk.Frame(pie, style="Card.TFrame", padding=(self.px(18), self.px(10)))
        d.pack(fill="x")
        self.btn_guardar = ttk.Button(d, text="Guardar listado", style="Accent.TButton", command=self.guardar,
                                      state="disabled")
        self.btn_guardar.pack(side="right")
        self.btn_excel = ttk.Button(d, text="Abrir Excel", command=self.abrir_excel, state="disabled")
        self.btn_excel.pack(side="right", padx=self.px(8))
        self.btn_carpeta = ttk.Button(d, text="Abrir carpeta", command=self.abrir_carpeta, state="disabled")
        self.btn_carpeta.pack(side="right")
        izq = ttk.Frame(d, style="Card.TFrame")
        izq.pack(side="left", fill="x", expand=True)
        arriba = ttk.Frame(izq, style="Card.TFrame")
        arriba.pack(fill="x", anchor="w")
        self.punto = tk.Label(arriba, text="●", font=self.f(10), fg=c.VERDE, bg=c.BLANCO)
        self.punto.pack(side="left", padx=(0, self.px(6)))
        ttk.Label(arriba, textvariable=self.var_estado, style="Card.TLabel").pack(side="left")
        self.barra = ttk.Progressbar(izq, mode="determinate", maximum=100, length=self.px(420))
        ttk.Label(izq, text=f"Reglas: {info_reglas}", style="Gris.Card.TLabel").pack(anchor="w", side="bottom")

    def _ocupado(self, si):
        """Muestra u oculta la barra de avance y pone el puntito ámbar mientras trabaja."""
        if si:
            self.barra.configure(mode="indeterminate", value=0)
            self.barra.pack(anchor="w", pady=(self.px(6), self.px(2)))
            self.barra.start(12)
            self.punto.configure(fg=self.AMBAR)
        else:
            self.barra.stop()
            self.barra.pack_forget()
            self.punto.configure(fg=self.VERDE)

    def _avance(self, msg):
        """'EF-1008.pdf: hoja 12 de 40 (30%) — falta ~1 min' -> barra con el avance de todos los PDF."""
        m = re.search(r"\((\d+)%\)", msg or "")
        if not m:
            return
        pdfs = self.pdfs or [self.tablero or ""]
        i = next((k for k, p in enumerate(pdfs) if msg.startswith(os.path.basename(p))), 0)
        total = (i + int(m.group(1)) / 100) / max(1, len(pdfs)) * 100
        if str(self.barra.cget("mode")) != "determinate":
            self.barra.stop()
            self.barra.configure(mode="determinate")
        self.barra.configure(value=total)

    def _mostrar_detalle(self):
        """Al elegir una fila amarilla, abajo de la tabla se ve por qué hay que revisarla."""
        _, s = self._seleccion()
        obs = (s or {}).get("obs") or ""
        import funcionales
        marca = "⚠" if funcionales.amarilla(obs) else "ⓘ"
        self.var_detalle.set(self._corto(f"{marca}  {obs}", 140) if obs else "")

    def _buscar_luego(self):
        if self._buscar_id:
            self.raiz.after_cancel(self._buscar_id)
        self._buscar_id = self.raiz.after(250, self.mostrar)

    def _centrar(self, d):
        try:
            d.update_idletasks()
            x = self.raiz.winfo_rootx() + (self.raiz.winfo_width() - d.winfo_width()) // 2
            y = self.raiz.winfo_rooty() + (self.raiz.winfo_height() - d.winfo_height()) // 3
            d.geometry(f"+{max(0, x)}+{max(0, y)}")
        except Exception:
            pass

    @staticmethod
    def _corto(texto, n=150):
        return texto if len(texto) <= n else texto[:n - 1] + "…"

    # ----- acciones -----
    def elegir(self):
        rutas = self.filedialog.askopenfilenames(
            title="Elegí el tablero, o todos los PDF de los esquemas funcionales",
            filetypes=[("Tablero o funcionales (Excel o PDF)", "*.xlsx *.xlsm *.pdf"), ("PDF", "*.pdf"),
                       ("Excel", "*.xlsx *.xlsm")])
        rutas = list(rutas or [])
        if not rutas or self.trabajando:
            return
        pdfs = [r for r in rutas if r.lower().endswith(".pdf")]
        funcional = False
        if pdfs and len(pdfs) == len(rutas):
            import funcionales
            self.var_estado.set("Revisando los PDF...")
            self.raiz.update_idletasks()
            funcional = any(funcionales.es_funcional(p) for p in pdfs)
        if not funcional and len(rutas) > 1:
            self.messagebox.showerror("Listado de señales", "Elegí un solo tablero de interconexión, o los PDF de los "
                                      "esquemas funcionales (esos sí, todos juntos).")
            return
        if funcional:
            import funcionales
            antes = self.estacion
            self.estacion = funcionales.nombre_estacion(pdfs)
            modo = self._preguntar_modo(len(pdfs))
            if not modo:
                self.estacion = antes
                self.var_estado.set("Listo para empezar")
                return
            self.modo, self.pdfs = modo, pdfs
            self.var_archivo.set(f"{len(pdfs)} esquema{'s' if len(pdfs) != 1 else ''} funcional"
                                 f"{'es' if len(pdfs) != 1 else ''}  ·  {self.estacion.replace('_', ' ')}")
            self.var_archivo_det.set(self._corto("   ·   ".join(os.path.basename(p) for p in pdfs)))
        else:
            self.modo, self.pdfs = "TABLERO", []
            self.var_archivo.set("Tablero de interconexión")
            self.var_archivo_det.set(self._corto(rutas[0]))
        self.tablero = rutas[0]
        self.ultimo_excel = None
        self._poner_modo()
        self.trabajando, self.resultado = True, None
        self.btn_elegir.configure(state="disabled")
        self.btn_guardar.configure(state="disabled")
        self.btn_excel.configure(state="disabled")
        self.var_estado.set("Leyendo los funcionales..." if funcional else "Leyendo el tablero...")
        self._ocupado(True)
        self.salida = []
        self.tabla.delete(*self.tabla.get_children())
        self._vacio(False, leyendo=True)
        import threading
        threading.Thread(target=self._leer_en_segundo_plano, daemon=True).start()
        self.raiz.after(200, self._esperar)

    def _preguntar_modo(self, n_pdfs):
        """Ventanita: ¿listado normalizado o RTAC? Devuelve 'RTAC', 'NORMALIZADO' o None."""
        tk, ttk, c = self.tk, self.ttk, self
        d = tk.Toplevel(self.raiz)
        d.title("¿Qué listado armo?")
        d.transient(self.raiz)
        d.resizable(False, False)
        d.configure(bg=c.FONDO)
        elegido = {"modo": None}

        cab = tk.Frame(d, bg=c.AZUL_OSC)
        cab.pack(fill="x")
        tk.Label(cab, text="¿Qué listado armo?", font=self.f(14, "bold"), fg="white", bg=c.AZUL_OSC).pack(
            anchor="w", padx=self.px(22), pady=(self.px(14), 0))
        est = self.estacion.replace("_", " ") if self.estacion and self.estacion != "ET" else "estación sin nombre"
        tk.Label(cab, text=f"{est}  ·  {n_pdfs} esquema{'s' if n_pdfs != 1 else ''} funcional"
                           f"{'es' if n_pdfs != 1 else ''}", font=self.f(10), fg="#B9C7E0", bg=c.AZUL_OSC).pack(
            anchor="w", padx=self.px(22), pady=(0, self.px(14)))

        def elegir(m):
            elegido["modo"] = m
            d.destroy()

        cuerpo = tk.Frame(d, bg=c.FONDO)
        cuerpo.pack(fill="both", padx=self.px(14), pady=(self.px(16), self.px(4)))
        opciones = (
            ("RTAC", "RTAC", "Para cargar el RTAC: nombres, offsets y DNP",
             ["Nombres Campo_kV_Señal por módulo y canal", "Offsets DI / DO y pestaña DNP (un BO por equipo)",
              "Hojas para pegar en el RTAC y .txt de mapeo", "Hoja REVISAR y CAMPOS_RTAC editable"]),
            ("NORMALIZADO", "Normalizado", "El listado de siempre, con las señales del funcional",
             ["Tags normalizados según reglas.xlsx", "Código SCADA y offsets",
              "Se puede agregar, quitar y renombrar a mano", "Un solo Excel"]))
        for i, (modo, titulo, sub, items) in enumerate(opciones):
            card = tk.Frame(cuerpo, bg=c.BLANCO, highlightthickness=2, highlightbackground=c.BORDE,
                            highlightcolor=c.BORDE, cursor="hand2")
            card.grid(row=0, column=i, padx=self.px(8), sticky="nsew")
            cuerpo.columnconfigure(i, weight=1, uniform="modo")
            partes = [card]
            partes.append(tk.Label(card, text=titulo, font=self.f(15, "bold"), fg=c.AZUL_OSC, bg=c.BLANCO))
            partes[-1].pack(anchor="w", padx=self.px(18), pady=(self.px(14), 0))
            partes.append(tk.Label(card, text=sub, font=self.f(9), fg=c.GRIS, bg=c.BLANCO))
            partes[-1].pack(anchor="w", padx=self.px(18), pady=(0, self.px(10)))
            for it in items:
                fila = tk.Frame(card, bg=c.BLANCO)
                fila.pack(anchor="w", padx=self.px(18), pady=self.px(1))
                partes += [fila, tk.Label(fila, text="✓", font=self.f(10, "bold"), fg=c.VERDE, bg=c.BLANCO),
                           tk.Label(fila, text=it, font=self.f(10), fg=c.TEXTO, bg=c.BLANCO)]
                partes[-2].pack(side="left", padx=(0, self.px(8)))
                partes[-1].pack(side="left")
            ttk.Button(card, text=f"Armar {titulo}", style="Accent.TButton",
                       command=lambda m=modo: elegir(m)).pack(anchor="w", padx=self.px(18),
                                                              pady=(self.px(14), self.px(16)))

            def resaltar(_e, card=card, si=True):
                card.configure(highlightbackground=c.AZUL if si else c.BORDE, highlightcolor=c.AZUL if si else c.BORDE)
            for w in partes:
                w.bind("<Enter>", resaltar)
                w.bind("<Leave>", lambda e, card=card: resaltar(e, card, False))
                w.bind("<Button-1>", lambda _e, m=modo: elegir(m))

        abajo = tk.Frame(d, bg=c.FONDO)
        abajo.pack(fill="x", padx=self.px(22), pady=(self.px(10), self.px(16)))
        tk.Label(abajo, text="La primera lectura usa OCR y tarda unos minutos; si volvés a leer los mismos PDF es "
                             "casi instantánea.", font=self.f(9), fg=c.GRIS, bg=c.FONDO).pack(side="left")
        ttk.Button(abajo, text="Cancelar", command=d.destroy).pack(side="right")
        d.bind("<Escape>", lambda _: d.destroy())
        self._centrar(d)
        d.grab_set()
        self.raiz.wait_window(d)
        return elegido["modo"]

    def _leer_en_segundo_plano(self):
        carpeta = os.path.dirname(os.path.abspath(self.tablero))
        try:
            def progreso(texto):
                self.mensaje = texto
            if self.modo == "TABLERO":
                registrar(carpeta, f"--- Tablero: {os.path.basename(self.tablero)}")
                self.resultado = ("ok",) + leer_cualquier_tablero(self.tablero, progreso)
                registrar(carpeta, f"Tablero leído: {len(self.resultado[1])} señales")
            else:
                self.resultado = ("func",) + leer_funcionales_pdf(self.pdfs, progreso)
        except BaseException as e:                      # también SystemExit: que la ventana nunca quede esperando
            import traceback
            registrar(carpeta, "ERROR:\n" + traceback.format_exc())
            self.resultado = ("error", f"{e}\n\n(El detalle quedó en ListadoSenales_log.txt, al lado del archivo.)")

    def _esperar(self):
        import time
        if self.resultado is None:
            if not getattr(self, "_t_inicio", None):
                self._t_inicio = time.time()
            seg = int(time.time() - self._t_inicio)
            self.var_estado.set(f"{self.mensaje or 'Leyendo...'}    [{seg // 60}:{seg % 60:02d}]")
            self._avance(self.mensaje)
            self.raiz.after(200, self._esperar)
            return
        self._t_inicio = None
        self._ocupado(False)
        self.trabajando = False
        self._vacio(not self.salida)
        self.btn_elegir.configure(state="normal")
        if self.resultado[0] == "error":
            que = "el tablero" if self.modo == "TABLERO" else "los funcionales"
            self.var_estado.set(f"No se pudo leer {que}")
            self.punto.configure(fg="#C00000")
            self.messagebox.showerror("Listado de señales", f"No pude leer {que}.\n\n{self.resultado[1]}")
            return
        if self.resultado[0] == "func":
            _, self.lecturas, aviso = self.resultado
            if self.modo == "RTAC":
                self._generar_rtac(aviso=aviso)
                return
            self.filas_tablero = filas_de_funcionales(self.lecturas, self.pdfs)
        else:
            _, self.filas_tablero, aviso = self.resultado
        self.cambios = leer_cambios(self.tablero)
        self._aplicar(guardar=False)
        c = self.cambios
        if any(c.values()):
            aviso = (aviso + "\n\n" if aviso else "") + (
                f"Se volvieron a aplicar los cambios hechos a mano en este tablero: {len(c['agregadas'])} señales "
                f"agregadas, {len(c['quitadas'])} quitadas, {len(c['renombres'])} campos renombrados.\n"
                f"(Con \"Descartar\" se vuelve al tablero tal cual.)")
        if aviso:
            self.messagebox.showinfo("Listado de señales", aviso)

    def _aplicar(self, guardar=True):
        """Tablero leído + cambios a mano -> listado. Los cambios quedan guardados al lado del tablero."""
        self.filas = aplicar_cambios(self.filas_tablero, self.cambios)
        if guardar:
            try:
                guardar_cambios(self.tablero, self.cambios)
            except OSError:
                pass
        if not self.filas:
            self.salida = []
            self.mostrar()
            return
        self.regenerar()

    def descartar(self):
        if self.modo == "RTAC":
            self.messagebox.showinfo("Modo RTAC", "En modo RTAC los nombres de campo se corrigen en CAMPOS_RTAC.xlsx "
                                     "(columna 'NOMBRE A USAR') y después 'Volver a generar'.")
            return
        if not any(self.cambios.values()):
            self.messagebox.showinfo("Descartar cambios", "No hay cambios hechos a mano en este tablero.")
            return
        if self.messagebox.askyesno("Descartar cambios", "¿Volver al tablero tal cual, sin lo agregado, quitado "
                                    "ni renombrado a mano?"):
            self.cambios = cambios_vacios()
            self._aplicar()

    def renombrar(self):
        if self.modo == "RTAC":
            self.messagebox.showinfo("Modo RTAC", "En modo RTAC los nombres de campo se corrigen en CAMPOS_RTAC.xlsx "
                                     "(columna 'NOMBRE A USAR') y después 'Volver a generar'.")
            return
        campo, _ = self._seleccion()
        if not campo:
            self.messagebox.showinfo("Corregir nombre de campo", "Elegí en la tabla el campo (la fila azul) "
                                     "o una de sus señales.")
            return
        tk, ttk = self.tk, self.ttk
        d = tk.Toplevel(self.raiz)
        d.title("Corregir nombre de campo")
        d.transient(self.raiz)
        frm = ttk.Frame(d, padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, wraplength=460, justify="left",
                  text="Para cuando el PDF se leyó mal (ej. \"CBcC T2\"). Escribí el nombre como está en el tablero. "
                       "Si ponés el nombre de otro campo que ya existe, se juntan.").grid(row=0, column=0, sticky="w")
        v = tk.StringVar(value=campo)
        e = ttk.Entry(frm, textvariable=v, width=64)
        e.grid(row=1, column=0, sticky="we", pady=10)

        def aceptar(*_):
            nuevo = " ".join(v.get().split())
            if nuevo and nuevo != campo:
                # el nombre que se guarda es el del tablero leído (por si ya estaba renombrado)
                origen = [k for k, x in self.cambios["renombres"].items() if norm(x) == norm(campo)] or [campo]
                for k in origen:
                    self.cambios["renombres"][k] = nuevo
                for a in self.cambios["agregadas"]:
                    if norm(a["campo"]) == norm(campo):
                        a["campo"] = nuevo
                for q in self.cambios["quitadas"]:
                    if norm(q[0]) == norm(campo):
                        q[0] = nuevo
                self._aplicar()
            d.destroy()

        fb = ttk.Frame(frm)
        fb.grid(row=2, column=0, sticky="e")
        ttk.Button(fb, text="Aceptar", command=aceptar, style="Accent.TButton").pack(side="left", padx=8)
        ttk.Button(fb, text="Cancelar", command=d.destroy).pack(side="left")
        e.bind("<Return>", aceptar)
        self._centrar(d)
        e.focus_set()

    def _generar_rtac(self, aviso="", avisar=True):
        """Modo RTAC: arma y guarda el Excel y los .txt al lado de los PDF, y muestra el resultado en la tabla."""
        import funcionales
        try:
            off = int(self.var_offset.get())
        except ValueError:
            self.messagebox.showerror("Offset", "El offset inicial tiene que ser un número entero.")
            return
        try:
            res, archivos, corregidos = funcionales.generar_rtac(self.lecturas, self.pdfs, nombre=self.estacion,
                                                                 offset_di=off, offset_do=off)
        except PermissionError:
            self.messagebox.showerror("Listado RTAC", "No pude guardar: ¿el Excel está abierto? Cerralo y apretá "
                                      "Volver a generar.")
            return
        except Exception as e:
            import traceback
            registrar(os.path.dirname(os.path.abspath(self.pdfs[0])), "ERROR al generar RTAC:\n" + traceback.format_exc())
            self.messagebox.showerror("Listado RTAC", f"No pude armar el listado RTAC.\n\n{e}\n\n(El detalle quedó en "
                                      f"ListadoSenales_log.txt, al lado de los PDF.)")
            return
        self.salida = []
        for tipo in ("DI", "DO"):
            for f in res[tipo]:
                self.salida.append({"nivel": f"{f['kv']}kV", "campo": f["campo_txt"],
                                    "funcion": "ENTRADA" if tipo == "DI" else "COMANDO",
                                    "es": f"({tipo})", "tag": f["nombre"], "offset": f["offset"],
                                    "scada": f"{f['modulo']} {tipo}{f['canal']}", "original": f["senal"],
                                    "revisar": funcionales.amarilla(f["obs"]), "obs": f["obs"], "nivel_origen": "",
                                    "clave": funcionales.clave_fila(f), "manual": f.get("revisado"),
                                    "sen_tag": f["sen_tag"], "prefijo": f["prefijo"],
                                    "a_mano": bool(f.get("nombre_a_mano"))})
        campos = []
        for x in self.salida:
            if x["campo"] not in campos:
                campos.append(x["campo"])
        self.combo.configure(values=["Todos"] + campos)
        if self.var_campo.get() not in campos:
            self.var_campo.set("Todos")
        rev = sum(1 for x in self.salida if x["revisar"])
        self.var_resumen["senales"].set(f"{len(res['DI'])} DI + {len(res['DO'])} DO")
        self.var_resumen["campos"].set(str(len(campos)))
        self.var_resumen["revisar"].set(str(rev))
        self.var_resumen["offsets"].set(f"{len(res['BO'])} BO DNP")
        di = [f["offset"] for f in res["DI"] if isinstance(f["offset"], int)]
        self._pintar_resumen({"senales": f"en {len({f['modulo'] for t in ('DI', 'DO') for f in res[t]})} módulos",
                              "campos": "nombres en CAMPOS_RTAC.xlsx",
                              "offsets": f"DI {min(di)} – {max(di)}" if di else ""})
        for b in (self.btn_agregar, self.btn_quitar, self.btn_renombrar, self.btn_descartar):
            b.configure(state="disabled")
        self.btn_guardar.configure(state="normal", text="Volver a generar")
        self.btn_carpeta.configure(state="normal")
        a_mano = sum(1 for x in self.salida if x.get("manual"))
        extra = (f" — {rev} fila{'s' if rev != 1 else ''} en amarillo para revisar" if rev else " — nada en amarillo") + (
            f", {a_mano} revisadas a mano" if a_mano else "")
        if res.get("excel_abierto"):
            self.var_estado.set("⚠ El Excel está abierto: cerralo y tocá Volver a generar para que tome los cambios"
                                + extra)
            self.punto.configure(fg=self.AMBAR)
        else:
            self.ultimo_excel = archivos[0]
            self.btn_excel.configure(state="normal")
            self.var_estado.set(f"Modo RTAC: guardado en {os.path.basename(archivos[0])} y los .txt" + extra)
        self.mostrar()
        if avisar and res.get("excel_abierto"):
            self.messagebox.showwarning("Listado RTAC", "No pude guardar: el Excel está abierto. La tabla de la "
                                        "ventana está al día; cerrá el Excel y tocá Volver a generar.")
            return
        if avisar:
            msg = ["Listo. Quedaron al lado de los PDF:"] + [f"   • {os.path.basename(a)}" for a in archivos]
            if corregidos:
                msg.append(f"\nSe usaron {corregidos} nombres de campo corregidos en CAMPOS_RTAC.xlsx.")
            msg.append("\nPara cambiar nombres de campo: corregí la columna 'NOMBRE A USAR' de CAMPOS_RTAC.xlsx, "
                       "guardalo y apretá 'Volver a generar'.")
            if rev:
                msg.append(f"\n{rev} filas en amarillo: el plano se contradice o el OCR tiene dudas "
                           f"(empezá por la hoja REVISAR: un renglón por problema).")
            if aviso:
                msg.append("\n" + aviso)
            self.messagebox.showinfo("Listado RTAC", "\n".join(msg))

    # ----- revisión a mano (modo RTAC) -----
    def _filas_elegidas(self):
        """Señales elegidas en la tabla; si se eligió una fila azul de campo, todas las de ese campo."""
        out = []
        for iid in self.tabla.selection():
            if iid in self.campo_de_item:
                out += [self.senal_de_item[h] for h in self.tabla.get_children(iid) if h in self.senal_de_item]
            elif iid in self.senal_de_item:
                out.append(self.senal_de_item[iid])
        vistos, unicas = set(), []
        for s in out:
            if s["clave"] not in vistos:
                vistos.add(s["clave"])
                unicas.append(s)
        return unicas

    def _rehacer_rtac(self, claves):
        """Vuelve a armar el listado con los ajustes y deja la tabla donde estaba."""
        arriba = self.tabla.yview()[0] if self.tabla.get_children() else 0
        self._generar_rtac(avisar=False)
        elegir = [iid for iid, s in self.senal_de_item.items() if s.get("clave") in claves]
        if elegir:
            self.tabla.selection_set(elegir)
        self.tabla.yview_moveto(arriba)

    def marcar_bien(self):
        import funcionales
        if self.modo != "RTAC" or not self.salida:
            return
        filas = self._filas_elegidas()
        if not filas:
            self.messagebox.showinfo("Está bien", "Elegí en la tabla una o varias filas (con Ctrl o Shift), o la fila "
                                     "azul de un campo para todas las suyas.")
            return
        aj = funcionales.leer_ajustes(self.pdfs)
        amarillas = [s for s in filas if s.get("revisar")]
        if amarillas:                                   # marcar las amarillas como bien
            for s in amarillas:
                aj.setdefault(s["clave"], {})["ok"] = True
            hecho = f"{len(amarillas)} fila{'s' if len(amarillas) != 1 else ''} marcada{'s' if len(amarillas) != 1 else ''} como bien"
        else:                                           # ya estaban revisadas: se desmarcan
            marcadas = [s for s in filas if (aj.get(s["clave"]) or {}).get("ok")]
            if not marcadas:
                self.messagebox.showinfo("Está bien", "Esas filas no están en amarillo.")
                return
            for s in marcadas:
                aj[s["clave"]]["ok"] = False
            hecho = f"se desmarcaron {len(marcadas)} fila{'s' if len(marcadas) != 1 else ''} (vuelven a su color)"
        try:
            funcionales.guardar_ajustes(self.pdfs, aj)
        except OSError as e:
            self.messagebox.showerror("Está bien", f"No pude guardar AJUSTES_RTAC.json.\n\n{e}")
            return
        self._rehacer_rtac({s["clave"] for s in filas})
        self.raiz.after(120, lambda: self.var_detalle.set(
            "✓  " + hecho + ".  (Queda guardado en AJUSTES_RTAC.json, al lado de los PDF.)"))

    def editar_nombre(self):
        import funcionales
        if self.modo != "RTAC" or not self.salida:
            return
        filas = [s for s in self._filas_elegidas()]
        if len(filas) != 1 or self.tabla.selection()[0] in self.campo_de_item:
            self.messagebox.showinfo("Editar nombre", "Elegí una sola señal en la tabla (no la fila azul del campo).\n\n"
                                     "Para cambiar el nombre de un campo entero usá 'Nombres de campo'.")
            return
        s = filas[0]
        tk, ttk, c = self.tk, self.ttk, self
        d = tk.Toplevel(self.raiz)
        d.title("Editar nombre")
        d.transient(self.raiz)
        d.resizable(False, False)
        frm = ttk.Frame(d, padding=self.px(16))
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Señal en el plano", foreground=c.GRIS).grid(row=0, column=0, sticky="w")
        ttk.Label(frm, text=f"{s['original']}     ({s['scada']})", font=self.f(10, "bold")).grid(
            row=0, column=1, columnspan=2, sticky="w")
        if s.get("obs"):
            ttk.Label(frm, text=self._corto(s["obs"], 220), foreground="#8A5A00", wraplength=self.px(620),
                      justify="left").grid(row=1, column=1, columnspan=2, sticky="w", pady=(self.px(4), 0))
        ttk.Label(frm, text="Nombre RTAC", foreground=c.GRIS).grid(row=2, column=0, sticky="w", pady=(self.px(14), 0))
        ttk.Label(frm, text=s["prefijo"] + "_", font=self.f(10, "bold")).grid(row=2, column=1, sticky="e",
                                                                              pady=(self.px(14), 0))
        v = tk.StringVar(value=s["sen_tag"])
        e = ttk.Entry(frm, textvariable=v, width=48)
        e.grid(row=2, column=2, sticky="we", pady=(self.px(14), 0))
        v_prev = tk.StringVar(value="")
        ttk.Label(frm, textvariable=v_prev, foreground=c.GRIS).grid(row=3, column=1, columnspan=2, sticky="w",
                                                                   pady=(self.px(4), 0))
        ttk.Label(frm, foreground=c.GRIS, wraplength=self.px(620), justify="left",
                  text="El campo (lo de la izquierda) se cambia en 'Nombres de campo'. Los espacios pasan a _ y las "
                       "tildes se sacan. Al guardar, la fila queda revisada y el DNP, los DPS y los .txt usan el "
                       "nombre nuevo.").grid(row=4, column=1, columnspan=2, sticky="w", pady=(self.px(8), 0))

        def previa(*_):
            limpio = funcionales.limpiar(v.get())
            v_prev.set(f"Queda: {s['prefijo']}_{limpio}" if limpio else "Escribí el nombre de la señal")
        v.trace_add("write", previa)
        previa()

        def guardar(automatico=False):
            aj = funcionales.leer_ajustes(self.pdfs)
            if automatico:                              # vuelve a como lo arma el programa
                aj.pop(s["clave"], None)
            else:
                limpio = funcionales.limpiar(v.get())
                if not limpio:
                    return
                aj.setdefault(s["clave"], {})["senal"] = limpio
                aj[s["clave"]]["ok"] = True
            try:
                funcionales.guardar_ajustes(self.pdfs, aj)
            except OSError as err:
                self.messagebox.showerror("Editar nombre", f"No pude guardar AJUSTES_RTAC.json.\n\n{err}", parent=d)
                return
            d.destroy()
            self._rehacer_rtac({s["clave"]})
            self.raiz.after(120, lambda: self.var_detalle.set(
                "✓  Nombre automático de nuevo." if automatico else "✓  Nombre guardado y fila revisada."))

        fb = ttk.Frame(frm)
        fb.grid(row=5, column=0, columnspan=3, sticky="e", pady=(self.px(16), 0))
        if s.get("a_mano"):
            ttk.Button(fb, text="Volver al automático", command=lambda: guardar(True)).pack(side="left")
        ttk.Button(fb, text="Guardar", style="Accent.TButton", command=guardar).pack(side="left", padx=self.px(8))
        ttk.Button(fb, text="Cancelar", command=d.destroy).pack(side="left")
        e.bind("<Return>", lambda _: guardar())
        d.bind("<Escape>", lambda _: d.destroy())
        self._centrar(d)
        e.focus_set()
        e.select_range(0, "end")
        d.grab_set()

    def regenerar(self):
        if self.modo == "RTAC":
            if self.lecturas:
                self._generar_rtac(avisar=False)
            return
        if not self.filas:
            return
        try:
            off = int(self.var_offset.get())
        except ValueError:
            self.messagebox.showerror("Offset", "El offset inicial tiene que ser un número entero.")
            return
        self.salida = generar(self.filas, offset_inicial=off)
        campos = []
        for s in self.salida:
            if s["campo"] not in campos:
                campos.append(s["campo"])
        self.combo.configure(values=["Todos"] + campos)
        if self.var_campo.get() not in campos:
            self.var_campo.set("Todos")
        rev = sum(1 for s in self.salida if s.get("revisar"))
        offs = [s["offset"] for s in self.salida if isinstance(s["offset"], int)]
        self.var_resumen["senales"].set(str(len(self.salida)))
        self.var_resumen["campos"].set(str(len(campos)))
        self.var_resumen["revisar"].set(str(rev))
        self.var_resumen["offsets"].set(f"{min(offs)} – {max(offs)}" if offs else "—")
        self._pintar_resumen({"senales": f"{sum(1 for s in self.salida if s.get('manual'))} agregadas a mano"
                              if any(s.get("manual") for s in self.salida) else "",
                              "campos": "", "offsets": f"campo nuevo: último + {SALTO_CAMPO}"})
        self.var_estado.set("Listado listo para guardar" + (f" — {rev} filas en amarillo para revisar (ver OBSERVACIONES)" if rev else ""))
        self.btn_guardar.configure(state="normal", text="Guardar listado")
        self.btn_carpeta.configure(state="normal")
        self.btn_agregar.configure(state="normal")
        self.btn_quitar.configure(state="normal")
        self.btn_renombrar.configure(state="normal")
        self.btn_descartar.configure(state="normal")
        self.mostrar()

    def mostrar(self):
        """Una fila azul por campo (nombre tal cual el tablero) y abajo sus señales."""
        self.tabla.delete(*self.tabla.get_children())
        self.senal_de_item, self.campo_de_item = {}, {}
        self._buscar_id = None
        self._vacio(not self.salida and not self.trabajando)
        campo, solo_rev = self.var_campo.get(), self.var_solo_rev.get()
        buscar = norm(self.var_buscar.get() or "")
        vistas = 0
        self.var_detalle.set("")
        grupos = []                                    # [(campo, [(n, señal), ...])] en el orden del tablero
        for n, s in enumerate(self.salida, 1):
            if not grupos or grupos[-1][0] != s["campo"]:
                grupos.append((s["campo"], []))
            grupos[-1][1].append((n, s))
        for nombre, senales in grupos:
            if campo != "Todos" and nombre != campo:
                continue
            todas = senales
            if solo_rev:
                senales = [(n, s) for n, s in senales if s.get("revisar")]
            if buscar:
                senales = [(n, s) for n, s in senales if buscar in norm(" ".join(
                    str(s.get(k) or "") for k in ("tag", "original", "scada", "campo")))]
            if (solo_rev or buscar) and not senales:
                continue
            offs = [s["offset"] for _, s in todas if isinstance(s["offset"], int)]
            rango = f"{min(offs)}–{max(offs)}" if offs else ""
            cod = "" if self.modo == "RTAC" else next((str(s["scada"]).split(".")[0] for _, s in todas if s.get("scada")), "")
            padre = self.tabla.insert("", "end", text=nombre, open=True, tags=("campo",),
                                      values=("", todas[0][1]["nivel"], f"{len(todas)} señal" + ("es" if len(todas) != 1 else ""), "", "", rango, cod,
                                              todas[0][1].get("nivel_origen") or next(
                                                  (s["nivel_origen"] for _, s in todas if s.get("nivel_origen")), "")))
            self.campo_de_item[padre] = nombre
            for k, (n, s) in enumerate(senales):
                marca = ("revisar",) if s.get("revisar") else ("manual",) if s.get("manual") else \
                    ("par",) if k % 2 else ()
                iid = self.tabla.insert(padre, "end", values=(n, s["nivel"], s["funcion"], (s["es"].split() or [""])[-1].strip("()"),
                                                              s["tag"], s["offset"],
                                                              s["scada"], s["original"]), tags=marca)
                self.senal_de_item[iid] = s
            vistas += len(senales)
        total = len(self.salida)
        self.var_cuenta.set("" if not total else f"{total} señales" if vistas == total else
                            f"Mostrando {vistas} de {total} señales")

    # ----- agregar / quitar señales -----
    def _seleccion(self):
        """(campo, señal) de la fila elegida en la tabla; señal None si es la fila azul del campo."""
        sel = self.tabla.selection()
        if not sel:
            return None, None
        if sel[0] in self.campo_de_item:
            return self.campo_de_item[sel[0]], None
        s = self.senal_de_item.get(sel[0])
        return (s["campo"], s) if s else (None, None)

    def _offset(self):
        try:
            return int(self.var_offset.get())
        except ValueError:
            return OFFSET_INICIAL

    def _lugar(self, campo, debajo_de, campo_ref):
        """Entre qué filas del tablero va la señal nueva: debajo de la señal elegida, si no al final de su campo;
        un campo nuevo va después del campo que estaba elegido (si no, al final)."""
        if debajo_de and norm(debajo_de["campo"]) == norm(campo):
            base = max(debajo_de.get("filas_punto") or debajo_de["filas"])
        else:
            del_campo = [f["fila"] for f in self.filas if norm(f["campo"]) == norm(campo)]
            if not del_campo:
                del_campo = [f["fila"] for f in self.filas if campo_ref and norm(f["campo"]) == norm(campo_ref)]
            base = max(del_campo) if del_campo else max(f["fila"] for f in self.filas)
        siguiente = min((f["fila"] for f in self.filas if f["fila"] > base), default=base + 2)
        return base, siguiente

    def agregar(self):
        if self.modo == "RTAC":
            self.messagebox.showinfo("Modo RTAC", "En modo RTAC los nombres de campo se corrigen en CAMPOS_RTAC.xlsx "
                                     "(columna 'NOMBRE A USAR') y después 'Volver a generar'.")
            return
        if not self.filas:
            return
        tk, ttk = self.tk, self.ttk
        campo_sel, senal_sel = self._seleccion()
        campos = list(dict.fromkeys(s["campo"] for s in self.salida))
        if not campo_sel:
            campo_sel = self.var_campo.get() if self.var_campo.get() in campos else (campos[-1] if campos else "")
        est = {"debajo": senal_sel, "ref": campo_sel, "tag_tocado": False, "func_tocada": False, "pendiente": None}

        d = tk.Toplevel(self.raiz)
        d.title("Agregar señal")
        d.transient(self.raiz)
        frm = ttk.Frame(d, padding=14)
        frm.pack(fill="both", expand=True)
        v_campo, v_texto = tk.StringVar(value=campo_sel), tk.StringVar(value="")
        v_func, v_tag = tk.StringVar(value="ALARMAS"), tk.StringVar(value="")
        v_info, v_donde = tk.StringVar(value=""), tk.StringVar(value="")

        ttk.Label(frm, text="Campo").grid(row=0, column=0, sticky="w", pady=4)
        cb_campo = ttk.Combobox(frm, textvariable=v_campo, values=campos, width=60)
        cb_campo.grid(row=0, column=1, sticky="we", pady=4)
        ttk.Label(frm, text="Señal (como en el tablero)").grid(row=1, column=0, sticky="w", pady=4)
        e_texto = ttk.Entry(frm, textvariable=v_texto, width=62)
        e_texto.grid(row=1, column=1, sticky="we", pady=4)
        ttk.Label(frm, foreground="#666", wraplength=470, justify="left",
                  text="Señal doble (abierto/cerrado): escribí las dos separadas con |   "
                       "ej: SECCIONADOR PAT ABIERTO | SECCIONADOR PAT CERRADO").grid(row=2, column=1, sticky="w")
        ttk.Separator(frm).grid(row=3, column=0, columnspan=2, sticky="we", pady=10)
        ttk.Label(frm, text="Función").grid(row=4, column=0, sticky="w", pady=4)
        cb_func = ttk.Combobox(frm, textvariable=v_func, values=list(FUNCIONES), state="readonly", width=20)
        cb_func.grid(row=4, column=1, sticky="w", pady=4)
        ttk.Label(frm, text="TAG").grid(row=5, column=0, sticky="w", pady=4)
        e_tag = ttk.Entry(frm, textvariable=v_tag, width=62)
        e_tag.grid(row=5, column=1, sticky="we", pady=4)
        ttk.Label(frm, textvariable=v_info, font=("Segoe UI", 10, "bold")).grid(row=6, column=1, sticky="w", pady=(8, 0))
        ttk.Label(frm, textvariable=v_donde, foreground="#666").grid(row=7, column=1, sticky="w")
        ttk.Label(frm, foreground="#666", wraplength=470, justify="left",
                  text="Función y TAG se completan solos con las reglas; si los cambiás, queda lo que pusiste.").grid(
            row=8, column=1, sticky="w", pady=(6, 0))
        fb = ttk.Frame(frm)
        fb.grid(row=9, column=0, columnspan=2, sticky="e", pady=(12, 0))

        def nuevas_filas(a_mano):
            campo = " ".join(v_campo.get().split())
            partes = [" ".join(x.split()) for x in v_texto.get().split("|") if x.strip()]
            if not campo or not partes:
                return []
            base, sig = self._lugar(campo, est["debajo"], est["ref"])
            return [{"fila": base + (sig - base) * (i + 1) / (len(partes) + 1), "hoja": "agregada a mano",
                     "campo": campo, "senal": t, "medalla": None, "manual": True, "grupo": f"mano-{base}",
                     **({"tag_manual": v_tag.get().strip(), "funcion_manual": v_func.get()} if a_mano else {})}
                    for i, t in enumerate(partes[:2] if a_mano else partes)]

        def resultado(nuevas):
            ids = {f["fila"] for f in nuevas}
            sal = generar(sorted(self.filas + nuevas, key=lambda f: f["fila"]), offset_inicial=self._offset())
            return next((s for s in sal if ids & set(s.get("filas", []))), None)

        def calcular():
            est["pendiente"] = None
            campo = " ".join(v_campo.get().split())
            existe = any(norm(c) == norm(campo) for c in campos)
            if est["debajo"] and norm(est["debajo"]["campo"]) == norm(campo):
                v_donde.set(f"Va debajo de: {est['debajo']['tag'] or est['debajo']['original']}")
            elif existe:
                v_donde.set("Va al final del campo")
            elif campo:
                v_donde.set(f"Campo nuevo: va después de «{est['ref']}»" if est["ref"] else "Campo nuevo: va al final")
            auto = nuevas_filas(False)
            if not auto:
                v_info.set("")
                return None
            try:
                r = resultado(auto)
                if r and not est["func_tocada"]:
                    v_func.set(r["funcion"])
                if r and not est["tag_tocado"]:
                    v_tag.set(r["tag"])
                usar = nuevas_filas(True) if (est["func_tocada"] or est["tag_tocado"]) else auto
                r = resultado(usar) if usar is not auto else r
            except Exception as e:
                v_info.set(f"No se pudo calcular: {e}")
                return None
            if r is None:
                v_info.set("Esa señal no va al listado (positivo de comando / alimentación)")
                return None
            v_info.set(f"Offset {r['offset']}   ·   SCADA {r['scada']}   ·   Nivel {r['nivel']}")
            return usar

        def programar(*_):
            if est["pendiente"]:
                d.after_cancel(est["pendiente"])
            est["pendiente"] = d.after(250, calcular)

        def tag_tocado(*_):
            est["tag_tocado"] = True
            programar()

        def func_tocada(*_):
            est["func_tocada"] = True
            programar()

        def automatico():
            est["tag_tocado"] = est["func_tocada"] = False
            calcular()

        def confirmar(*_):
            nuevas = calcular()
            if not nuevas:
                self.messagebox.showinfo("Agregar señal", "Completá el campo y el texto de la señal.", parent=d)
                return
            if (est["func_tocada"] or est["tag_tocado"]) and not v_tag.get().strip():
                self.messagebox.showinfo("Agregar señal", "Falta el TAG.", parent=d)
                return
            self.cambios["agregadas"].extend(nuevas)
            self._aplicar()
            ids = {f["fila"] for f in nuevas}
            for iid, s in self.senal_de_item.items():
                if ids & set(s.get("filas", [])):
                    self.tabla.selection_set(iid)
                    self.tabla.see(iid)
                    est["debajo"], est["ref"] = s, s["campo"]
                    v_info.set(f"Agregada: {s['tag']}  →  offset {s['offset']}")
                    break
            cb_campo.configure(values=list(dict.fromkeys(s["campo"] for s in self.salida)))
            campos[:] = list(dict.fromkeys(s["campo"] for s in self.salida))
            v_texto.set("")
            v_tag.set("")
            est["tag_tocado"] = est["func_tocada"] = False
            v_donde.set("Podés seguir agregando (va debajo de la que agregaste) o cerrar.")
            e_texto.focus_set()

        ttk.Button(fb, text="Automático", command=automatico).pack(side="left")
        ttk.Button(fb, text="Agregar", command=confirmar, style="Accent.TButton").pack(side="left", padx=8)
        ttk.Button(fb, text="Cerrar", command=d.destroy).pack(side="left")
        e_texto.bind("<KeyRelease>", programar)
        e_texto.bind("<Return>", confirmar)
        cb_campo.bind("<KeyRelease>", programar)
        cb_campo.bind("<<ComboboxSelected>>", programar)
        e_tag.bind("<KeyRelease>", tag_tocado)
        cb_func.bind("<<ComboboxSelected>>", func_tocada)
        calcular()
        self._centrar(d)
        e_texto.focus_set()

    def quitar(self):
        if self.modo == "RTAC":
            self.messagebox.showinfo("Modo RTAC", "En modo RTAC los nombres de campo se corrigen en CAMPOS_RTAC.xlsx "
                                     "(columna 'NOMBRE A USAR') y después 'Volver a generar'.")
            return
        _, s = self._seleccion()
        if not s:
            self.messagebox.showinfo("Quitar señal", "Elegí una señal en la tabla (no la fila azul del campo).")
            return
        if not self.messagebox.askyesno("Quitar señal", f"¿Quitar {s['tag'] or 'la señal'} (offset {s['offset']})?\n\n"
                                        f"{s['original']}\n\nLos offsets que siguen se corren solos."):
            return
        ids = set(s.get("filas", []))
        mias = [a for a in self.cambios["agregadas"] if a["fila"] in ids]
        if mias:                                           # era una agregada a mano: se saca de las agregadas
            self.cambios["agregadas"] = [a for a in self.cambios["agregadas"] if a["fila"] not in ids]
        else:                                              # era del tablero: se anota como quitada
            base = aplicar_cambios(self.filas_tablero, {"renombres": self.cambios["renombres"]})
            for f in base:
                if f["fila"] in ids:
                    self.cambios["quitadas"].append(clave_quitada(base, f))
        self._aplicar()

    def guardar(self):
        if self.modo == "RTAC":
            if self.lecturas:
                self._generar_rtac()
            return
        if not self.salida:
            return
        sugerido = nombre_listado(self.tablero) if self.modo == "TABLERO" else \
            os.path.join(os.path.dirname(os.path.abspath(self.tablero)), f"LISTADO_{self.estacion}.xlsx")
        ruta = self.filedialog.asksaveasfilename(
            title="Guardar listado", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialdir=os.path.dirname(sugerido), initialfile=os.path.basename(sugerido))
        if not ruta:
            return
        try:
            escribir(self.salida, ruta, offset_inicial=self._offset(), filas=self.filas)
        except PermissionError:
            self.messagebox.showerror("Guardar", "No pude guardar: ¿el archivo está abierto en Excel? Cerralo y probá de nuevo.")
            return
        self.var_estado.set(f"Guardado: {os.path.basename(ruta)}")
        self.ultimo_excel = ruta
        self.btn_excel.configure(state="normal")
        self.messagebox.showinfo("Listado de señales", f"Listado guardado:\n{ruta}")

    def abrir_carpeta(self):
        if self.tablero:
            self._abrir(os.path.dirname(os.path.abspath(self.tablero)))

    def abrir_excel(self):
        if self.ultimo_excel:
            self._abrir(self.ultimo_excel)

    def abrir_campos(self):
        if self.pdfs:
            import funcionales
            self._abrir(funcionales.ruta_campos(self.pdfs))

    def _abrir(self, ruta):
        if not os.path.exists(ruta):
            self.messagebox.showinfo("Listado de señales", f"No encuentro:\n{ruta}")
            return
        try:
            if hasattr(os, "startfile"):
                os.startfile(ruta)
        except OSError as e:
            self.messagebox.showerror("Listado de señales", f"No pude abrir {os.path.basename(ruta)}.\n\n{e}")

    def correr(self):
        self.raiz.mainloop()


def modo_ventana():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    Ventana(tk, ttk, filedialog, messagebox).correr()


# ===========================================================================
# AUTOPRUEBA: un tablero chico con el resultado esperado. La corre ARMAR_EXE.bat antes de armar el .exe,
# para que una versión nueva no rompa lo que ya andaba.  (python ListadoSenales.py --probar)
# ===========================================================================
TABLERO_DE_PRUEBA = [
    ("SERVICIOS AUXILIARES", ["ALIMENTACION PLC (+) 110 VCC", "ALIMENTACION NEUTRO 220 VCA"]),
    ("LAT 132 KV NORTE", ["INTERRUPTOR BAJA PRESION SF6 ALARMA", "INTERRUPTOR ABIERTO", "INTERRUPTOR CERRADO",
                          "INTERRUPTOR LOCAL", "INTERRUPTOR REMOTO", "SECCIONADOR DE LINEA CERRADO",
                          "SECCIONADOR DE LINEA ABIERTO", "POSITIVO DE COMANDO", "COMANDO DE APERTURA",
                          "COMANDO DE CIERRE", "SEÑAL QUE NO ESTA EN LAS REGLAS"]),
    ("TRANSFORMADOR 1 132/13,2 KV", ["ALARMA BUCHHOLZ", "DISPARO BUCHHOLZ", "COMANDO SUBIR PUNTO",
                                     "COMANDO BAJAR PUNTO"]),
    ("CELDA 1 (T1 13,2 KV)", ["INTERRUPTOR FALLA CARGA DE RESORTE", "PROT PPAL FALLA INTERNA",
                              "INTERRUPTOR ABIERTO", "INTERRUPTOR CERRADO"]),
    ("CELDA 1", ["POSITIVO DE COMANDO", "COMANDO DE APERTURA", "COMANDO DE CIERRE"]),
]
ESPERADO_DE_PRUEBA = [
    ('SERVICIOS AUXILIARES', '?', 'ALIMENTACION', '', '', '', '', 'ALIMENTACION PLC (+) 110 VCC'),
    ('SERVICIOS AUXILIARES', '?', 'ALIMENTACION', '', '', '', '', 'ALIMENTACION NEUTRO 220 VCA'),
    ('LAT 132 KV NORTE', '132kV', 'ALARMAS', 'ENTRADA (DI)', 'C1_Int_Al_B-Pres_SF6', 200, '301.011', 'INTERRUPTOR BAJA PRESION SF6 ALARMA'),
    ('LAT 132 KV NORTE', '132kV', 'ALARMAS', 'ENTRADA (DI)', 'C1_Senal_Que_No_Esta_En_Las_Reglas', 201, '301.021', 'SEÑAL QUE NO ESTA EN LAS REGLAS'),
    ('LAT 132 KV NORTE', '132kV', 'SEÑALIZACION', 'ENTRADA (DI)', 'C1_Int_AbCe', 202, '301.032C', 'INTERRUPTOR ABIERTO'),
    ('LAT 132 KV NORTE', '132kV', 'SEÑALIZACION', 'ENTRADA (DI)', '', 203, '', 'INTERRUPTOR CERRADO'),
    ('LAT 132 KV NORTE', '132kV', 'SEÑALIZACION', 'ENTRADA (DI)', 'C1_Int_Telem', 204, '301.042', 'INTERRUPTOR LOCAL'),
    ('LAT 132 KV NORTE', '132kV', 'SEÑALIZACION', 'ENTRADA (DI)', '', 205, '', 'INTERRUPTOR REMOTO'),
    ('LAT 132 KV NORTE', '132kV', 'SEÑALIZACION', 'ENTRADA (DI)', 'C1_Sec-Linea_AbCe', 206, '301.052', 'SECCIONADOR DE LINEA CERRADO'),
    ('LAT 132 KV NORTE', '132kV', 'SEÑALIZACION', 'ENTRADA (DI)', '', 207, '', 'SECCIONADOR DE LINEA ABIERTO'),
    ('LAT 132 KV NORTE', '132kV', 'COMANDO', 'SALIDA (DO)', 'C1_Pos-Cmd', 208, '301.061', 'POSITIVO DE COMANDO'),
    ('LAT 132 KV NORTE', '132kV', 'COMANDO', 'SALIDA (DO)', 'C1_Int_AbCe', 202, '301.032C', 'COMANDO DE APERTURA'),
    ('LAT 132 KV NORTE', '132kV', 'COMANDO', 'SALIDA (DO)', '', 203, '', 'COMANDO DE CIERRE'),
    ('TRANSFORMADOR 1 132/13,2 KV', 'TRAFO', 'ALARMAS', 'ENTRADA (DI)', 'C1_TR01_TRA_Buch-Al', 219, 'TP1.011', 'ALARMA BUCHHOLZ'),
    ('TRANSFORMADOR 1 132/13,2 KV', 'TRAFO', 'ALARMAS', 'ENTRADA (DI)', 'C1_TR01_TRA_Buch-Ds', 220, 'TP1.021', 'DISPARO BUCHHOLZ'),
    ('TRANSFORMADOR 1 132/13,2 KV', 'TRAFO', 'COMANDO', 'SALIDA (DO)', 'C1_TR01_RBC_Sub-Baj', 221, 'TP1.032C', 'COMANDO SUBIR PUNTO'),
    ('TRANSFORMADOR 1 132/13,2 KV', 'TRAFO', 'COMANDO', 'SALIDA (DO)', '', 222, '', 'COMANDO BAJAR PUNTO'),
    ('CELDA 1 (T1 13,2 KV)', '13,2kV', 'ALARMAS', 'ENTRADA (DI)', 'C1_Int-Linea_I3_Resorte', 233, '101.011', 'INTERRUPTOR FALLA CARGA DE RESORTE'),
    ('CELDA 1 (T1 13,2 KV)', '13,2kV', 'ALARMAS', 'ENTRADA (DI)', 'C1_Rele_PROT_F-Intern', 234, '101.021', 'PROT PPAL FALLA INTERNA'),
    ('CELDA 1 (T1 13,2 KV)', '13,2kV', 'SEÑALIZACION', 'ENTRADA (DI)', 'C1_Int-Linea_I3_AbCe', 235, '101.032', 'INTERRUPTOR ABIERTO'),
    ('CELDA 1 (T1 13,2 KV)', '13,2kV', 'SEÑALIZACION', 'ENTRADA (DI)', '', 236, '', 'INTERRUPTOR CERRADO'),
    ('CELDA 1', '13,2kV', 'COMANDO', 'SALIDA (DO)', 'C1_Pos-Cmd', 247, '102.011', 'POSITIVO DE COMANDO'),
    ('CELDA 1', '13,2kV', 'COMANDO', 'SALIDA (DO)', 'C1_Int-Linea_I3_AbCe', 248, '102.022C', 'COMANDO DE APERTURA'),
    ('CELDA 1', '13,2kV', 'COMANDO', 'SALIDA (DO)', '', 249, '', 'COMANDO DE CIERRE'),
]


def filas_de_prueba():
    filas, n = [], 0
    for campo, senales in TABLERO_DE_PRUEBA:
        for t in senales:
            n += 1
            filas.append({"fila": n, "hoja": "prueba", "campo": campo, "senal": t, "medalla": None})
    return filas


def resumen_de_prueba(salida):
    return [(s["campo"], s["nivel"], s["funcion"], s["es"], s["tag"], s["offset"], s["scada"], s["original"])
            for s in salida]


def autoprueba():
    import tempfile
    errores = []
    filas = filas_de_prueba()
    salida = generar(filas, offset_inicial=200, salto=11)
    real = resumen_de_prueba(salida)
    for i in range(max(len(real), len(ESPERADO_DE_PRUEBA))):
        a = real[i] if i < len(real) else None
        b = ESPERADO_DE_PRUEBA[i] if i < len(ESPERADO_DE_PRUEBA) else None
        if a != b:
            errores.append(f"fila {i + 1}:\n   esperado {b}\n   salió    {a}")
    en_listado = {x for s in salida for x in s["filas"]}
    if any(f["fila"] not in en_listado for f in filas):
        errores.append("hay señales del tablero que no llegaron al listado")
    # agregar y quitar a mano: el campo que sigue tiene que correrse solo
    cambios = {"renombres": {"CELDA 1": "CELDA 1 COMANDOS"}, "quitadas": [["LAT 132 KV NORTE", "INTERRUPTOR LOCAL", 0]],
               "agregadas": [{"fila": 1.5, "hoja": "a mano", "campo": "LAT 132 KV NORTE", "senal": "INTERRUPTOR FALTA FUERZA MOTRIZ",
                              "medalla": None, "manual": True}]}
    s2 = generar(aplicar_cambios(filas, cambios), offset_inicial=200, salto=11)
    if not any(s["campo"] == "CELDA 1 COMANDOS" for s in s2):
        errores.append("no se renombró el campo")
    if any(s["original"] == "INTERRUPTOR LOCAL" for s in s2) or not any(s.get("manual") for s in s2):
        errores.append("no se aplicó quitar / agregar")
    with tempfile.TemporaryDirectory() as d:
        escribir(salida, os.path.join(d, "prueba.xlsx"), filas=filas)
    try:                                           # lector de esquemas funcionales (sin PDF)
        import funcionales
        errores += [f"funcionales: {e}" for e in funcionales.autoprueba()]
    except ImportError as e:
        errores.append(f"falta una librería para leer funcionales: {e}")
    if errores:
        print("AUTOPRUEBA: FALLÓ")
        print("\n".join(errores))
        return 1
    print(f"AUTOPRUEBA: OK ({len(real)} filas)")
    return 0


if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()
    if len(sys.argv) >= 2 and sys.argv[1] == "--probar":
        sys.exit(autoprueba())
    elif len(sys.argv) >= 4 and sys.argv[1] == "--funcionales":
        modo_consola_funcionales(sys.argv[2], sys.argv[3:])
    elif len(sys.argv) >= 3 and sys.argv[1] == "--probar-ocr":        # lo usa ARMAR_EXE.bat con el .exe armado
        try:
            o = _ocr_libs()[2]
            r = f"OK  Tesseract: {o.cmd}  idiomas: {o.tessdata or '(los de Tesseract)'}"
        except BaseException as e:
            r = f"FALLA: {e}"
        with open(sys.argv[2], "w", encoding="utf-8") as fh:
            fh.write(r)
        print(r)
    elif len(sys.argv) >= 3 and sys.argv[1] == "--crear-reglas":
        crear_reglas(sys.argv[2])
        print(f"Reglas creadas en {sys.argv[2]}")
    elif len(sys.argv) >= 2:
        modo_consola(sys.argv[-1])
    else:
        modo_ventana()
