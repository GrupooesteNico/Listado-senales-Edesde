# -*- coding: utf-8 -*-
"""
FUNCIONALES  —  esquemas funcionales (PDF de AutoCAD)  ->  señales por módulo y canal
--------------------------------------------------------------------------------------
Lo usa ListadoSenales.py. Dos lecturas de cada PDF:
  1. Hojas resumen "LISTADO MODULOS" (texto real): un módulo por columna, un canal por fila.
  2. Hojas de detalle "ENTRADAS / SALIDAS DIGITALES" (texto dibujado -> OCR): encabezado de cada tira
     y señal de cada canal. MANDAN las hojas de detalle (son el cableado real); el resumen corrige el OCR
     y sirve de control: donde el resumen dice otra cosa, la fila queda en amarillo con el motivo.
Después, dos salidas:
  - RTAC: Excel con Módulos RTAC, DI/DO por nivel, DNP (BO con el offset del DI "Abierto"), CAMPOS y avisos,
          más los .txt de mapeo para pegar en el RTAC.
  - Normalizado: filas con campo y señal para el listado de siempre (reglas.xlsx).
Librerías: pdfplumber (texto con posición), pypdfium2 (imágenes de las hojas), opencv, numpy, pytesseract.
"""
import difflib
import hashlib
import json
import os
import re
import sys
import tempfile
import threading
import unicodedata
from collections import Counter
from concurrent.futures import ThreadPoolExecutor

DPI = 300
CAPACIDAD = {"DI": 24, "DO": 16}
OFFSET_INICIAL = 200
SALTO_CAMPO = 11
UMBRAL_TEXTO = 0.88


# ===========================================================================
# utilidades de texto
# ===========================================================================
def norm(t):
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().lower()
    t = t.replace("interr.", "interruptor").replace("secci.", "seccionador")
    return re.sub(r"[^a-z0-9]+", " ", t).strip()


def limpiar(t):
    """Texto -> nombre de tag: sin acentos, solo letras, números y _."""
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9]+", "_", t).strip("_")


ABREVIATURAS = ((r"\bInterr\.?(?![a-z])", "Interruptor"),
                (r"\bSecc(?:i|io|ion)?\.?(?![a-z])", "Seccionador"),
                (r"\bSec\.(?![a-z])", "Seccionador"))


def nombre_senal(t):
    """Señal del plano -> parte del nombre del tag, con las abreviaturas escritas enteras
    ('Secci. Tierra 229ST11 Cerrado' -> 'Seccionador_Tierra_229ST11_Cerrado')."""
    t = str(t or "")
    for pat, rep in ABREVIATURAS:
        t = re.sub(pat, rep, t, flags=re.I)
    return limpiar(t)


def senal_presentable(t):
    t = re.sub(r"\s+", " ", str(t or "")).strip()
    t = re.sub(r"\bInterr\.\s*", "Interruptor ", t)
    return t.replace("—", "-").replace("–", "-")


def _orden_mod(m):
    return [int(x) for x in re.findall(r"\d+", m or "")] or [999]


# ===========================================================================
# PDF (pdfplumber para texto con posición, pypdfium2 para imágenes)
# ===========================================================================
_PDFIUM = threading.Lock()          # pdfium no se puede usar desde dos hilos a la vez


_BYTES = {}


def _bytes_pdf(pdf):
    """El PDF en memoria: pdfium recibe los bytes y no la ruta (rutas con ñ o tildes en Windows)."""
    if pdf not in _BYTES:
        with open(pdf, "rb") as fh:
            _BYTES[pdf] = fh.read()
    return _BYTES[pdf]


def _textos_hojas(pdf):
    import pypdfium2 as pdfium
    with _PDFIUM:
        doc = pdfium.PdfDocument(_bytes_pdf(pdf))
        try:
            out = []
            for i in range(len(doc)):
                tp = doc[i].get_textpage()
                out.append(tp.get_text_range())
            return out
        finally:
            doc.close()


def _imagen_gris(pdf, n):
    import numpy as np
    import pypdfium2 as pdfium
    with _PDFIUM:
        doc = pdfium.PdfDocument(_bytes_pdf(pdf))
        try:
            img = doc[n - 1].render(scale=DPI / 72.0, grayscale=True).to_numpy().copy()
        finally:
            doc.close()
    if img.ndim == 3:
        img = img[:, :, 0]
    return np.ascontiguousarray(img)


def es_funcional(pdf):
    """True si el PDF tiene hojas de ENTRADAS/SALIDAS DIGITALES o el LISTADO de módulos (A2.3, A1.4...)."""
    try:
        textos = _textos_hojas(pdf)
    except Exception:
        return False
    return any(re.search(r"(ENTRADAS|SALIDAS) DIGITALES", t) for t in textos) or \
        any(_es_hoja_resumen(t) and re.search(r"Negativo|Positivo", t) for t in textos)


# ===========================================================================
# 1. HOJAS RESUMEN
# ===========================================================================
RE_MODULO = re.compile(r"^A\d{1,2}\.\d{1,2}$")
NO_CANAL = re.compile(r"^(Negativo|Positivo)\s+\d+\s*V\s*cc$|^\d+$", re.I)


def _frases(words, gap=6.0, tol=2.5):
    filas = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        for f in filas:
            if abs(f[0]["top"] - w["top"]) <= tol:
                f.append(w)
                break
        else:
            filas.append([w])
    out = []
    for f in filas:
        f.sort(key=lambda w: w["x0"])
        cur = [f[0]]
        for w in f[1:]:
            if w["x0"] - cur[-1]["x1"] <= gap:
                cur.append(w)
            else:
                out.append(cur)
                cur = [w]
        out.append(cur)
    return [dict(texto=" ".join(w["text"] for w in c), x0=c[0]["x0"], top=min(w["top"] for w in c),
                 size=round(c[0]["size"], 1)) for c in out]


def _columnas_resumen(page):
    words = page.extract_words(extra_attrs=["size"])
    heads = [w for w in words if RE_MODULO.match(w["text"]) and w["size"] >= 11]
    if not heads:
        return {}
    frases = _frases([w for w in words if w not in heads])
    if not frases:
        return {}
    tam = Counter(f["size"] for f in frases).most_common(1)[0][0]
    y_tope = min(h["top"] for h in heads)
    hx = sorted((h["x0"], h["text"]) for h in heads)
    cols = {h["text"]: [] for h in heads}
    for f in frases:
        if f["size"] != tam or f["top"] <= y_tope:
            continue
        cands = [m for x, m in hx if x <= f["x0"] + 5]
        if cands:
            cols[cands[-1]].append(f)
    return {m: sorted(v, key=lambda f: f["top"]) for m, v in cols.items()}


def _es_hoja_resumen(t):
    """Hoja con el listado de módulos: rótulos A2.3, A1.4... como texto real (en las de detalle están dibujados)."""
    return bool(re.search(r"\bA\d{1,2}\.\d{1,2}\b", t)) and not re.search(r"(ENTRADAS|SALIDAS) DIGITALES", t)


def leer_resumen(pdf, textos):
    import pdfplumber
    canales, avisos, columnas = [], [], []
    hojas = [i + 1 for i, t in enumerate(textos) if _es_hoja_resumen(t)]
    if not hojas:
        return canales, avisos
    with pdfplumber.open(pdf) as doc:
        for n in hojas:
            for mod, fr in sorted(_columnas_resumen(doc.pages[n - 1]).items(), key=lambda kv: _orden_mod(kv[0])):
                columnas.append([n, mod, fr])
    vistos = set()
    for c in columnas:
        if c[1] in vistos:
            avisos.append(f"hoja {c[0]}: el rótulo {c[1]} aparece dos veces en las hojas resumen (error del plano)")
            c[1] += "(repetido)"
        vistos.add(c[1])
    for n, mod, fr in columnas:
        lista = [f["texto"] for f in fr if not NO_CANAL.match(f["texto"].strip())]
        tipo = "DO" if any(re.match(r"Positivo", f["texto"], re.I) for f in fr) or len(lista) <= 16 else "DI"
        if len(lista) != CAPACIDAD[tipo] and "(" not in mod:
            avisos.append(f"hoja {n}, módulo {mod}: {len(lista)} canales en la hoja resumen "
                          f"(se esperaban {CAPACIDAD[tipo]})")
        for i, s in enumerate(lista, 1):
            canales.append(dict(hoja=n, modulo=mod, tipo=tipo, canal=i, senal=s))
    return canales, avisos


# ===========================================================================
# 2. HOJAS DE DETALLE (OCR)
# ===========================================================================
RE_MOD_OCR = re.compile(r"M[O0]DUL[O0]\s*(.{0,12}?)\s*DE\s*(ENTRADAS|SALIDAS)", re.I)


_ERRORES_OCR = {"n": 0, "ultimo": ""}


def _ascii(ruta):
    try:
        ruta.encode("ascii")
        return True
    except UnicodeEncodeError:
        return False


def _ruta_corta(ruta):
    """Nombre corto 8.3 de Windows (C:\\Users\\RAMN~1\\...): siempre sin ñ ni tildes."""
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(1024)
        if ctypes.windll.kernel32.GetShortPathNameW(ruta, buf, 1024):
            return buf.value
    except Exception:
        pass
    return ruta


class TesseractSeguro:
    """Llama a tesseract.exe pasándole la imagen por la entrada y leyendo el texto por la salida, sin
    archivos temporales, y con la carpeta de idiomas en una ruta sin ñ ni tildes: Tesseract en Windows
    no abre rutas con caracteres especiales (carpeta 'ListadoSeñales', usuario 'Ramón'). Se usa igual
    que pytesseract: .image_to_string(imagen, lang=..., config=...)."""

    def __init__(self, pytesseract, cv2):
        self.pytesseract = pytesseract.pytesseract       # para el log: .pytesseract.tesseract_cmd
        self.cv2 = cv2
        self.tessdata = None
        self.idiomas_copiados = ""

    @property
    def cmd(self):
        return self.pytesseract.tesseract_cmd

    def preparar(self, tessdata=None):
        """Busca la carpeta tessdata; si la ruta tiene caracteres raros la cambia por una que no."""
        tessdata = tessdata or os.environ.get("TESSDATA_PREFIX") or ""
        if not tessdata and os.path.isabs(self.cmd):
            tessdata = os.path.join(os.path.dirname(self.cmd), "tessdata")
        if not tessdata or not os.path.isdir(tessdata):
            self.tessdata = None                          # Tesseract usa la suya
            return
        if not _ascii(tessdata):
            corta = _ruta_corta(tessdata)
            if _ascii(corta) and os.path.isdir(corta):
                tessdata = corta
            else:
                tessdata = self._copiar_idiomas(tessdata)
        self.tessdata = tessdata

    def _copiar_idiomas(self, origen):
        import shutil
        destinos = [os.path.join(os.environ.get("PROGRAMDATA") or r"C:\ProgramData", "ListadoSenales", "tessdata"),
                    os.path.join(os.environ.get("PUBLIC") or r"C:\Users\Public", "ListadoSenales", "tessdata"),
                    r"C:\ListadoSenales_tessdata", os.path.join(tempfile.gettempdir(), "ListadoSenales_tessdata")]
        for d in destinos:
            if not _ascii(d):
                continue
            try:
                os.makedirs(d, exist_ok=True)
                for f in os.listdir(origen):
                    if f.endswith(".traineddata") and f.split(".")[0] in ("spa", "eng", "osd"):
                        a, b = os.path.join(origen, f), os.path.join(d, f)
                        if not os.path.exists(b) or os.path.getsize(b) != os.path.getsize(a):
                            shutil.copyfile(a, b)
                self.idiomas_copiados = d
                return d
            except OSError:
                continue
        return origen

    def image_to_string(self, img, lang="spa", config=""):
        import subprocess
        ok, png = self.cv2.imencode(".png", img)
        if not ok:
            raise RuntimeError("no pude convertir la imagen a PNG")
        args = [self.cmd]
        if self.tessdata:
            args += ["--tessdata-dir", self.tessdata]
        args += ["stdin", "stdout", "-l", lang] + config.split()
        extra = {}
        if sys.platform.startswith("win"):
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = 0
            extra = {"startupinfo": si, "creationflags": 0x08000000}       # sin ventanitas negras
        env = dict(os.environ)
        env.pop("TESSDATA_PREFIX", None)
        try:
            r = subprocess.run(args, input=png.tobytes(), stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                               timeout=180, env=env, **extra)
        except FileNotFoundError:
            raise RuntimeError(f"no encuentro Tesseract en {self.cmd}")
        if r.returncode != 0:
            err = r.stderr.decode("utf-8", "replace").strip()
            raise RuntimeError(f"Tesseract terminó con error {r.returncode}: {err[-500:]}")
        return r.stdout.decode("utf-8", "replace")

    def probar(self, np):
        """Lee una imagen hecha acá con 'PRUEBA 2468'. Devuelve '' si anda, o el problema."""
        img = np.full((90, 520), 255, np.uint8)
        self.cv2.putText(img, "PRUEBA 2468", (12, 64), self.cv2.FONT_HERSHEY_SIMPLEX, 1.8, 0, 4)
        try:
            t = self.image_to_string(img, lang="spa", config="--psm 7")
        except Exception as e:
            return str(e)
        if "2468" not in t.replace(" ", ""):
            return f"Tesseract funciona pero no leyó bien la prueba (leyó: {t.strip()!r})"
        return ""


def _ocr(pytesseract, img, psm=6):
    try:
        t = pytesseract.image_to_string(img, lang="spa", config=f"--psm {psm}")
    except Exception as e:                     # se cuenta: si falla, la lectura no se guarda ni se usa
        _ERRORES_OCR["n"] += 1
        _ERRORES_OCR["ultimo"] = f"{type(e).__name__}: {e}"[:600]
        return ""
    return re.sub(r"\s+", " ", re.sub(r"[|_\[\]{}]", " ", t)).strip()


def _lineas(np, mask, eje, minimo):
    idx = np.where(mask.sum(axis=eje) > minimo)[0]
    grupos = []
    for i in idx:
        if grupos and i - grupos[-1][-1] <= 3:
            grupos[-1].append(i)
        else:
            grupos.append([i])
    return [int(np.mean(g)) for g in grupos]


def _tabla_superior(cv2, np, pytesseract, gray):
    """Tabla de arriba de la hoja: fila de encabezados (tira) y fila de señales (una celda por canal).
    Se busca en el 25% de arriba: tres líneas horizontales largas seguidas cuya fila de abajo tenga
    por lo menos 4 celdas (así no se confunde con el marco de la hoja). Sirve para planos con la tabla
    más arriba o más abajo."""
    H, W = gray.shape
    y0, y1 = int(0.02 * H), int(0.25 * H)
    band = gray[y0:y1]
    bw = (band < 128).astype(np.uint8)
    hor = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (W // 8, 1)))
    ys = _lineas(np, hor, 1, W // 4)

    def celdas_de(a, b):
        franja = bw[a + 3:b - 3]
        if franja.shape[0] < 10:
            return []
        ver = cv2.morphologyEx(franja, cv2.MORPH_OPEN,
                               cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(5, int((b - a) * 0.7)))))
        xs = _lineas(np, ver, 0, int((b - a) * 0.6))
        out = []
        for xa, xb in zip(xs, xs[1:]):
            if xb - xa < 40:
                continue
            crop = band[a + 4:b - 3, xa + 4:xb - 3]
            out.append((xa, xb, crop, (crop < 128).sum() < 30))       # (.., vacía)
        return out
    # candidatas: tres líneas seguidas con alturas de fila razonables. La fila de señales es la que tiene más
    # celdas (8, aunque haya vacías); si empata con la de arriba, es la de abajo (el encabezado va arriba).
    cands = []
    for i in range(len(ys) - 2):
        a, b, c = ys[i], ys[i + 1], ys[i + 2]
        if not (0.008 * H <= b - a <= 0.06 * H and 0.012 * H <= c - b <= 0.08 * H):
            continue
        senales = celdas_de(b, c)
        if len(senales) >= 4 and any(not v for *_, v in senales):
            cands.append((len(senales), b, a, c, senales))
    for n, b, a, c, senales in sorted(cands, key=lambda x: (-x[0], -x[1])):
        # celdas angostas en los bordes = las nubes de revisión del plano (líneas onduladas), no son canales
        anchos = sorted(xb - xa for xa, xb, *_ in senales)
        tipico = anchos[len(anchos) // 2]
        senales = [x for x in senales if x[1] - x[0] >= 0.6 * tipico]
        fila_sen = [dict(x0=xa, x1=xb, texto=_ocr(pytesseract, crop)) for xa, xb, crop, vacia in senales
                    if not vacia]
        fila_sen = [x for x in fila_sen if re.search(r"[A-Za-zÁÉÍÓÚáéíóúñÑ0-9]{2,}", x["texto"])]
        # tiene que ser texto de verdad (no las letras del marco de la hoja)
        con_texto = sum(1 for x in fila_sen if len(re.findall(r"[A-Za-zÁÉÍÓÚáéíóúñÑ]{3,}", x["texto"])) >= 1)
        if con_texto < max(1, len(fila_sen) // 4):
            continue
        enc = celdas_de(a, b)
        return [[dict(x0=xa, x1=xb, texto=_ocr(pytesseract, crop)) for xa, xb, crop, vacia in enc if not vacia],
                fila_sen]
    return None


def _limpiar_mod(t):
    t = t.upper().replace(" ", "").replace(",", ".").translate(str.maketrans("ZSIÍLOT", "2511101"))
    m = re.match(r"^[A4]?(\d)\.(\d{1,2})$", t)
    return f"A{m.group(1)}.{int(m.group(2))}" if m else None


def _rotulo_modulo(cv2, np, pytesseract, gray):
    """'MODULO A2.3 DE ENTRADAS DIGITALES'. Es solo un control (el módulo sale del orden de las hojas), así que se
    busca primero donde suele estar (DI ~65% de la altura, DO ~50%) y se corta con la primera lectura válida."""
    H, W = gray.shape
    franjas = [0.625, 0.475, 0.65, 0.50, 0.60, 0.45] + [y for y in np.arange(0.40, 0.75, 0.025)]
    vistas = set()
    for y in franjas:
        y = round(float(y), 3)
        if y in vistas:
            continue
        vistas.add(y)
        crop = gray[int(y * H):int((y + 0.06) * H), int(0.15 * W):int(0.85 * W)]
        if (crop < 128).sum() < 500:
            continue
        lecturas = []
        for esc in (0.5, 0.4):
            img = cv2.resize(crop, None, fx=esc, fy=esc, interpolation=cv2.INTER_AREA)
            m = RE_MOD_OCR.search(_ocr(pytesseract, img, psm=7))
            if not m and not lecturas:     # en esta franja no está el rótulo: no vale la pena otra escala
                break
            lecturas.append(_limpiar_mod(m.group(1)) if m else None)
        validas = [x for x in lecturas if x]
        if validas:
            # dos lecturas que no coinciden (3 y 5 se confunden): mejor no afirmar nada
            return (validas[0], {validas[0]: len(validas)}) if len(set(validas)) == 1 else (None, {})
    return None, {}


def _leer_hoja_detalle(pdf, n, libs):
    cv2, np, pytesseract = libs
    gray = _imagen_gris(pdf, n)
    modulo, votos = _rotulo_modulo(cv2, np, pytesseract, gray)
    filas = _tabla_superior(cv2, np, pytesseract, gray)
    out = dict(hoja=n, modulo=modulo, votos=votos, canales=[], aviso="")
    if not filas:
        out["aviso"] = "no se encontró la tabla de señales en la hoja"
        return out
    enc, sen = filas
    for c in sen:
        if not c["texto"]:
            continue
        cx = (c["x0"] + c["x1"]) / 2
        tira = next((e["texto"] for e in enc if e["x0"] - 5 <= cx <= e["x1"] + 5), "")
        out["canales"].append(dict(tira=tira, senal=c["texto"]))
    return out


def _cache_ocr(pdf):
    h = hashlib.md5(_bytes_pdf(pdf) + b"lectura-v7").hexdigest()     # v7: descarta lecturas viejas vacías
    return os.path.join(tempfile.gettempdir(), f"listado_senales_ocr_{h}.json")


def leer_detalle(pdf, textos, libs, modulos, progreso=None, hilos=4):
    hojas = []
    for i, t in enumerate(textos, 1):
        if _es_hoja_resumen(t):
            continue
        m = re.search(r"(ENTRADAS|SALIDAS) DIGITALES", t)
        if m:
            hojas.append((i, "DI" if m.group(1) == "ENTRADAS" else "DO"))
    cache = _cache_ocr(pdf)
    res = None
    if os.path.exists(cache):
        try:
            res = json.load(open(cache, encoding="utf-8"))
            if [r["hoja"] for r in res] != [n for n, _ in hojas]:
                res = None
        except (OSError, ValueError):
            res = None
    if res is None:
        import time
        res, hechas, t0 = [None] * len(hojas), [0], time.time()
        _ERRORES_OCR.update(n=0, ultimo="")

        def una(k):
            r = _leer_hoja_detalle(pdf, hojas[k][0], libs)
            hechas[0] += 1
            if progreso:
                n, total = hechas[0], len(hojas)
                falta = (time.time() - t0) / n * (total - n)
                eta = f"falta ~{int(falta // 60)} min {int(falta % 60):02d} s" if n >= 2 else "calculando tiempo..."
                progreso(f"{os.path.basename(pdf)}: hoja {n} de {total} ({100 * n // total}%) — {eta}")
            return k, r
        with ThreadPoolExecutor(hilos) as ex:
            for k, r in ex.map(una, range(len(hojas))):
                res[k] = r
        if hojas and not any(r["canales"] for r in res):
            raise RuntimeError(
                f"No pude leer ninguna de las {len(hojas)} hojas de ENTRADAS / SALIDAS DIGITALES de "
                f"{os.path.basename(pdf)}, así que no se pueden saber los campos.\n"
                + (f"El lector de texto (Tesseract) dio error {_ERRORES_OCR['n']} veces. Último error:\n"
                   f"{_ERRORES_OCR['ultimo']}" if _ERRORES_OCR["n"] else
                   "Tesseract no dio error pero no encontró la tabla de señales en ninguna hoja."))
        if not _ERRORES_OCR["n"]:                      # con errores de OCR no se guarda: se vuelve a leer
            try:
                json.dump(res, open(cache, "w", encoding="utf-8"), ensure_ascii=False)
            except OSError:
                pass
    res = json.loads(json.dumps(res))
    for r in res:                                       # los avisos se recalculan siempre
        r["aviso"] = "no se encontró la tabla de señales en la hoja" if not r["canales"] else ""
    # módulo de cada hoja: por orden de hojas (más confiable que el OCR del rótulo); el rótulo leído
    # se usa para un módulo que no figura en el resumen (rótulo repetido en el plano) y como control.
    # orden en que aparecen los módulos en las hojas: la mediana de las hojas donde el OCR leyó cada rótulo
    # (un plano puede tener primero los A2.x de 66 kV y después los A1.x de 13,2 kV); los que nunca se leyeron
    # van detrás de su vecino numérico
    pos = {}
    for i, (r, (_, tipo)) in enumerate(zip(res, hojas)):
        if r["modulo"] and modulos.get(r["modulo"]) == tipo:
            pos.setdefault(r["modulo"], []).append(i)
    orden_mod, ultimo = {}, -1.0
    for m in sorted((m for m in modulos if "(" not in m), key=_orden_mod):
        if pos.get(m):
            p = sorted(pos[m])
            ultimo = orden_mod[m] = float(p[len(p) // 2])
        else:
            ultimo = orden_mod[m] = ultimo + 0.01
    lleno, prev = {}, {}
    for r, (_, tipo) in zip(res, hojas):
        leido, r["tipo"] = r["modulo"], tipo
        cap = CAPACIDAD[tipo]
        conocidos = sorted((m for m, t in modulos.items() if t == tipo and "(" not in m),
                           key=lambda m: (orden_mod.get(m, 9e9), _orden_mod(m)))
        p = prev.get(tipo)
        if p and lleno.get(p, 0) < cap:
            esperado = p
        else:
            idx_p = conocidos.index(p) if p in conocidos else -1
            esperado = next((m for m in conocidos[idx_p + 1:] if lleno.get(m, 0) == 0), None) or \
                next((m for m in conocidos if lleno.get(m, 0) < cap), None)
        hueco = bool(leido and leido not in modulos and p and esperado and leido.split(".")[0] ==
                     esperado.split(".")[0] == p.split(".")[0] and _orden_mod(p) < _orden_mod(leido) < _orden_mod(esperado)
                     and lleno.get(p, 0) >= cap)
        if hueco:
            mod, aviso = leido, f"el módulo {leido} no figura en las hojas resumen"
        elif esperado is None:
            mod, aviso = leido, ("" if leido else "no se pudo saber el módulo de esta hoja")
        else:
            mod = esperado
            aviso = "" if leido == esperado or leido not in modulos else \
                f"el rótulo de esta hoja parece decir {leido}, pero por el orden de las hojas es {esperado}: revisar"
        r["aviso"] = "; ".join(x for x in (r.get("aviso"), aviso) if x)
        for c in r["canales"]:
            if mod and lleno.get(mod, 0) >= cap:                   # la hoja sigue en el módulo siguiente
                idx_m = conocidos.index(mod) if mod in conocidos else -1
                nuevo = next((m for m in conocidos[idx_m + 1:] if lleno.get(m, 0) < cap), None) or \
                    next((m for m in conocidos if lleno.get(m, 0) < cap), None)
                r["aviso"] = "; ".join(x for x in (r["aviso"], f"la hoja pasa de {mod} a {nuevo}") if x)
                mod = nuevo
            c["modulo"] = mod
            if mod:
                lleno[mod] = lleno.get(mod, 0) + 1
                c["canal"] = lleno[mod]
            else:
                c["canal"] = None
        prev[tipo] = mod
    return res


# ===========================================================================
# 3. UNIR: detalle manda, resumen corrige OCR y controla
# ===========================================================================
CONF = str.maketrans({"S": "5", "T": "1", "O": "0", "I": "1", "L": "1", "B": "8", "Z": "2", "G": "6"})
PREFIJOS = {"ST", "SB", "SL", "SBT", "TR", "SA", "SG"}
MAPA_LETRA = {"5": "S", "1": "T", "8": "B", "0": "O", "7": "T"}
DIG = str.maketrans({"O": "0", "S": "5", "G": "6", "I": "1", "L": "1", "Z": "2", "B": "8", "Q": "0", "D": "0"})


def arreglar_codigos(t):
    """Códigos de equipo leídos por OCR: 2295111 -> 229ST11, 329SB0O5 -> 329SB05, 329SBTOG -> 329SBT06."""
    def letras(m):
        mid = "".join(MAPA_LETRA.get(ch, ch) for ch in m.group(2).upper())
        if mid in PREFIJOS:
            return m.group(1) + mid + m.group(3)
        for i in range(len(mid)):
            if mid[:i] + mid[i + 1:] in PREFIJOS:
                return m.group(1) + mid[:i] + mid[i + 1:] + m.group(3)
        return m.group(0)

    def numeros(m):
        n = m.group(3).upper().translate(DIG)
        if len(n) == 3 and n[0] == n[1]:              # letra leída dos veces: 0O5 -> 05
            n = n[1:]
        elif len(n) == 3 and n[1] == n[2]:            # OS5 -> 055 -> 05, O6G -> 066 -> 06
            n = n[:2]
        return m.group(1) + m.group(2) + n if len(n) == 2 and n.isdigit() else m.group(0)
    t = re.sub(r"(\d)\s*[kK][kK]?\s*[vV]\b", r"\1KV", t or "")             # 66kKV -> 66KV
    def celda(m):                                                      # CELDA AO1 / AOG / A0O1 -> A01 / A06 / A01
        n = m.group(2).upper().translate(DIG)
        if len(n) == 3 and n[0] == "0" and n[1] == "0":
            n = n[1:]
        return m.group(1) + "A" + n
    t = re.sub(r"\b(CELDA\s*\(?)A([0-9OQSGIZBD]{2,3})\b", celda, t, flags=re.I)
    t = re.sub(r"\b(\d29)([A-Z0-9]{2,4})(\d{2})\b", letras, t)
    return re.sub(r"\b(\d29)(SBT|SB|ST|SL|SA|TR)([0-9OSGILZBQD]{2,3})\b", numeros, t, flags=re.I)


def _conf(t):
    return re.sub(r"[^A-Z0-9]", "", norm(t).upper()).translate(CONF)


RE_SUFIJO = re.compile(r"\s*\(?\b(?:[CT]\d{1,2}|CELDA\s+A?\d{1,2})\)?\s*$", re.I)


def sin_sufijo(t):
    """'Interruptor Abierto (C1)' / 'Interruptor Apertura T1' -> sin el campo al final (la hoja resumen lo agrega)."""
    return RE_SUFIJO.sub("", t or "")


def norm_ctl(t):
    """Para comparar detalle con resumen sin marcar diferencias que no importan
    ('Interruptor Local' = 'Interruptor en Local (C1)', 'Reserva Equipada' = 'Reserva')."""
    n = norm(sin_sufijo(t))
    n = " ".join(w for w in n.split() if w not in ("en", "de", "del", "la", "el"))
    return "reserva" if n.startswith("reserva") and len(n.split()) <= 2 else n


def _mejor(texto, vocab):
    """Texto real (hoja resumen) que corresponde a lo leído por OCR. Solo si coinciden todos los números."""
    c = _conf(texto)
    for v in vocab:
        if _conf(v) == c:
            return v, 1.0
    for v in vocab:                                  # el resumen agrega el campo al final: "(C1)"
        if sin_sufijo(v) != v and _conf(sin_sufijo(v)) == c:
            return sin_sufijo(v), 1.0
    cc = re.sub(r"[^A-Z0-9]", "", norm_ctl(texto).upper()).translate(CONF)
    for v in vocab:                                  # misma señal con otras palabras de relleno ('en', 'Equipada')
        if re.sub(r"[^A-Z0-9]", "", norm_ctl(v).upper()).translate(CONF) == cc:
            return texto, 1.0
    sc = " ".join(w for w in norm_ctl(texto).split() if not re.search(r"\d", w))
    for v in vocab:                                  # el resumen no nombra el equipo: 'PAT Abierta (C2)'
        nv = norm_ctl(v)
        if not re.search(r"\d", nv) and nv == sc and sc:
            return texto, 1.0
    dig = re.findall(r"\d+", norm(texto))
    best, r = None, 0.0
    for v in vocab:
        if re.findall(r"\d+", norm(v)) != dig:
            continue
        q = difflib.SequenceMatcher(None, norm(texto), norm(v)).ratio()
        if q > r:
            best, r = v, q
    return best, r


NOTA = "Nota: "            # observación informativa: el plano tiene una diferencia pero la fila es confiable


def amarilla(obs):
    """Va en amarillo solo si alguna observación no es una nota (o sea, hay que decidir o mirar esa fila)."""
    return any(p and not p.startswith(NOTA) for p in (obs or "").split("; "))


PALABRAS_BASE = set("""abierto abierta cerrado cerrada interruptor seccionador secci seccio tierra barra linea
transf transferencia local remoto alarma disparo falta fuerza motriz tension comando resorte descargado carga
calefaccion presion baja bloqueo discrepancia polos puerta prot ppal proteccion falla interna general gral
trafo transformador buchholtz buchholz nivel aceite temperatura imagen termica cuba valvula sobrepresion
reserva equipada extraido insertado fusible quemado pat cbc limite inferior superior tap subir bajar
apertura cierre celda paralelo automatico manual alimentacion rele reles servicios auxiliares cargador
baterias bateria rectificador tablero mando gabinete tapa ventilacion ventiladores emergencia""".split())


def _palabras(t):
    return [w for w in re.split(r"[^a-z0-9]+", norm(t)) if w]


RE_COD_OK = re.compile(r"^(\d{5}|\d29[a-z]{1,3}\d{2}|[a-z]{0,3}\d{1,2}|\d{1,3}(kv|v|vcc|vca)?|[a-z]\d\.\d{1,2})$")


def _limpio(texto, vocab_pal):
    """Texto de OCR 'limpio': todas sus palabras son conocidas (del resumen o del vocabulario eléctrico)
    y los códigos tienen forma de código. Si es así, no hace falta marcarlo para revisar."""
    for w in _palabras(texto):
        if re.search(r"\d", w):
            if not RE_COD_OK.match(w):
                return False
        elif len(w) >= 3 and w not in vocab_pal and w not in PALABRAS_BASE:
            return False
    return True


def _num_campo(t):
    """Números de campo que nombra un texto: 35205 -> 05, 329SL05 -> 05, CELDA A05 -> 05."""
    n = norm(t)
    out = {m[-2:] for m in re.findall(r"\b\d{5}\b", n)}
    out |= set(re.findall(r"\b\d29[a-z]{1,3}(\d{2})\b", n))
    out |= {x.zfill(2)[-2:] for x in re.findall(r"\bcelda\s*\(?a?(\d{1,2})\b", n)}
    return out


def _coherente(senal, tira):
    """La señal nombra el mismo campo que el encabezado de su tira (o no nombra ninguno)."""
    a, b = _num_campo(senal), _num_campo(tira)
    return not a or (bool(b) and a <= b)


def leer_un_funcional(pdf, libs, progreso=None):
    avisar = progreso or (lambda t: None)
    avisar(f"{os.path.basename(pdf)}: leyendo hojas resumen...")
    textos = _textos_hojas(pdf)
    resumen, avisos = leer_resumen(pdf, textos)
    modulos = {c["modulo"]: c["tipo"] for c in resumen}
    vocab = sorted({c["senal"] for c in resumen})
    vocab_pal = {w for v in vocab for w in _palabras(v)}
    detalle = leer_detalle(pdf, textos, libs, modulos, progreso)
    seccion, actual = {}, None                       # nivel de cada hoja según la última hoja PORTADA
    for i, t in enumerate(textos, 1):
        if "PORTADA" in t:
            actual = _kv_txt(t)
        seccion[i] = actual
    if not detalle and not resumen:
        raise ValueError(f"{os.path.basename(pdf)}: no encontré hojas de entradas/salidas digitales ni listado "
                         f"de módulos. ¿Es un esquema funcional?")
    filas = []
    for h in detalle:
        for k, c in enumerate(h["canales"]):
            ocr = arreglar_codigos(c["senal"])
            senal, q = _mejor(ocr, vocab)
            obs = []
            if senal is None or q < UMBRAL_TEXTO:
                senal = ocr
                if norm(ocr) != "reserva":
                    texto_ocr = "texto leído por OCR (no se pudo verificar con la hoja resumen): revisar"
                    tira_ok = _coherente(ocr, arreglar_codigos(c["tira"]))
                    obs.append(NOTA + texto_ocr if _limpio(ocr, vocab_pal) and tira_ok else texto_ocr)
            if h["aviso"] and k == 0:
                for a in h["aviso"].split("; "):        # el rótulo distinto se resuelve por el orden de hojas
                    obs.append(NOTA + a if "parece decir" in a else a)
            if not c.get("modulo"):
                obs.append("sin módulo")
            filas.append(dict(pdf=pdf, modulo=c.get("modulo"), tipo=h["tipo"], canal=c.get("canal"),
                              senal=senal_presentable(senal), tira=arreglar_codigos(c["tira"]).strip(),
                              hoja=h["hoja"], _obs=obs, orden=len(filas), kv_seccion=seccion.get(h["hoja"])))
    # control contra el resumen, módulo por módulo como secuencias
    por_mod = {}
    for c in resumen:
        por_mod.setdefault(c["modulo"], []).append(c["senal"])
    det = {}
    for f in filas:
        det.setdefault(f["modulo"], []).append(f)
    sin_cod = lambda x: " ".join(w for w in x.split() if not re.search(r"\d", w))
    codigos = lambda x: [w for w in x.split() if re.search(r"\d", w)]
    es_res = lambda x: norm_ctl(x).startswith("reserva")
    descuadre = {mod: True for mod, fs in det.items() if mod and por_mod.get(mod) is not None and
                 sum(1 for f in fs if not es_res(f["senal"])) != sum(1 for x in por_mod[mod] if not es_res(x))}
    for mod, fs in det.items():
        res = por_mod.get(mod)
        if res is None:
            continue
        fs = sorted(fs, key=lambda f: f["canal"] or 0)
        af, bf = [norm_ctl(f["senal"]) for f in fs], [norm_ctl(x) for x in res]
        # se alinea sin los códigos de equipo (la hoja resumen a veces no los pone: 'PAT Abierta (C2)');
        # después, donde los dos tienen código, se controla que sea el mismo
        a, b = [sin_cod(x) for x in af], [sin_cod(x) for x in bf]
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            if op == "equal":
                for k in range(i2 - i1):
                    ca, cb = codigos(af[i1 + k]), codigos(bf[j1 + k])
                    if ca and cb and ca != cb:
                        f = fs[i1 + k]
                        texto = f"la hoja resumen dice: {senal_presentable(res[j1 + k])}"
                        f["_obs"].append(NOTA + texto if _coherente(f["senal"], f["tira"]) else texto)
                continue
            for f in fs[i1:i2]:
                k = (f["canal"] or 0) - 1
                otro = res[k] if 0 <= k < len(res) else "(no tiene ese canal)"
                if sin_cod(norm_ctl(otro)) == sin_cod(norm_ctl(f["senal"])):
                    continue
                texto = f"la hoja resumen dice: {senal_presentable(otro)}"
                det_reserva = es_res(f["senal"])
                res_vacio = otro == "(no tiene ese canal)" or es_res(otro)
                # amarillo solo si puede faltar una señal (detalle Reserva y el resumen tiene algo) o si lo
                # leído no es confiable; si el detalle es claro y coherente con su tira, manda el detalle.
                # Si el módulo entero no cuadra con el resumen, eso ya es UN aviso (en su primer canal).
                if res_vacio or descuadre.get(mod) or (not det_reserva and _limpio(f["senal"], vocab_pal)
                                                       and _coherente(f["senal"], f["tira"])):
                    texto = NOTA + texto
                f["_obs"].append(texto)
    # control por módulo: cantidad de señales (sin reservas) en el detalle y en el resumen
    for mod, fs in det.items():
        res = por_mod.get(mod)
        if res is None or not mod:
            continue
        n_det = sum(1 for f in fs if norm_ctl(f["senal"]) != "reserva")
        n_res = sum(1 for x in res if norm_ctl(x) != "reserva")
        if n_det != n_res:
            avisos.append(f"Módulo {mod}: {n_det} señales en las hojas de detalle y {n_res} en la hoja resumen. "
                          f"El plano se contradice: revisar cuál es el correcto (se usó el detalle).")
            primero = min(fs, key=lambda f: f["canal"] or 0)
            primero["_obs"].append(f"el módulo {mod} no coincide con la hoja resumen ({n_det} señales en el "
                                   f"detalle, {n_res} en el resumen)")
    # si no hay hojas de detalle de un módulo, se usa el resumen
    vistos = {(f["modulo"], f["canal"]) for f in filas}
    for c in resumen:
        if "(" in c["modulo"] or (c["modulo"], c["canal"]) in vistos:
            continue
        filas.append(dict(pdf=pdf, modulo=c["modulo"], tipo=c["tipo"], canal=c["canal"],
                          senal=senal_presentable(c["senal"]), tira="", hoja=c["hoja"], orden=len(filas) + 10000,
                          _obs=[(NOTA if norm_ctl(c["senal"]).startswith("reserva") else "")
                                + "solo en la hoja resumen (no tiene hoja de detalle)"]))
    for f in filas:
        f["obs"] = "; ".join(f.pop("_obs"))
    return dict(pdf=pdf, filas=filas, avisos=avisos)


def leer_funcionales(pdfs, libs, progreso=None):
    return [leer_un_funcional(p, libs, progreso) for p in pdfs]


# ===========================================================================
# 4. CAMPOS: a qué campo (equipo) pertenece cada canal
# ===========================================================================
RE_KV = re.compile(r"(500|220|132|66|33|13[.,]2)\s*K[Kk]?[Vv]", re.I)     # solo tensiones que existen: '166KV' -> 66


def _kv_txt(t):
    m = RE_KV.search(t or "")
    if not m:
        return None
    v = m.group(1).replace(".", ",")
    return {"13,2": "13,2", "132": "132", "66": "66", "33": "33", "13": "13,2"}.get(v, v)


def kv_tag(kv):
    return {"13,2": "13_2kV"}.get(kv, f"{kv}kV")


def kv_modulo(kv):
    return kv_tag(kv).upper()


def _num_trafo(t):
    """Número de transformador en una tira ('TRAFO 04', 'Comando T1-66KV', 'T166KV' leído sin el guión).
    Un número seguido de KV es una tensión, no el número de trafo."""
    t = t.upper()
    m = re.search(r"\bT(\d{1,2}?)[-—\s]*(?:500|220|132|66|33|13[,.]2)\s*KV", t)
    if m and m.group(1):
        return int(m.group(1))
    m = re.search(r"\bTRAFO\s*0?(\d+)\b(?!\s*[,.]?\d*\s*KV)|\bT\s*0?(\d+)\b(?!\s*[,.]?\d*\s*KV)|"
                  r"TRANSFORMADOR\s+T\s*0?(\d+)\b(?!\s*[,.]?\d*\s*KV)", t)
    return int(next(g for g in m.groups() if g)) if m else None


def _titulo(t):
    chicas = {"DE", "DEL", "LA", "LAS", "LOS", "Y", "EL"}
    out = []
    for i, w in enumerate(t.split()):
        if w.upper() in chicas and i:
            out.append(w.lower())
        elif re.search(r"\d", w) or w in ("SACA", "NALF", "AT", "MT", "BT", "CBC", "RBC"):
            out.append(w)
        else:
            out.append(w.capitalize())
    return " ".join(out)


def sugerir_nombre(tira, n_trafo=None):
    """Encabezado del interruptor/celda en el plano -> nombre corto del campo."""
    t = re.sub(r"\s+", " ", (tira or "").upper()).strip()
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode()
    if n_trafo:
        return f"TR{n_trafo}"
    m = re.search(r"CELDA\s*\(?A?\d+\)?\s*(.*)", t)
    if m:
        resto = m.group(1).strip()
        mt = re.search(r"\(?\bT\s*(\d+)\b", resto)
        if mt and re.search(r"13[,.]2|KV", resto):
            return f"TR{int(mt.group(1))}"
        mp = re.search(r"\(([^)]+)\)", resto)
        if mp:                                       # 'CELDA A14 15214 13,2KV (RESERVA)' -> Reserva
            resto = mp.group(1)
        resto = re.sub(r"[()]", " ", resto).strip()
        if not resto:
            mc = re.search(r"CELDA\s*\(?(A\d+)", t)
            return f"Celda {mc.group(1)}" if mc else "Celda"
        return _titulo(re.sub(r"\s+", " ", resto.replace(".", " ")))
    m = re.search(r"\bLAT\s+[\d.,]+\s*KV\s+(.*)", t)
    if m:
        resto = re.sub(r"[()]", " ", m.group(1)).strip()
        return _titulo(resto) if resto else "Linea"
    m = re.search(r"\(([^)]+)\)", t)
    if m:
        return _titulo(m.group(1))
    return ""


class Campos:
    """Asigna un campo a cada canal y guarda los datos de cada campo: clave = (dígito de nivel, número)."""

    def __init__(self):
        self.info = {}          # clave -> dict(kv, tira, interruptor, trafo, pdf)
        self.trafo = {}         # (kv, n) -> clave

    def _alta(self, clave, kv=None, tira=None, interruptor=None):
        d = self.info.setdefault(clave, dict(kv=None, tira="", interruptor=None, trafo=None))
        if kv and not d["kv"]:
            d["kv"] = kv
        if tira and not d["tira"]:
            d["tira"] = tira
        if interruptor and not d["interruptor"]:
            d["interruptor"] = interruptor
        return clave

    def _interruptor_ajeno(self, senal, clave):
        """Solo interruptores: su número sí es el del campo (el de un seccionador no siempre)."""
        for m in re.finditer(r"\b([1-3])52(\d\d)\b", (senal or "").upper()):
            k2 = (self.cod_kv.get((m.group(1), m.group(2))), m.group(2))
            if k2 != clave and k2 in self.info:
                return f"la señal menciona {m.group(0)}, que es de otro campo"
        return ""

    @staticmethod
    def _parecido(a, tira):
        b = re.sub(r"CELDA\s*\(?A?\d+\)?", "", (tira or "").upper())
        return difflib.SequenceMatcher(None, norm(a), norm(b)).ratio()

    def _celda_por_orden(self, t, kv, anterior):
        """Comando 'Celda ?' con el número ilegible: la celda siguiente a la anterior, si el nombre se parece."""
        texto = re.sub(r".*CELDA\s*\S*\s*", "", t)
        celdas = sorted(k for k, d in self.info.items() if k[0] == kv and d["tira"].upper().startswith("CELDA"))
        siguientes = [k for k in celdas if anterior is None or k[1] > anterior[1]]
        for k in siguientes[:3]:
            if self._parecido(texto, self.info[k]["tira"]) >= 0.4:
                return k
        cand = [(self._parecido(texto, self.info[k]["tira"]), k) for k in celdas]
        return max(cand)[1] if cand and max(cand)[0] > 0.6 else None

    def asignar(self, lecturas):
        """Clave de campo = (nivel, número): 25201 de 66 kV y la Celda 1 de 13,2 kV no se mezclan aunque estén
        en el mismo PDF. Nivel de cada canal: el de la tira; si no, el del equipo (329SB14 -> el nivel del 35214);
        si no, el de la sección del PDF (hoja PORTADA 13,2KV); si no, el más común del PDF."""
        self.cod_kv = {}                                 # (dígito, número) del interruptor -> nivel
        for lec in lecturas:
            filas = sorted(lec["filas"], key=lambda f: f["orden"])
            kvs = Counter(_kv_txt(f["tira"]) for f in filas if _kv_txt(f["tira"]))
            kv_pdf = kvs.most_common(1)[0][0] if kvs else None
            lec["kv"], cur, ult_tira, ult_obs = kv_pdf, {}, {}, {}
            for f in filas:
                if "solo en la hoja resumen" in f["obs"]:
                    continue                                # se asignan al final, por vecindad en el módulo
                t = (f["tira"] or "").upper()
                kv_t = _kv_txt(t)
                kv_def = kv_t or f.get("kv_seccion") or kv_pdf
                clave, obs = None, ""
                if t and ult_tira.get(f["tipo"]) == t:      # misma tira que el canal anterior: mismo campo
                    clave = cur[f["tipo"]]
                    if ult_obs.get(f["tipo"]):
                        f["obs"] = "; ".join(x for x in (f["obs"], ult_obs[f["tipo"]]) if x)
                    f["campo"] = clave
                    otro = self._interruptor_ajeno(f["senal"], clave)
                    if otro:
                        f["obs"] = "; ".join(x for x in (f["obs"], otro) if x)
                    continue
                m_int = re.search(r"\b([1-3])52(\d\d)\b", t)
                m_sec = re.search(r"\b([1-3])29[A-Z]{1,3}(\d\d)\b", t)
                m_cel = re.search(r"CELDA\s*\(?A?0?(\d+)\b\)?", t)
                n_tr = _num_trafo(t) if re.search(r"TRAFO|TRANSFORMADOR|COMANDO", t) else None
                if m_int:
                    cod = (m_int.group(1), m_int.group(2))
                    kv = kv_t or self.cod_kv.get(cod) or kv_def
                    self.cod_kv.setdefault(cod, kv)
                    clave = self._alta((kv, cod[1]), kv, f["tira"] if t.startswith(("INTERRUPTOR", "CELDA")) else None,
                                       m_int.group(0))
                    if n_tr and t.startswith("INTERRUPTOR"):
                        self.trafo.setdefault((kv, n_tr), clave)
                        self.info[clave]["trafo"] = self.info[clave]["trafo"] or n_tr
                elif m_sec:
                    # Seccionadores: van al campo que viene en el orden de las hojas (el número del seccionador no
                    # siempre es el del campo: en La Paz 229B01 / 229B02 son las barras 1 y 2 del mismo campo).
                    cod = (m_sec.group(1), m_sec.group(2))
                    kv = self.cod_kv.get(cod) or kv_def
                    anterior = cur.get(f["tipo"]) or cur.get("DI")
                    if anterior and anterior[0] == kv:
                        clave = anterior
                    else:
                        clave = (kv, cod[1])
                        if clave not in self.info:
                            self._alta(clave, kv)
                    m_s = re.search(r"\b([1-3])29[A-Z]{1,3}(\d\d)\b", f["senal"].upper())
                    if m_s and m_s.group(0) != m_sec.group(0) and \
                            re.sub(r"\D", "", m_s.group(0)) != re.sub(r"\D", "", m_sec.group(0)):
                        obs = (f"el encabezado dice {m_sec.group(0)} y la señal {m_s.group(0)}: se dejó en el "
                               f"campo que venía en el orden de las hojas (revisar)")
                elif "CELDA" in t and not m_cel and not t.startswith("CELDA"):
                    # comando de celda con el número ilegible: se busca por orden y nombre
                    clave = self._celda_por_orden(t, kv_def, cur.get(f["tipo"]))
                    if clave:
                        obs = (f"número de celda ilegible en «{f['tira']}»: se asignó a {self.info[clave]['tira']} "
                               f"(la que sigue en orden y con nombre parecido)")
                elif m_cel:
                    nn = f"{int(m_cel.group(1)):02d}"
                    clave = (kv_def, nn)
                    if t.startswith("CELDA"):
                        self._alta(clave, kv_def, f["tira"])
                    elif clave not in self.info:          # comando de una celda que no tiene entradas
                        texto = re.sub(r".*CELDA\s*\(?A?\d+\)?\s*", "", t)
                        cand = [(self._parecido(texto, d["tira"]), k)
                                for k, d in self.info.items() if k[0] == kv_def and d["tira"]]
                        if cand and max(cand)[0] > 0.5:
                            clave = max(cand)[1]
                            obs = (f"el comando dice Celda {int(nn)} pero no hay entradas de esa celda: "
                                   f"por el nombre se asignó a {self.info[clave]['tira']}")
                        else:
                            self._alta(clave, kv_def)
                            obs = f"el comando dice Celda {int(nn)} y no hay entradas de esa celda"
                    elif not t.startswith("CELDA"):         # control: el nombre del comando y el de la celda
                        texto = re.sub(r".*CELDA\s*\(?A?\d+\)?\s*", "", t)
                        if texto and self.info[clave]["tira"] and self._parecido(texto, self.info[clave]["tira"]) < 0.3:
                            obs = (f"el comando dice Celda {int(nn)} pero el nombre no se parece a "
                                   f"{self.info[clave]['tira']}: revisar")
                elif n_tr:
                    k = (kv_def, n_tr)
                    if k in self.trafo:
                        clave = self.trafo[k]
                    elif t.startswith("TRANSFORMADOR") and cur.get("DI"):
                        clave = cur["DI"]
                        self.trafo[k] = clave
                        self.info[clave]["trafo"] = self.info[clave]["trafo"] or n_tr
                    elif "COMANDO" in t:
                        # comando de un trafo que no tiene número en sus entradas: el trafo sin número de ese nivel
                        # (en orden de páginas), o el campo de entradas que venía
                        sin_num = [c for c, d in self.info.items() if c[0] == kv_def and not d["trafo"]
                                   and re.search(r"TRAFO|TRANSFORMADOR", d["tira"].upper())]
                        clave = sin_num[0] if sin_num else (cur.get("DI") if cur.get("DI", ("",))[0] == kv_def
                                                            else None)
                        if clave:
                            self.trafo[k] = clave
                            self.info[clave]["trafo"] = n_tr
                if clave is None:
                    clave = cur.get(f["tipo"]) or cur.get("DI") or cur.get("DO")
                if clave is None:
                    clave = self._alta(("?", "00"), kv_def, "SIN CAMPO")
                    obs = "no se pudo saber el campo"
                # control: la señal nombra el interruptor de otro campo
                if "el encabezado dice" not in obs:
                    obs = "; ".join(x for x in (obs, self._interruptor_ajeno(f["senal"], clave)) if x)
                f["campo"] = clave
                if obs:
                    f["obs"] = "; ".join(x for x in (f["obs"], obs) if x)
                cur[f["tipo"]] = clave
                ult_tira[f["tipo"]], ult_obs[f["tipo"]] = t, (obs if "la señal menciona" not in obs else "")
            # canales que solo están en la hoja resumen: el campo del canal vecino del mismo módulo
            por_mod = {}
            for f in filas:
                if f.get("campo"):
                    por_mod.setdefault(f["modulo"], {})[f["canal"]] = f["campo"]
            for f in filas:
                if f.get("campo"):
                    continue
                vec = por_mod.get(f["modulo"], {})
                cerca = sorted(vec, key=lambda c: (abs(c - (f["canal"] or 0)), c))
                f["campo"] = vec[cerca[0]] if cerca else (cur.get(f["tipo"]) or
                                                          self._alta(("?", "00"), kv_pdf, "SIN CAMPO"))
        for clave, d in self.info.items():
            d["sugerido"] = sugerir_nombre(d["tira"], d["trafo"]) or (f"Campo {clave[1]}" if clave[1] != "00"
                                                                      else "Sin campo")
            d["nombre"] = d["sugerido"]
        return self

    # --- tabla editable CAMPOS ---
    def cargar(self, ruta):
        """Lee los nombres que el usuario corrigió en CAMPOS (columna NOMBRE A USAR)."""
        if not ruta or not os.path.exists(ruta):
            return 0
        import openpyxl
        wb = openpyxl.load_workbook(ruta, data_only=True)
        ws = wb["CAMPOS"] if "CAMPOS" in wb.sheetnames else wb.active
        n = 0
        for r in ws.iter_rows(min_row=2, values_only=True):
            if not r or r[0] is None:
                continue
            clave = (str(r[0]).split("-")[0].strip(), str(r[0]).split("-")[-1].strip())
            if clave in self.info and r[6]:
                nombre = str(r[6]).strip()
                if nombre and nombre != str(r[5] or "").strip() and nombre != self.info[clave]["nombre"]:
                    self.info[clave]["nombre"] = nombre
                    n += 1
        return n

    def nombre(self, clave):
        return self.info[clave]["nombre"]

    def kv(self, clave):
        return self.info[clave]["kv"] or "?"


# ===========================================================================
# 5. MODO RTAC
# ===========================================================================
ESTADO = re.compile(r"_(en_)?(Abiert[oa]|Cerrad[oa])$")
NO_ESTADO = re.compile(r"Puerta|Valvula|Tapa|Gabinete", re.I)         # alarmas, no posición de un equipo


PESO_KV = {"500": -2, "220": -1, "132": 0, "66": 1, "33": 2, "13,2": 3}


def _orden_niveles(lecturas):
    return sorted(lecturas, key=lambda l: PESO_KV.get(l.get("kv"), 9))


def _titulo_hoja(t):
    return re.sub(r"[\[\]:*?/\\]", "", t)[:31] or "Hoja"


def clave_fila(f):
    """Identifica un canal entre corridas: funcional · DI/DO · módulo · canal."""
    return f"{os.path.basename(f['pdf'])}|{f['tipo']}|{f.get('modulo') or '?'}|{f.get('canal') or 0}"


def armar_rtac(lecturas, campos, offset_di=OFFSET_INICIAL, offset_do=OFFSET_INICIAL, salto=SALTO_CAMPO,
               ajustes=None):
    """Devuelve dict con filas DI/DO (con nombres y offsets), módulos, DNP y avisos.
    ajustes: {clave_fila: {"ok": True, "senal": "Nombre_a_mano"}} (lo marcado a mano en la ventana)."""
    ajustes = ajustes or {}
    filas = []
    for lec in _orden_niveles(lecturas):
        for f in lec["filas"]:
            filas.append(dict(f, nivel_pdf=lec["kv"]))
    # nombre de campo único por nivel
    usados = Counter()
    pref = {}
    for clave, d in campos.info.items():
        base = limpiar(d["nombre"]) or f"Campo_{clave[1]}"
        k = (base.lower(), d["kv"])
        usados[k] += 1
        pref[clave] = base if usados[k] == 1 else f"{base}_{clave[1]}"
    for f in filas:
        c = f["campo"]
        f["kv"] = campos.kv(c)
        f["prefijo"] = f"{pref[c]}_{kv_tag(f['kv'])}"
        f["tag_list"] = f"{pref[c]}_{c[1]}"
        f["campo_txt"] = f"{campos.nombre(c)} {c[1]} {f['kv']}kV"
    # módulos: nivel = el más común de sus canales
    mods = {}
    for f in filas:
        if f["modulo"]:
            mods.setdefault((f["pdf"], f["modulo"]), dict(tipo=f["tipo"], kvs=Counter(), pdf=f["pdf"]))["kvs"][f["kv"]] += 1
    nombres_mod = {}
    for (pdf, mod), d in mods.items():
        kv = d["kvs"].most_common(1)[0][0]
        rack, slot = mod[1:].split(".")
        tp = "24DI" if d["tipo"] == "DI" else "16DO"
        nombres_mod[(pdf, mod)] = f"SEL_{tp}_{rack}_{slot}_{kv_modulo(kv)}_ECAT"
        d["kv"], d["nombre"] = kv, nombres_mod[(pdf, mod)]
    for f in filas:
        if f["modulo"] and (f["pdf"], f["modulo"]) in mods:
            f["kv_modulo"] = mods[(f["pdf"], f["modulo"])]["kv"]
    rep = [n for n, k in Counter(nombres_mod.values()).items() if k > 1]
    avisos = [f"Nombre de módulo repetido entre funcionales: {n} (revisar)" for n in rep]
    pdf_idx = {lec["pdf"]: i for i, lec in enumerate(_orden_niveles(lecturas))}
    salida = {"DI": [], "DO": []}
    for tipo in ("DI", "DO"):
        fs = sorted((f for f in filas if f["tipo"] == tipo),
                    key=lambda f: (PESO_KV.get(f.get("kv_modulo", f["kv"]), 9), pdf_idx[f["pdf"]],
                                   _orden_mod(f["modulo"]), f["canal"] or 0))
        salida[tipo] = fs
    # nombres de señal y reservas
    reservas = Counter()
    for tipo in ("DI", "DO"):
        usados_n = Counter()
        for f in salida[tipo]:
            a_mano = limpiar((ajustes.get(clave_fila(f)) or {}).get("senal"))
            if a_mano:                                   # nombre puesto a mano en la ventana
                sen = a_mano
                f["reserva"] = sen.lower().startswith("reserva")
                f["nombre_a_mano"] = True
            elif norm(f["senal"]).startswith("reserva") and len(norm(f["senal"]).split()) <= 2 or not f["senal"]:
                reservas[f["campo"]] += 1
                sen = f"Reserva_{reservas[f['campo']]}"
                f["reserva"] = True
            else:
                sen = nombre_senal(f["senal"])
                f["reserva"] = False
            nombre = f"{f['prefijo']}_{sen}"
            usados_n[nombre] += 1
            if usados_n[nombre] > 1:
                f["obs"] = "; ".join(x for x in (f["obs"], "nombre repetido en el campo: se le agregó un número") if x)
                sen = f"{sen}_{usados_n[nombre]}"
                nombre = f"{f['prefijo']}_{sen}"
            f["sen_tag"], f["nombre"] = sen, nombre
            f["tag"] = f"{sen}_{kv_tag(f['kv'])}"
            f["modulo_rtac"] = nombres_mod.get((f["pdf"], f["modulo"]), "?")
            f["punto"] = f"{nombre}_{tipo}{f['canal']}" if f["canal"] else nombre
    # offsets: mismo campo +1, campo nuevo = último + salto
    for tipo, ini in (("DI", offset_di), ("DO", offset_do)):
        off, ult = None, None
        for f in salida[tipo]:
            off = ini if off is None else (off + 1 if f["campo"] == ult else off + salto)
            ult, f["offset"] = f["campo"], off
    # DNP: BO = un punto por equipo con el offset del DI "Abierto"
    di_por_nombre = {f["nombre"]: f for f in salida["DI"]}
    bo, vistos = [], set()
    for f in salida["DO"]:
        s = f["sen_tag"]
        if re.match(r"Interruptor_(Apertura|Cierre)(_\d+)?$", s, re.I) or re.match(r"(Subir|Bajar)_TAP", s, re.I):
            es_tap = "TAP" in s.upper()
            nombre = f"{f['prefijo']}_{'TAP_Subir_Bajar' if es_tap else 'Interruptor_Abrir_Cerrar'}"
            if nombre in vistos:
                continue
            vistos.add(nombre)
            pre = f["prefijo"] + "_"
            del_campo = [d for d in salida["DI"] if d["campo"] == f["campo"]]
            if es_tap:
                cands = [d for d in del_campo if re.search(r"CBC_Limite_Inferior$", d["nombre"], re.I)]
                regla = "CBC Límite Inferior"
            else:
                cands = [d for d in del_campo if re.match(re.escape(pre) + r"Interruptor(_\d+)?_(en_)?Abierto$",
                                                          d["nombre"])]
                regla = "Interruptor Abierto"
                if not cands:
                    cands = [d for d in del_campo if re.search(r"_Abiert[oa]$", d["nombre"])]
                    regla = "primer DI 'Abierto' del campo (no hay 'Interruptor ... Abierto')"
            obs = "" if regla in ("Interruptor Abierto", "CBC Límite Inferior") else f"REVISAR: se usó {regla}"
            if not cands:
                bo.append(dict(nombre=nombre, offset=None, origen="", obs="REVISAR: no hay DI para tomar el offset",
                               tap=es_tap, prefijo=f["prefijo"], tag_list=f["tag_list"], kv=f["kv"]))
                continue
            bo.append(dict(nombre=nombre, offset=cands[0]["offset"], origen=cands[0]["nombre"], obs=obs,
                           tap=es_tap, prefijo=f["prefijo"], tag_list=f["tag_list"], kv=f["kv"]))
    rep_off = [o for o, k in Counter(b["offset"] for b in bo if b["offset"] is not None).items() if k > 1]
    for b in bo:
        if b["offset"] in rep_off:
            b["obs"] = "; ".join(x for x in (b["obs"], "REVISAR: offset repetido con otro BO") if x)
    bo.sort(key=lambda b: (b["offset"] is None, b["offset"] or 0))
    # DPS: pares Abierto/Cerrado del mismo equipo
    dps = []
    por_tl = {}
    for f in salida["DI"]:
        if f["reserva"]:
            continue
        m = ESTADO.search(f["sen_tag"])
        if m and not NO_ESTADO.search(f["sen_tag"]):
            base = f["sen_tag"][:m.start()]
            k = (f["tag_list"], base, f["kv"])
            por_tl.setdefault(k, {})["A" if m.group(2).startswith("Abiert") else "C"] = f
    for (tl, base, kv), d in por_tl.items():
        if "A" in d and "C" in d:
            dps.append(dict(tag_list=tl, tag=f"{base}_{kv_tag(kv)}", abierto=d["A"]["tag"], cerrado=d["C"]["tag"],
                            orden=d["A"]["offset"]))
    dps.sort(key=lambda x: x["orden"])
    res = dict(DI=salida["DI"], DO=salida["DO"], modulos=mods, BO=bo, DPS=dps, avisos=avisos)
    res["controles"] = controles_coherencia(res, por_tl)
    # lo revisado a mano deja de ir en amarillo (queda anotado, como nota)
    for tipo in ("DI", "DO"):
        for f in salida[tipo]:
            aj = ajustes.get(clave_fila(f)) or {}
            f["revisado"] = bool(aj.get("ok") or f.get("nombre_a_mano"))
            if not f["revisado"]:
                continue
            partes = [p for p in (f["obs"] or "").split("; ") if p]
            avisos_f = [p for p in partes if not p.startswith(NOTA)]
            notas = [p for p in partes if p.startswith(NOTA)]
            que = "nombre puesto a mano" if f.get("nombre_a_mano") else "marcado como bien"
            f["obs"] = "; ".join([NOTA + f"revisado a mano ✓ ({que})" + (f" — antes: {' / '.join(avisos_f)}"
                                                                         if avisos_f else "")] + notas)
    return res


ROJO, AMARILLO, INFO = "1 - DECIDIR", "2 - MIRAR", "3 - INFO"


def _donde(fs):
    """'EF-1007.pdf · A3.9 DO1-DO16 · hoja 51, 60' a partir de varias filas."""
    if not fs:
        return ""
    partes = []
    for (pdf, mod), grupo in sorted(_agrupar(fs, lambda f: (f["pdf"], f["modulo"])).items(),
                                    key=lambda kv: (kv[0][0], _orden_mod(kv[0][1]))):
        chs = sorted(f["canal"] for f in grupo if f["canal"])
        tipo = grupo[0]["tipo"]
        rango = f"{tipo}{chs[0]}" + (f"-{tipo}{chs[-1]}" if len(chs) > 1 else "") if chs else ""
        hojas = sorted({f["hoja"] for f in grupo if f.get("hoja")})
        partes.append(f"{os.path.basename(pdf)} · {mod} {rango} · hoja {', '.join(map(str, hojas[:6]))}"
                      + ("..." if len(hojas) > 6 else ""))
    return " | ".join(partes)


def _agrupar(items, clave):
    out = {}
    for x in items:
        out.setdefault(clave(x), []).append(x)
    return out


def controles_coherencia(res, por_tl):
    """Controles por equipo que no salen de comparar con la hoja resumen."""
    out = []
    # comandos incompletos (Apertura sin Cierre, Subir sin Bajar)
    for campo, fs in _agrupar([f for f in res["DO"] if not f["reserva"]], lambda f: f["campo"]).items():
        nombres = {re.sub(r"_\d+$", "", f["sen_tag"]).lower() for f in fs}
        for a, b, que in (("interruptor_apertura", "interruptor_cierre", "Apertura sin Cierre"),
                          ("interruptor_cierre", "interruptor_apertura", "Cierre sin Apertura"),
                          ("subir_tap", "bajar_tap", "Subir TAP sin Bajar TAP"),
                          ("bajar_tap", "subir_tap", "Bajar TAP sin Subir TAP")):
            if a in nombres and b not in nombres:
                out.append(dict(prioridad=ROJO, que=f"Comando incompleto: {que}", donde=_donde(fs),
                                detalle=f"Campo {fs[0]['campo_txt']}", hizo="Se armó igual; revisar el plano"))
    # campo con comandos y sin ninguna entrada
    con_di = {f["campo"] for f in res["DI"]}
    for campo, fs in _agrupar([f for f in res["DO"] if not f["reserva"]], lambda f: f["campo"]).items():
        if campo not in con_di:
            out.append(dict(prioridad=ROJO, que="Campo con comandos y sin ninguna entrada", donde=_donde(fs),
                            detalle=f"Campo {fs[0]['campo_txt']}", hizo="No se pudo armar el punto DNP del comando"))
    # estados dobles incompletos
    for (tl, base, kv), d in por_tl.items():
        if len(d) == 1:
            f = next(iter(d.values()))
            falta = "Cerrado" if "A" in d else "Abierto"
            out.append(dict(prioridad=AMARILLO, que=f"Estado doble incompleto: falta '{falta}'", donde=_donde([f]),
                            detalle=f"{f['nombre']}", hizo="No se armó el DPS de ese equipo"))
    # puntos DNP de comando con problemas
    for b in res["BO"]:
        if b["obs"]:
            out.append(dict(prioridad=ROJO, que="Punto DNP de comando (BO) para revisar", donde="hoja DNP",
                            detalle=f"{b['nombre']}: {b['obs']}", hizo=f"Offset tomado de {b['origen'] or '(ninguno)'}"))
    # módulos con canales de menos / de más
    for (pdf, mod), d in res["modulos"].items():
        n = sum(1 for t in ("DI", "DO") for f in res[t] if f["pdf"] == pdf and f["modulo"] == mod)
        cap = CAPACIDAD[d["tipo"]]
        if n != cap:
            fs = [f for t in ("DI", "DO") for f in res[t] if f["pdf"] == pdf and f["modulo"] == mod]
            out.append(dict(prioridad=ROJO if n > cap else AMARILLO,
                            que=f"El módulo tiene {n} canales en las hojas de detalle (son {cap})", donde=_donde(fs),
                            detalle="Puede faltar una hoja de detalle o un canal", hizo="Se numeró en orden"))
    # misma señal dos veces en el mismo módulo
    for (pdf, mod), fs in _agrupar([f for t in ("DI", "DO") for f in res[t] if not f["reserva"]],
                                   lambda f: (f["pdf"], f["modulo"])).items():
        for txt, grupo in _agrupar(fs, lambda f: norm(f["senal"]) + "|" + str(f["campo"])).items():
            if len(grupo) > 1:
                out.append(dict(prioridad=AMARILLO, que="La misma señal aparece dos veces en el módulo",
                                donde=_donde(grupo), detalle=grupo[0]["senal"],
                                hizo="Al segundo nombre se le agregó _2"))
    return out


# categorías de las observaciones por fila: (patrón, prioridad, qué pasa, qué hizo el programa)
CATEGORIAS = (
    (r"revisado a mano", INFO, "Revisado a mano en la ventana", "Se usó lo que marcaste"),
    (r"no coincide con la hoja resumen \(", ROJO, "El módulo no coincide con la hoja resumen (cantidad de señales)",
     "Se usaron las hojas de detalle"),
    (r"el encabezado dice .* y la señal", ROJO, "El encabezado de la tira y la señal nombran equipos distintos",
     "Se dejó en el campo que venía en el orden de las hojas"),
    (r"la señal menciona .* otro campo", ROJO, "La señal nombra un equipo de otro campo", "Se dejó en el campo de la tira"),
    (r"el comando dice Celda", ROJO, "El comando nombra una celda que no coincide", None),
    (r"sin módulo|no se pudo saber", ROJO, "No se pudo saber el módulo o el campo", "Quedó sin asignar"),
    (r"la hoja resumen dice", AMARILLO, "El detalle y la hoja resumen dicen distinto", "Se usó el detalle"),
    (r"texto leído por OCR", AMARILLO, "Texto leído por OCR que no se pudo verificar", "Se usó lo leído"),
    (r"número de celda ilegible", AMARILLO, "Número de celda ilegible en el comando", None),
    (r"rótulo de esta hoja parece decir", AMARILLO, "El rótulo de la hoja no coincide con el orden de hojas",
     "Se usó el orden de hojas"),
    (r"no figura en las hojas resumen", AMARILLO, "Módulo que no figura en la hoja resumen", "Se usó el rótulo de la hoja"),
    (r"la hoja pasa de", AMARILLO, "Una hoja de detalle sigue en el módulo siguiente", "Se numeró en orden"),
    (r"nombre repetido", AMARILLO, "Nombre repetido en el campo", "Se le agregó un número"),
    (r"solo en la hoja resumen", AMARILLO, "Canal sin hoja de detalle", "Se usó la hoja resumen"),
)


def lista_revisar(res, lecturas):
    """Una fila por problema (no por canal), con prioridad, dónde y qué hizo el programa."""
    items, grupos = [], {}
    for t in ("DI", "DO"):
        for f in res[t]:
            partes = [p for p in (f["obs"] or "").split("; ") if p]
            if any("la hoja resumen dice" in p for p in partes):      # ya se ve la diferencia con el resumen
                partes = [p for p in partes if "texto leído por OCR" not in p]
            for parte in partes:
                cat = next((c for c in CATEGORIAS if re.search(c[0], parte)), None)
                if cat is None:
                    cat = ("", AMARILLO, "Otra observación", None)
                if parte.startswith(NOTA):              # diferencia del plano que no cambia la fila
                    parte = parte[len(NOTA):]
                    cat = (cat[0], INFO, cat[2], cat[3])
                k = (cat[1], cat[2], f["pdf"], f["modulo"]) if cat[1] in (AMARILLO, INFO) or "resumen" in cat[2] \
                    else (cat[1], cat[2], parte)
                grupos.setdefault(k, (cat, []))[1].append((f, parte))
    for k, (cat, filas) in grupos.items():
        fs = [f for f, _ in filas]
        ejemplos = []
        for f, parte in filas[:4]:
            det = parte
            if "revisado a mano" in parte:
                det = f"{f['tipo']}{f['canal']} «{f['nombre']}»: {parte.replace('revisado a mano ✓ ', '')}"
            elif "la hoja resumen dice" in parte:
                det = f"{f['tipo']}{f['canal']}: detalle «{f['senal']}» / resumen «{parte.split(': ', 1)[-1]}»"
            elif "texto leído por OCR" in parte:
                det = f"{f['tipo']}{f['canal']}: «{f['senal']}»"
            ejemplos.append(det)
        detalle = " · ".join(dict.fromkeys(ejemplos)) + (f" · (y {len(filas) - 4} más)" if len(filas) > 4 else "")
        hizo = cat[3] or (filas[0][1].split(": ", 1)[-1] if ": " in filas[0][1] else "")
        if "cantidad de señales" in cat[2]:                       # se muestra el módulo entero
            fs = [g for t in ("DI", "DO") for g in res[t] if g["pdf"] == fs[0]["pdf"] and g["modulo"] == fs[0]["modulo"]]
        items.append(dict(prioridad=cat[1], que=cat[2], donde=_donde(fs), detalle=detalle, hizo=hizo,
                          n=len(fs)))
    for lec in lecturas:
        for a in lec["avisos"]:
            if a.startswith("Módulo ") and "se contradice" in a:
                continue                                # ya está por fila ("no coincide con la hoja resumen")
            items.append(dict(prioridad=AMARILLO, que="Aviso de la hoja resumen", donde=os.path.basename(lec["pdf"]),
                              detalle=a, hizo="", n=None))
    for a in res["avisos"]:
        items.append(dict(prioridad=ROJO, que="Aviso del programa", donde="", detalle=a, hizo="", n=None))
    for c in res.get("controles", []):
        items.append(dict(c, n=None))
    items.sort(key=lambda x: (x["prioridad"], x["donde"], x["que"]))
    return items


def _nivel_hoja(fs):
    kvs = []
    for f in fs:
        if f["kv"] not in kvs:
            kvs.append(f["kv"])
    return "-".join(kvs) + "kV"


def escribir_rtac(res, campos, lecturas, carpeta, nombre="ET"):
    """Excel + .txt de mapeo. Devuelve la lista de archivos escritos."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation  # noqa: F401  (disponible para futuros usos)
    F = Font(name="Arial", size=10)
    B = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    HF = PatternFill("solid", fgColor="1F4E78")
    AM = PatternFill("solid", fgColor="FFF2CC")
    BANDA = PatternFill("solid", fgColor="EAF1F8")
    VERDE = PatternFill("solid", fgColor="E2EFDA")
    th = Side(style="thin", color="BFBFBF")
    bd = Border(left=th, right=th, top=th, bottom=th)

    def encabezado(ws, titulos, anchos):
        ws.append(titulos)
        for c in ws[1]:
            c.font, c.fill = B, HF
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, w in enumerate(anchos, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

    def formato(ws, col_obs=None, col_banda=None):
        prev, banda = None, False
        for row in ws.iter_rows(min_row=2):
            if col_banda is not None and row[col_banda].value != prev:
                banda, prev = not banda, row[col_banda].value
            amarillo = col_obs is not None and amarilla(row[col_obs].value)
            a_mano = col_obs is not None and "revisado a mano" in str(row[col_obs].value or "")
            for c in row:
                c.font, c.border = F, bd
                if amarillo:
                    c.fill = AM
                elif a_mano:
                    c.fill = VERDE
                elif banda:
                    c.fill = BANDA
        ws.auto_filter.ref = ws.dimensions

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # --- LEEME ---
    ws = wb.create_sheet("LEEME")
    textos = [
        "LISTADO DE SEÑALES RTAC (generado desde los esquemas funcionales)",
        "",
        "Fuente: " + ", ".join(os.path.basename(l["pdf"]) for l in _orden_niveles(lecturas)),
        "Las señales salen de las hojas de detalle del funcional (ENTRADAS / SALIDAS DIGITALES), leídas con OCR.",
        "La hoja resumen (LISTADO MODULOS) se usa para corregir el OCR y como control.",
        "EMPEZÁ POR LA HOJA REVISAR: un renglón por problema, primero los que hay que DECIDIR (el plano se contradice",
        "o falta algo para el RTAC) y después los que hay que MIRAR. En las hojas DI/DO esos canales están en amarillo.",
        "Además controla cada equipo: comandos incompletos (Apertura sin Cierre), estados dobles sin par, BO sin DI",
        "'Abierto', módulos con canales de menos o de más y señales repetidas.",
        "",
        "NOMBRES DE CAMPO: salen del encabezado del interruptor/celda en el plano. Para cambiarlos, corregí la columna",
        "'NOMBRE A USAR' de la hoja CAMPOS de este archivo (o de CAMPOS_RTAC.xlsx) y volvé a generar: el programa",
        "toma esos nombres y rehace todo (nombres, DNP y .txt).",
        "",
        "NOMBRE RTAC = Campo_kV_Señal.   OFFSET: mismo campo +1, campo nuevo = último + 11.",
        "DNP: los DI con el mismo offset de la lista; cada equipo tiene UN BO (..._Interruptor_Abrir_Cerrar /",
        "..._TAP_Subir_Bajar) con el mismo offset que su DI 'Abierto' / 'CBC Límite Inferior'.",
        "   operTrip = abrir / subir      operClose = cerrar / bajar",
        "Punto físico del módulo = NOMBRE RTAC + _DIn / _DOn (número de canal).",
        "",
        "HOJAS VERDES (para pegar en el RTAC):",
        "   RTAC Inputs (pegar)       -> Virtual Tag List, grilla Inputs (SPS y DPS)",
        "   RTAC IO Controls (pegar)  -> Virtual Tag List, grilla I/O Controls (4 filas por comando)",
        "   Puntos módulos (pegar)    -> nombres de los puntos de cada módulo EtherCAT",
        "Las abreviaturas del plano se escriben enteras en los tags (Secci. / Seccio -> Seccionador, Interr. -> Interruptor);",
        "la columna SEÑAL (PLANO) conserva el texto tal cual el plano.",
        "",
        "Archivos .txt (para pegar en el RTAC, en programas ST):",
        "   MAPEO_DI_HMI_y_DPS_<ET>.txt  -> tags virtuales := puntos de los módulos, y los DPS con Armar_DPS",
        "   MAPEO_DI_DNP_<ET>.txt        -> puntos DNP := tags virtuales",
        "   MAPEO_DO_<ET>.txt            -> salidas con CMD_LLAVE (llave Estacion.Llave_Mando: FALSE = HMI, TRUE = SCADA)",
    ]
    for t in textos:
        ws.append([t])
    ws["A1"].font = Font(name="Arial", size=12, bold=True)
    for row in ws.iter_rows(min_row=2):
        row[0].font = F
    ws.column_dimensions["A"].width = 120
    # --- REVISAR: un renglón por problema ---
    ws = wb.create_sheet("REVISAR")
    items = lista_revisar(res, lecturas)
    rojos = sum(1 for x in items if x["prioridad"] == ROJO)
    infos = sum(1 for x in items if x["prioridad"] == INFO)
    GRIS = PatternFill("solid", fgColor="EDEDED")
    encabezado(ws, ["PRIORIDAD", "QUÉ PASA", "DÓNDE (funcional · módulo canales · hoja del PDF)", "DETALLE",
                    "QUÉ HIZO EL PROGRAMA", "CANALES", "REVISADO"], (13, 46, 56, 90, 34, 9, 11))
    for x in items:
        ws.append([x["prioridad"], x["que"], x["donde"], x["detalle"], x["hizo"], x["n"], None])
    ROJA = PatternFill("solid", fgColor="F8CBAD")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.border = F, bd
            c.alignment = Alignment(vertical="top", wrap_text=True)
        row[0].fill = ROJA if row[0].value == ROJO else GRIS if row[0].value == INFO else AM
        row[6].fill = VERDE
    ws.auto_filter.ref = ws.dimensions
    ws.insert_rows(1)
    ws["A1"] = (f"{len(items) - infos} cosas para revisar: {rojos} para DECIDIR (el plano se contradice o falta algo "
                f"para el RTAC) y {len(items) - rojos - infos} para MIRAR; en las hojas DI/DO esos canales están en "
                f"amarillo. Al final, {infos} de INFO: diferencias del plano (ej. la hoja resumen dice otra cosa) "
                f"donde el detalle es claro y se usó tal cual; no hace falta tocarlas. Marcá REVISADO a medida que "
                f"avanzás.") if items else ("No hay nada para revisar: el detalle coincide con la hoja resumen y "
                                                "cada equipo está completo. Igual conviene mirar la hoja CAMPOS.")
    ws["A1"].font = Font(name="Arial", size=10, bold=True)
    ws.merge_cells("A1:G1")
    ws.row_dimensions[1].height = 32
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:G{ws.max_row}"
    # --- CAMPOS (editable) ---
    ws = wb.create_sheet("CAMPOS")
    encabezado(ws, ["CLAVE", "NIVEL", "Nº", "INTERRUPTOR", "ENCABEZADO EN EL PLANO", "NOMBRE SUGERIDO",
                    "NOMBRE A USAR (editable)", "TAG LIST", "CANALES"], (9, 8, 6, 12, 52, 28, 30, 30, 9))
    cuenta = Counter(f["campo"] for t in ("DI", "DO") for f in res[t])
    tl = {f["campo"]: f["tag_list"] for t in ("DI", "DO") for f in res[t]}
    orden_c = []
    for t in ("DI", "DO"):
        for f in res[t]:
            if f["campo"] not in orden_c:
                orden_c.append(f["campo"])
    for clave in orden_c:
        d = campos.info[clave]
        ws.append([f"{clave[0]}-{clave[1]}", f"{d['kv']} kV", clave[1], d["interruptor"] or "", d["tira"],
                   d["sugerido"], d["nombre"], tl.get(clave, ""), cuenta[clave]])
    formato(ws)
    for row in ws.iter_rows(min_row=2):
        row[6].fill = VERDE
    # --- Módulos RTAC ---
    ws = wb.create_sheet("Módulos RTAC")
    encabezado(ws, ["NOMBRE EN EL RTAC", "MÓDULO PLANO", "TIPO", "NIVEL", "CANALES USADOS", "FUNCIONAL"],
               (30, 14, 8, 10, 15, 44))
    for (pdf, mod), d in sorted(res["modulos"].items(), key=lambda kv: (PESO_KV.get(kv[1]["kv"], 9), [
            l["pdf"] for l in _orden_niveles(lecturas)].index(kv[0][0]), _orden_mod(kv[0][1]))):
        usados = sum(1 for t in ("DI", "DO") for f in res[t] if f["pdf"] == pdf and f["modulo"] == mod
                     and not f["reserva"])
        ws.append([d["nombre"], mod, d["tipo"], f"{d['kv']} kV", f"{usados} de {CAPACIDAD[d['tipo']]}",
                   os.path.basename(pdf)])
    formato(ws)
    # --- DI / DO por funcional ---
    cols = ["OFFSET", "NOMBRE RTAC", "CAMPO (EQUIPO)", "MÓDULO", "CANAL", "TIRA DEL PLANO", "SEÑAL (PLANO)",
            "OBSERVACIÓN", "MÓDULO RTAC", "PUNTO FÍSICO (módulo)", "TAG LIST", "TAG VIRTUAL", "HOJA PDF"]
    anchos = (9, 58, 26, 9, 8, 40, 44, 60, 26, 62, 28, 50, 9)
    niveles = []
    for t in ("DI", "DO"):
        for f in res[t]:
            if f.get("kv_modulo", f["kv"]) not in niveles:
                niveles.append(f.get("kv_modulo", f["kv"]))
    for nivel in niveles:
        for tipo in ("DI", "DO"):
            fs = [f for f in res[tipo] if f.get("kv_modulo", f["kv"]) == nivel]
            if not fs:
                continue
            titulo = _titulo_hoja(f"{nivel if nivel not in (None, '?') else 'Sin nivel '}kV {tipo}")
            while titulo in wb.sheetnames:
                titulo = titulo[:28] + "_2"
            ws = wb.create_sheet(titulo)
            encabezado(ws, cols, anchos)
            for f in fs:
                ws.append([f["offset"], f["nombre"], f["campo_txt"], f["modulo"], f"{tipo}{f['canal']}",
                           f["tira"], f["senal"], f["obs"], f["modulo_rtac"], f["punto"], f["tag_list"], f["tag"],
                           f["hoja"]])
            formato(ws, col_obs=7, col_banda=2)
    # --- DNP ---
    ws = wb.create_sheet("DNP")
    encabezado(ws, ["DI (Binary Inputs)", "OFFSET", "", "BO (Binary Outputs)", "OFFSET",
                    "MISMO OFFSET QUE EL DI", "OBSERVACIÓN"], (62, 9, 3, 50, 9, 58, 50))
    filas_dnp = max(len(res["DI"]), len(res["BO"]))
    for i in range(filas_dnp):
        d = res["DI"][i] if i < len(res["DI"]) else None
        b = res["BO"][i] if i < len(res["BO"]) else None
        ws.append([d["nombre"] if d else None, d["offset"] if d else None, None,
                   b["nombre"] if b else None, b["offset"] if b else None, b["origen"] if b else None,
                   b["obs"] if b else None])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.value is not None:
                c.font, c.border = F, bd
        if row[6].value:
            for c in row[3:7]:
                c.fill = AM
    # --- para pegar en el RTAC ---
    GRIS = PatternFill("solid", fgColor="F2F2F2")

    def nota(ws, texto, ancho_col):
        ws.insert_rows(1)
        ws["A1"] = texto
        ws["A1"].font = Font(name="Arial", size=10, bold=True)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ancho_col)
        ws["A1"].alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[1].height = 44
        ws.freeze_panes = "A3"
        ws.auto_filter.ref = f"A2:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}"

    # Inputs (SPS de cada DI y al final los DPS), como la grilla "Inputs" del Virtual Tag List
    ws = wb.create_sheet("RTAC Inputs (pegar)")
    encabezado(ws, ["Enable", "Tag Name", "Tag Type", "Tag Alias", "Status Value", "", "TAG LIST (para filtrar)"],
               (8, 62, 10, 11, 18, 3, 28))
    for tl, fs in _agrupar(res["DI"], lambda f: f["tag_list"]).items():
        for f in fs:
            ws.append(["True", f"{tl}.{f['tag']}", "SPS", None, "False", None, tl])
        for d in res["DPS"]:
            if d["tag_list"] == tl:
                ws.append(["True", f"{tl}.{d['tag']}", "DPS", None, "intermediate_state", None, tl])
    formato(ws, col_banda=6)
    nota(ws, "Pegar en el Virtual Tag List, grilla Inputs: seleccioná desde Enable hasta Status Value (columnas A a E) "
             "de las filas de un tag list (filtrá por la columna G) y pegalas. Primero van las SPS de cada entrada en el "
             "orden del módulo y al final los DPS (estados dobles) que arma Armar_DPS.", 7)
    # I/O Controls: 4 filas por comando (status, operSet, operClear, operPulse)
    ws = wb.create_sheet("RTAC IO Controls (pegar)")
    encabezado(ws, ["Enable", "Tag Name", "Tag Type", "Tag Alias", "Status Value", "Control Model",
                    "Number of Pulses", "On Pulse Duration", "Off Pulse Duration", "", "CONTROL (nombre solo)",
                    "TAG LIST (para filtrar)"], (8, 58, 10, 10, 12, 13, 10, 10, 10, 3, 46, 26))
    for f in res["DO"]:
        if f["reserva"]:
            continue
        base = f"{f['tag_list']}.{f['tag']}"
        ws.append(["True", f"{base}.status", "SPS", None, "False", None, None, None, None, None, base, f["tag_list"]])
        ws.append(["True", f"{base}.operSet", "operSPC", None, None, "Persist", None, None, None, None, base,
                   f["tag_list"]])
        ws.append(["True", f"{base}.operClear", "operSPC", None, None, "Persist", None, None, None, None, base,
                   f["tag_list"]])
        ws.append(["True", f"{base}.operPulse", "operSPC", None, None, "Pulse", 1, 1000, 1000, None, base,
                   f["tag_list"]])
    formato(ws, col_banda=10)
    nota(ws, "Comandos para la grilla I/O Controls del Virtual Tag List: cada comando son 4 filas (status, operSet, "
             "operClear, operPulse con pulso de 1000 ms), igual que en el RTAC. Si al crear el control el RTAC arma solo "
             "las 4 filas, usá la columna K (nombre del control, una vez por comando). Las reservas no llevan control.", 12)
    # Puntos de los módulos EtherCAT
    ws = wb.create_sheet("Puntos módulos (pegar)")
    encabezado(ws, ["MÓDULO RTAC", "CANAL", "NOMBRE DEL PUNTO", "", "MÓDULO PLANO", "SEÑAL (PLANO)"],
               (28, 8, 66, 3, 12, 46))
    orden_pdf = [l["pdf"] for l in _orden_niveles(lecturas)]
    for t in ("DI", "DO"):
        for f in sorted(res[t], key=lambda f: (PESO_KV.get(f.get("kv_modulo", f["kv"]), 9), orden_pdf.index(f["pdf"]),
                                               _orden_mod(f["modulo"]), f["canal"] or 0)):
            ws.append([f["modulo_rtac"], f"{t}{f['canal']}", f["punto"], None, f["modulo"], f["senal"]])
    formato(ws, col_banda=0)
    nota(ws, "Nombres de los puntos de cada módulo EtherCAT, en orden de canal (24 por módulo DI, 16 por módulo DO): "
             "filtrá por MÓDULO RTAC y pegá la columna C en los nombres de los puntos del módulo.", 6)
    for nombre_hoja in ("RTAC Inputs (pegar)", "RTAC IO Controls (pegar)", "Puntos módulos (pegar)"):
        wb[nombre_hoja].sheet_properties.tabColor = "70AD47"
    wb["REVISAR"].sheet_properties.tabColor = "C00000"
    archivos = []
    ruta = os.path.join(carpeta, f"Señales_RTAC_{nombre}.xlsx")
    wb.save(ruta)
    archivos.append(ruta)
    # --- .txt ---
    L = []
    for f in res["DI"]:
        L.append(f"{f['tag_list']}.{f['tag']}\t:=\t{f['modulo_rtac']}.{f['punto']}\t;")
    L += ["", "(* " + "=" * 72 + " *)", f"(*  ESTADOS DPS - {nombre}".ljust(76) + " *)",
          "(*  Armar_DPS(Cerrado, Abierto): función del proyecto RTAC".ljust(76) + " *)",
          "(* " + "=" * 72 + " *)"]
    for d in res["DPS"]:
        L.append(f"\t{d['tag_list']}.{d['tag']}.stVal := Armar_DPS(Cerrado := {d['tag_list']}.{d['cerrado']}.stVal, "
                 f"Abierto := {d['tag_list']}.{d['abierto']}.stVal);")
    archivos.append(_txt(carpeta, f"MAPEO_DI_HMI_y_DPS_{nombre}.txt", L))
    L = [f"DNPServerSharedMap1_DNP.{f['nombre']}\t:=\t{f['tag_list']}.{f['tag']}\t;" for f in res["DI"]]
    archivos.append(_txt(carpeta, f"MAPEO_DI_DNP_{nombre}.txt", L))
    L = ["(* " + "=" * 72 + " *)",
         f"(*  MAPEO DE COMANDOS (DO) - {nombre}".ljust(76) + " *)",
         "(*  salida.operPulse := CMD_LLAVE(llave, comando HMI, comando SCADA)".ljust(76) + " *)",
         "(*  Llave: Estacion.Llave_Mando.stVal  FALSE = HMI / TRUE = SCADA (DNP)".ljust(76) + " *)",
         "(*  SCADA: UN punto DNP por equipo".ljust(76) + " *)",
         "(*     ..._Interruptor_Abrir_Cerrar  .operTrip = abrir / .operClose = cerrar".ljust(76) + " *)",
         "(*     ..._TAP_Subir_Bajar           .operTrip = subir / .operClose = bajar".ljust(76) + " *)",
         "(* " + "=" * 72 + " *)", "",
         "(* ---------- LLAVE DE ESTACION ---------- *)",
         "(* Al arrancar el RTAC: comando FALSE -> llave TRUE -> manda SCADA *)",
         "(* operSet = pasar a HMI  /  operClear = volver a SCADA *)",
         "\tEstacion.Llave_Mando.stVal := NOT Estacion.Cmd_Llave_Mando.status.stVal;", ""]
    bo_de = {b["nombre"]: b for b in res["BO"]}
    ult = None
    for f in res["DO"]:
        if f["reserva"]:
            continue
        if f["tag_list"] != ult:
            L += ["", f"(* ---------- {f['tag_list']} ---------- *)"]
            ult = f["tag_list"]
        s = f["sen_tag"]
        hmi = f"{f['tag_list']}.{f['tag']}.operPulse"
        dest = f"\t{f['modulo_rtac']}.{f['punto']}.operPulse"
        if re.match(r"Interruptor_(Apertura|Cierre)", s, re.I):
            b = bo_de.get(f"{f['prefijo']}_Interruptor_Abrir_Cerrar")
            op = "operTrip" if "Apertura" in s else "operClose"
        elif re.match(r"(Subir|Bajar)_TAP", s, re.I):
            b = bo_de.get(f"{f['prefijo']}_TAP_Subir_Bajar")
            op = "operTrip" if s.lower().startswith("subir") else "operClose"
        else:
            b, op = None, None
        if b:
            L.append(f"{dest} := CMD_LLAVE(Estacion.Llave_Mando.stVal, {hmi}, "
                     f"DNPServerSharedMap1_DNP.{b['nombre']}.{op});")
        else:
            L.append(f"(* REVISAR: comando sin punto DNP -> {f['nombre']} ({f['senal']}) *)")
            L.append(f"{dest} := {hmi};")
    archivos.append(_txt(carpeta, f"MAPEO_DO_{nombre}.txt", L))
    return archivos


def _txt(carpeta, nombre, lineas):
    ruta = os.path.join(carpeta, nombre)
    with open(ruta, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lineas) + "\n")
    return ruta


def nombre_estacion(pdfs):
    """'E. T. ALVEAR' del rótulo del plano -> 'ET_Alvear' (para el nombre de los archivos)."""
    for pdf in pdfs:
        try:
            for t in _textos_hojas(pdf)[:6]:
                m = re.search(r"\bE\.\s*T\.\s*([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ .]{2,30}?)\s*(?:\r|\n|$|PORTADA|ENTRADAS|"
                              r"SALIDAS|ALIMENTACI|LISTADO|DETALLE|SERVICIOS|INDICE|ÍNDICE)", t)
                if m:
                    return "ET_" + limpiar(m.group(1).strip().title())
        except Exception:
            pass
    return "ET"


def ruta_campos(pdfs):
    return os.path.join(os.path.dirname(os.path.abspath(pdfs[0])), "CAMPOS_RTAC.xlsx")


def ruta_ajustes(pdfs):
    return os.path.join(os.path.dirname(os.path.abspath(pdfs[0])), "AJUSTES_RTAC.json")


def leer_ajustes(pdfs):
    """Filas marcadas como bien o con nombre puesto a mano (se guardan al lado de los PDF)."""
    try:
        with open(ruta_ajustes(pdfs), encoding="utf-8") as fh:
            return dict(json.load(fh).get("filas", {}))
    except (OSError, ValueError, AttributeError):
        return {}


def guardar_ajustes(pdfs, ajustes):
    ajustes = {k: v for k, v in ajustes.items() if v.get("ok") or v.get("senal")}
    ruta = ruta_ajustes(pdfs)
    if not ajustes:
        if os.path.exists(ruta):
            os.remove(ruta)
        return
    with open(ruta, "w", encoding="utf-8") as fh:
        json.dump({"que_es": "Filas revisadas a mano en ListadoSenales (modo RTAC). Borrar este archivo = "
                             "volver todo a como lo arma el programa.", "filas": ajustes},
                  fh, ensure_ascii=False, indent=1)


def guardar_campos(campos, res, ruta):
    """CAMPOS_RTAC.xlsx: la tabla de campos sola, para corregir nombres y volver a generar."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CAMPOS"
    ws.append(["CLAVE", "NIVEL", "Nº", "INTERRUPTOR", "ENCABEZADO EN EL PLANO", "NOMBRE SUGERIDO",
               "NOMBRE A USAR (editable)", "TAG LIST", "CANALES"])
    for c in ws[1]:
        c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    cuenta = Counter(f["campo"] for t in ("DI", "DO") for f in res[t])
    tl = {f["campo"]: f["tag_list"] for t in ("DI", "DO") for f in res[t]}
    orden_c = []
    for t in ("DI", "DO"):
        for f in res[t]:
            if f["campo"] not in orden_c:
                orden_c.append(f["campo"])
    for clave in orden_c:
        d = campos.info[clave]
        ws.append([f"{clave[0]}-{clave[1]}", f"{d['kv']} kV", clave[1], d["interruptor"] or "", d["tira"],
                   d["sugerido"], d["nombre"], tl.get(clave, ""), cuenta[clave]])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10)
        row[6].fill = PatternFill("solid", fgColor="E2EFDA")
    for col, w in zip("ABCDEFGHI", (9, 8, 6, 12, 52, 28, 30, 30, 9)):
        ws.column_dimensions[col].width = w
    wb.save(ruta)
    return ruta


def _copias(lecturas):
    """Copia de las lecturas con las filas tal cual salieron del PDF (se puede generar muchas veces)."""
    out = []
    for lec in lecturas:
        orig = lec.setdefault("filas_originales", [dict(f) for f in lec["filas"]])
        out.append(dict(lec, filas=[dict(f) for f in orig]))
    return out


def generar_rtac(lecturas, pdfs, carpeta=None, nombre="ET", offset_di=OFFSET_INICIAL, offset_do=OFFSET_INICIAL,
                 salto=SALTO_CAMPO):
    """Todo el modo RTAC: campos (con los nombres corregidos si existe CAMPOS_RTAC.xlsx), Excel y .txt."""
    carpeta = carpeta or os.path.dirname(os.path.abspath(pdfs[0]))
    lecturas = _copias(lecturas)
    campos = Campos().asignar(lecturas)
    rc = ruta_campos(pdfs)
    corregidos = campos.cargar(rc)
    res = armar_rtac(lecturas, campos, offset_di, offset_do, salto, ajustes=leer_ajustes(pdfs))
    try:
        archivos = escribir_rtac(res, campos, lecturas, carpeta, nombre)
    except PermissionError:                      # el Excel está abierto: igual se devuelve el listado
        res["excel_abierto"] = True
        return res, [], corregidos
    try:
        if not os.path.exists(rc):
            guardar_campos(campos, res, rc)
            archivos.append(rc)
    except OSError:
        pass
    return res, archivos, corregidos


# ===========================================================================
# 6. MODO NORMALIZADO: filas para el listado de siempre
# ===========================================================================
def filas_normalizadas(lecturas, reconocer, es_clave_trafo, ruta_campos_rtac=None):
    """Lectura del funcional -> filas {fila, hoja, campo, senal, medalla} para ListadoSenales.generar().
    Las señales propias del transformador van a un campo 'TRANSFORMADOR Tn ...'; el resto al campo del equipo.
    Las reservas no van."""
    lecturas = _copias(lecturas)
    campos = Campos().asignar(lecturas)
    campos.cargar(ruta_campos_rtac)
    salida = []
    n_trafo = {clave: d["trafo"] for clave, d in campos.info.items() if d["trafo"]}
    for i_lec, lec in enumerate(_orden_niveles(lecturas)):
        filas = sorted(lec["filas"], key=lambda f: (f["tipo"] != "DI", _orden_mod(f["modulo"]), f["canal"] or 0))
        for f in filas:
            if norm(f["senal"]) in ("reserva", ""):
                continue
            clave = f["campo"]
            d = campos.info[clave]
            kv = d["kv"] or lec["kv"] or ""
            kv_txt = kv.replace(",", ".") + " KV" if kv else ""
            clave_r, _ = reconocer(f["senal"], True)
            de_trafo = bool(clave_r) and (es_clave_trafo(clave_r) or clave_r in ("CMD_SUBIR", "CMD_BAJAR"))
            nombre = d["sugerido"] if d["nombre"] == d["sugerido"] else d["nombre"]
            if de_trafo and n_trafo.get(clave):
                campo = f"TRANSFORMADOR T{n_trafo[clave]} {kv_txt}".strip()
            elif n_trafo.get(clave):
                campo = f"CAMPO T{n_trafo[clave]} {kv_txt}".strip()
            else:
                campo = f"{nombre} {kv_txt}".strip()
            m_cel = re.search(r"CELDA\s*\(?(A\d+)", (d["tira"] or "").upper())
            salida.append({"fila": i_lec * 1000000 + len(salida) + 1,
                           "hoja": f"{os.path.basename(lec['pdf'])} hoja {f['hoja']}",
                           "campo": campo, "senal": f["senal"].upper(),
                           "medalla": m_cel.group(1) if m_cel else None})
    return salida


def guardar_lectura(lecturas, ruta):
    """Excel con lo leído de los funcionales (para revisar)."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for lec in _orden_niveles(lecturas):
        ws = wb.create_sheet(os.path.splitext(os.path.basename(lec["pdf"]))[0][-31:])
        ws.append(["MÓDULO", "TIPO", "CANAL", "TIRA (encabezado en el plano)", "SEÑAL", "HOJA PDF", "OBSERVACIÓN"])
        for c in ws[1]:
            c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
        for f in sorted(lec["filas"], key=lambda f: (f["tipo"] != "DI", _orden_mod(f["modulo"]), f["canal"] or 0)):
            ws.append([f["modulo"], f["tipo"], f"{f['tipo']}{f['canal']}", f["tira"], f["senal"], f["hoja"], f["obs"]])
            if amarilla(f["obs"]):
                for c in ws[ws.max_row]:
                    c.fill = PatternFill("solid", fgColor="FFF2CC")
        for col, w in zip("ABCDEFG", (9, 6, 8, 40, 46, 9, 80)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
    wb.save(ruta)
    return ruta


# ===========================================================================
# AUTOPRUEBA (sin PDF): la llama ListadoSenales.py --probar
# ===========================================================================
def autoprueba():
    errores = []
    for leido, bien in (("Secci. Tierra 2295111 Cerrado", "Secci. Tierra 229ST11 Cerrado"),
                        ("Seccionador Barra 329SB0O5 Cerrado", "Seccionador Barra 329SB05 Cerrado"),
                        ("CELDA AOG (COLONIA ANDES)", "CELDA A06 (COLONIA ANDES)"),
                        ("CELDA A0O1 (T2 13,2KV)", "CELDA A01 (T2 13,2KV)"),
                        ("Seccio transferencia 329SBTOS5 Cerrado", "Seccio transferencia 329SBT05 Cerrado"),
                        ("Secci. Barra Transf. 329SBTO6G Cerrado", "Secci. Barra Transf. 329SBT06 Cerrado"),
                        ("INTERRUPTOR 35216 LAT 66kKV BOWEN", "INTERRUPTOR 35216 LAT 66KV BOWEN")):
        if arreglar_codigos(leido) != bien:
            errores.append(f"arreglar_codigos({leido!r}) = {arreglar_codigos(leido)!r}, se esperaba {bien!r}")
    for f, arg, bien in ((_num_trafo, "Comando T166KV", 1), (_num_trafo, "TRANSFORMADOR 66KV/13,2KV", None),
                         (_kv_txt, "COMANDO T166KV", "66"), (sugerir_nombre, "CELDA A14 15214 13,2KV (RESERVA)", "Reserva"),
                         (sugerir_nombre, "CELDA 1 (T1 13,2KV)", "TR1"), (sin_sufijo, "Interruptor Abierto (C13)",
                                                                           "Interruptor Abierto")):
        if f(arg) != bien:
            errores.append(f"{f.__name__}({arg!r}) = {f(arg)!r}, se esperaba {bien!r}")
    if _mejor("Interruptor 25213 en Local", ["Interruptor 25211 en Local"])[0] is not None:
        errores.append("el OCR de 25213 no puede corregirse a 25211")

    def fila(tipo, mod, ch, senal, tira):
        return dict(pdf="prueba.pdf", tipo=tipo, modulo=mod, canal=ch, senal=senal, tira=tira, hoja=1, obs="",
                    orden=ch + (0 if tipo == "DI" else 100))
    lec = dict(pdf="prueba.pdf", avisos=[], filas=[
        fila("DI", "A2.3", 1, "Interruptor 35201 en Local", "INTERRUPTOR 35201 LAT 132KV NORTE"),
        fila("DI", "A2.3", 2, "Interruptor 35201 Abierto", "INTERRUPTOR 35201 LAT 132KV NORTE"),
        fila("DI", "A2.3", 3, "Interruptor 35201 Cerrado", "INTERRUPTOR 35201 LAT 132KV NORTE"),
        fila("DI", "A2.3", 4, "Reserva", ""),
        fila("DI", "A2.3", 5, "Interruptor 35203 Abierto", "INTERRUPTOR 35203 132Kv TRAFO"),
        fila("DI", "A2.3", 6, "Interruptor 35203 Cerrado", "INTERRUPTOR 35203 132Kv TRAFO"),
        fila("DI", "A2.3", 7, "CBC Limite Inferior", "TRANSFORMADOR T1 132kv"),
        fila("DO", "A2.11", 1, "Interruptor Apertura", "Comando Interruptor 35201 132KV"),
        fila("DO", "A2.11", 2, "Interruptor Cierre", "Comando Interruptor 35201 132KV"),
        fila("DO", "A2.11", 3, "Interruptor Apertura", "Comando T1-132KV"),
        fila("DO", "A2.11", 4, "Interruptor Cierre", "Comando T1-132KV"),
        fila("DO", "A2.11", 5, "Subir TAP", "Comando RBC"),
        fila("DO", "A2.11", 6, "Bajar TAP", "Comando RBC")])
    campos = Campos().asignar([lec])
    res = armar_rtac([lec], campos)
    di = [(f["nombre"], f["offset"]) for f in res["DI"]]
    esperado = [("Norte_132kV_Interruptor_35201_en_Local", 200), ("Norte_132kV_Interruptor_35201_Abierto", 201),
                ("Norte_132kV_Interruptor_35201_Cerrado", 202), ("Norte_132kV_Reserva_1", 203),
                ("TR1_132kV_Interruptor_35203_Abierto", 214), ("TR1_132kV_Interruptor_35203_Cerrado", 215),
                ("TR1_132kV_CBC_Limite_Inferior", 216)]
    if di != esperado:
        errores.append(f"DI:\n   esperado {esperado}\n   salió    {di}")
    do = [f["nombre"] for f in res["DO"]]
    if do != ["Norte_132kV_Interruptor_Apertura", "Norte_132kV_Interruptor_Cierre", "TR1_132kV_Interruptor_Apertura",
              "TR1_132kV_Interruptor_Cierre", "TR1_132kV_Subir_TAP", "TR1_132kV_Bajar_TAP"]:
        errores.append(f"DO: salió {do}")
    bo = [(b["nombre"], b["offset"]) for b in res["BO"]]
    if bo != [("Norte_132kV_Interruptor_Abrir_Cerrar", 201), ("TR1_132kV_Interruptor_Abrir_Cerrar", 214),
              ("TR1_132kV_TAP_Subir_Bajar", 216)]:
        errores.append(f"BO DNP: salió {bo}")
    if {d["nombre"] for d in res["modulos"].values()} != {"SEL_24DI_2_3_132KV_ECAT", "SEL_16DO_2_11_132KV_ECAT"}:
        errores.append(f"módulos: {[d['nombre'] for d in res['modulos'].values()]}")
    if len(res["DPS"]) != 2:
        errores.append(f"DPS: se esperaban 2, salieron {len(res['DPS'])}")
    with tempfile.TemporaryDirectory() as d:
        escribir_rtac(res, campos, [lec], d, "ET_Prueba")
    return errores
