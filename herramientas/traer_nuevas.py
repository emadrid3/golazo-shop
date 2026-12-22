#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Golazo Shop · Traer SOLO las camisetas nuevas de kitjj3.com
===========================================================

Qué hace cada vez que se corre:
  1. Lee los ids que ya están en datos/productos.xlsx y data/catalogo.json.
  2. Mira en el proveedor las páginas "creado el día X" desde la última corrida
     (y la lista New Arrivals como doble verificación).
     El id viene en la URL (...-p2201706.html), así que lo que ya existe se
     descarta ahí mismo, SIN abrir la página del producto.
  3. Abre solo los productos nuevos: nombre, categoría, precio y foto.
  4. Guarda la foto ya comprimida (WebP, 720 px, calidad 70) en img/g/<id>/.
     No guarda la original.
  5. Agrega las filas al Excel y regenera data/catalogo.json.

Se puede interrumpir (Ctrl + C) y volver a correr: continúa donde iba, sin repetir.

Uso (desde la carpeta golazo-shop):
    python herramientas/traer_nuevas.py                    # lo normal
    python herramientas/traer_nuevas.py --solo-ver         # muestra las nuevas, no cambia nada
    python herramientas/traer_nuevas.py --max-productos 5  # prueba corta
    python herramientas/traer_nuevas.py --desde 2026-11-01 # revisar desde otra fecha
    python herramientas/traer_nuevas.py --completo         # revisa TODOS los listados (~360 páginas)
    python herramientas/traer_nuevas.py --max-fotos 3      # más fotos por producto (pesa más)

Dependencias:  pip install playwright openpyxl pillow   (y Google Chrome instalado)
"""
import argparse
import csv
import datetime as dt
import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
from collections import Counter, defaultdict
from urllib.parse import unquote, urlparse

# ------------------------------------------------------------------ configuración
BASE = "https://www.kitjj3.com"
NEW_ARRIVALS = "/New-Arrivals-c20388{pag}.html"   # pag: "" , "-2", "-3"...
COP_POR_USD = 6440        # precio venta = USD × 6440 …
REDONDEO = 5000           # … redondeado hacia arriba a múltiplos de $5.000
ANCHO, CALIDAD = 720, 70  # mismos valores de actualizar_catalogo.command
LIMITE_MB = 1024          # GitHub Pages: sitio de máximo 1 GB
PRIMERA_FECHA = "2026-11-15"  # solo para la primera corrida (catálogo inicial: 24-nov-2026)
DIAS_REPASO = 3           # se repasan unos días antes de la última corrida, por si acaso

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXCEL = os.path.join(RAIZ, "datos", "productos.xlsx")
CATALOGO = os.path.join(RAIZ, "data", "catalogo.json")
ESTADO = os.path.join(RAIZ, "datos", "estado_scraper.json")
IMG = os.path.join(RAIZ, "img", "g")

PID_RE = re.compile(r"-p(\d+)\.html$", re.I)
ITEM_NO_RE = re.compile(r"Item\s*NO\.?\s*[:：]?\s*([A-Za-z0-9\-]+)", re.I)
PRECIO_RE = re.compile(r"US\$\s*([0-9]+(?:\.[0-9]{1,2})?)")
CJK_RE = re.compile(r"[\u3000-\u303f\u3400-\u9fff\uf900-\ufaff\uff00-\uffef]+")


# --------------------------------------------------------------------- utilidades
def limpiar(t):
    return re.sub(r"\s+", " ", t or "").strip()


def limpiar_nombre(n):
    n = ITEM_NO_RE.sub("", n)
    n = n.replace("（", " (").replace("）", ") ")
    n = CJK_RE.sub(" ", n)
    n = re.sub(r"\(\s*\)", "", n)
    n = re.sub(r"\(\s+", "(", re.sub(r"\s+\)", ")", n))
    return limpiar(n).strip(" -|")


def nombre_seguro(t, max_len=60):
    t = re.sub(r'[\\/*?:"<>|\[\]]+', "_", t or "")
    return limpiar(t)[:max_len].strip(" ._") or "Sin categoria"


def precio_cop(usd):
    return int(math.ceil(round(usd * COP_POR_USD / REDONDEO, 6)) * REDONDEO)


def peso_img_mb():
    total = 0
    for r, _, fs in os.walk(os.path.join(RAIZ, "img")):
        total += sum(os.path.getsize(os.path.join(r, f)) for f in fs)
    return total / 1048576


def leer_json(ruta, defecto):
    try:
        with open(ruta, encoding="utf-8") as fh:
            return json.load(fh)
    except FileNotFoundError:
        return defecto


def escribir_json(ruta, datos):
    with open(ruta + ".tmp", "w", encoding="utf-8") as fh:
        json.dump(datos, fh, ensure_ascii=False, indent=1)
    os.replace(ruta + ".tmp", ruta)


# -------------------------------------------------------------------------- Excel
def filas_excel():
    import openpyxl
    wb = openpyxl.load_workbook(EXCEL, read_only=True, data_only=True)
    filas = [tuple(f[:6]) for f in wb.worksheets[0].iter_rows(min_row=2, values_only=True)
             if f and any(v not in (None, "") for v in f)]
    wb.close()
    return filas


def id_de_carpeta(c):
    return str(c or "").replace("\\", "/").rstrip("/").split("/")[-1].strip()


def agregar_al_excel(nuevos):
    """Agrega las filas al final (y agranda la tabla de Excel, si la hay)."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    wb = openpyxl.load_workbook(EXCEL)
    ws = wb.worksheets[0]
    ya = {id_de_carpeta(c.value) for c in ws["F"][1:] if c.value}
    n = 0
    ult = ws.max_row
    while ult > 1 and all(ws.cell(ult, k).value in (None, "") for k in range(1, 7)):
        ult -= 1
    for p in nuevos:
        if p["item_no"] in ya:         # último seguro contra duplicados
            continue
        ya.add(p["item_no"])
        ult += 1
        n += 1
        for k, v in enumerate((p["categoria"], p["subcategoria"], p["ruta"], p["nombre"],
                               p["precio"], p["carpeta"]), start=1):
            ws.cell(ult, k, v)
    for t in ws.tables.values():
        ini, fin = t.ref.split(":")
        col = re.match(r"[A-Z]+", fin).group(0)
        t.ref = f"{ini}:{col}{ult}"
        if t.autoFilter is not None:
            t.autoFilter.ref = t.ref
    tmp = EXCEL + ".tmp"
    wb.save(tmp)
    os.replace(tmp, EXCEL)
    return n


# --------------------------------------------------------------------- categorías
class Categorias:
    """Decide categoría y subcategoría como en su Excel: si la ruta del proveedor
    siempre tuvo la misma, usa esa; si no (Windbreaker, Jacket, Shorts…), la deduce
    del nombre: cada palabra vota según con qué subcategoría aparece en el catálogo.
    "BVB" casi siempre es BVB y pesa mucho; "Black" sale en todas y no pesa nada."""

    def __init__(self, filas):
        self.por_ruta = defaultdict(Counter)
        self.global_, self.en_ruta = defaultdict(Counter), defaultdict(Counter)
        for cat, sub, ruta, nombre, *_ in filas:
            if not cat or not nombre or not sub:
                continue
            self.por_ruta[ruta][(cat, sub)] += 1
            for t in self.tokens(nombre):
                self.global_[t][(cat, sub)] += 1
                self.en_ruta[(ruta, t)][(cat, sub)] += 1

    @staticmethod
    def tokens(nombre):
        ts = [t for t in re.findall(r"[a-z0-9&.]+", nombre.lower()) if not re.fullmatch(r"(19|20)?\d\d", t)]
        return set(ts) | {" ".join(x) for x in zip(ts, ts[1:])}

    def parecido(self, nombre, ruta):
        votos = Counter()
        for t in self.tokens(nombre):
            for c, peso in ((self.en_ruta.get((ruta, t)), 2.0), (self.global_.get(t), 1.0)):
                if not c:
                    continue
                n = sum(c.values())
                pureza = max(c.values()) / (n + 1)
                for k, v in c.items():
                    votos[k] += peso * pureza ** 3 * v / n
        return votos.most_common(1)[0][0] if votos else None

    def asignar(self, migas, nombre):
        """-> (categoria, subcategoria, seguro?)"""
        ruta = " > ".join(migas)
        vistas = self.por_ruta.get(ruta)
        if vistas:
            top, n = vistas.most_common(1)[0]
            if n / sum(vistas.values()) >= .95:
                return (*top, True)
        p = self.parecido(nombre, ruta)
        if p and vistas:
            return (*p, True)
        # ruta que nunca había salido (p. ej. un equipo nuevo): categoría de sus rutas hermanas
        hermanas = Counter()
        for r, c in self.por_ruta.items():
            if r and r.split(" > ")[0] == migas[0]:
                for (cat, _), k in c.items():
                    hermanas[cat] += k
        if hermanas and len(migas) > 1:
            return hermanas.most_common(1)[0][0], migas[-1], False
        if p:
            return (*p, False)
        return "Fútbol", migas[-1], False


# ---------------------------------------------------------------------- navegador
JS_LISTADO = """() => Array.from(document.querySelectorAll('a[href]')).map(a => a.href)"""

JS_PRODUCTO = r"""() => {
  const h = document.querySelector('h1');
  const txt = document.body ? document.body.innerText : '';
  const nombre = h ? h.innerText : '';
  // Categoría: enlaces "-c123.html" de la fila "Category" de la ficha; si no, las migas de pan
  let migas = [];
  for (const tr of document.querySelectorAll('tr')) {
    const c = tr.querySelectorAll('td,th');
    if (c.length >= 2 && /^category$/i.test(c[0].innerText.trim())) {
      migas = Array.from(c[1].querySelectorAll('a')).map(a => a.innerText.trim());
      break;
    }
  }
  if (!migas.length) {
    for (const a of document.querySelectorAll('a')) {
      if (a.innerText.trim() !== 'Home' || !a.parentElement) continue;
      const m = Array.from(a.parentElement.querySelectorAll('a[href*="-c"]'))
        .filter(x => /-c\d+\.html/.test(x.href)).map(x => x.innerText.trim()).filter(Boolean);
      if (m.length && m.length < 6) { migas = m; break; }
    }
  }
  // Fotos. La galería mezcla fotos del producto con imágenes de las OPCIONES (parches,
  // publicidad de manga: "NO Patch", "Serie A 50 anos"…), todas con el mismo alt.
  // 1) Foto principal: la del visor grande (enlace a la versión de 1500 px).
  // 2) Se descartan las imágenes que también aparecen como opción (alt distinto al producto)
  //    y las que enlazan a otros productos ("You May Also Like").
  const norm = s => (s || '').replace(/\s+/g, ' ').trim();
  const base = u => { try { return new URL(u, location.href).href.split('?')[0]; } catch (e) { return ''; } };
  const titulo = norm(nombre.replace(/Item\s*NO.*$/is, ''));
  const excluir = new Set();
  document.querySelectorAll('img').forEach(im => {
    const a = im.closest('a'), alt = norm(im.alt || im.title || (a && a.title));
    if ((alt && alt !== titulo) || (a && /-p\d+\.html/.test(a.href)))
      excluir.add(base(im.getAttribute('data-original') || im.getAttribute('src')));
  });
  const fotos = [];
  const add = u => { const b = base(u); if (b && !u.startsWith('data:') && !excluir.has(b) && !fotos.includes(b)) fotos.push(b); };
  let principal = '';
  for (const a of document.querySelectorAll('a[href]'))
    if (/\.(jpe?g|png|webp)\?.*w_1500/i.test(a.href) && !excluir.has(base(a.href))) { principal = base(a.href); break; }
  if (!principal) { const og = document.querySelector('meta[property="og:image"]'); if (og && og.content) principal = base(og.content); }
  if (principal) fotos.push(principal);
  document.querySelectorAll('img').forEach(im => {
    const a = im.closest('a');
    if (a && /-p\d+\.html/.test(a.href)) return;
    const alt = norm(im.alt || im.title || (a && a.title));
    if (alt && alt === titulo) add(im.getAttribute('data-original') || im.getAttribute('data-src') || im.getAttribute('src'));
  });
  // Precio: el primero que aparece después del título
  const desde = h ? txt.indexOf(nombre.trim().split('\n')[0]) : 0;
  return {nombre, migas, fotos, principal, texto: txt.slice(Math.max(0, desde))};
}"""


class Sitio:
    def __init__(self, base, pausa, mostrar=False):
        from playwright.sync_api import sync_playwright
        self.base, self.pausa = base.rstrip("/"), pausa
        self.pw = sync_playwright().start()
        try:
            self.nav = self.pw.chromium.launch(channel="chrome", headless=not mostrar)
        except Exception:
            try:
                self.nav = self.pw.chromium.launch(headless=not mostrar)
            except Exception as e:
                self.pw.stop()
                sys.exit("No encontré navegador. Instale Google Chrome o corra:\n"
                         f"   python -m playwright install chromium\n{e}")
        self.ctx = self.nav.new_context(
            user_agent=("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                        "(KHTML, like Gecko) Chrome/130.0 Safari/537.36"),
            viewport={"width": 1366, "height": 900}, locale="en-US")
        # Las páginas se leen sin cargar imágenes: mucho más rápido y menos carga para el sitio
        self.ctx.route("**/*", lambda r: r.abort()
                       if r.request.resource_type in ("image", "font", "media") else r.continue_())
        self.pag = self.ctx.new_page()

    def cerrar(self):
        for f in (self.nav.close, self.pw.stop):
            try:
                f()
            except Exception:
                pass

    def abrir(self, url, intentos=3):
        for i in range(intentos):
            try:
                r = self.pag.goto(url, wait_until="domcontentloaded", timeout=45000)
                if r and r.status == 200:
                    time.sleep(self.pausa)
                    return True
                err = f"respuesta {r.status if r else '?'}"
                if r and r.status == 404:
                    return False
            except Exception as e:
                err = str(e).splitlines()[0]
            print(f"   ! {err} en {url} (intento {i + 1} de {intentos})")
            time.sleep(4 * (i + 1))
        return False

    def ids_listado(self, ruta):
        """-> {id: url} de la página, o None si no abrió."""
        if not self.abrir(self.base + ruta):
            return None
        host = urlparse(self.base).netloc.replace("www.", "")
        out = {}
        for h in self.pag.evaluate(JS_LISTADO):
            u = urlparse(h)
            m = PID_RE.search(u.path)
            if m and u.netloc.replace("www.", "") == host:
                out.setdefault(m.group(1), h.split("#")[0].split("?")[0])
        return out

    def producto(self, url):
        for i in range(3):
            if not self.abrir(url):
                return None
            d = self.pag.evaluate(JS_PRODUCTO)
            it = ITEM_NO_RE.search(d["texto"])
            pr = PRECIO_RE.search(d["texto"])
            nombre = limpiar_nombre(d["nombre"])
            if it and pr and nombre and d["migas"] and d["fotos"]:
                fotos = list(dict.fromkeys(f.split("?")[0] for f in d["fotos"]))
                return {"item_no": it.group(1), "usd": float(pr.group(1)), "nombre": nombre,
                        "migas": [limpiar(m) for m in d["migas"]], "fotos": fotos, "url": url}
            time.sleep(4 * (i + 1))   # página a medio cargar o "Service Unavailable"
        return None

    def bajar(self, url, referer):
        for i in range(3):
            try:
                r = self.ctx.request.get(url, timeout=40000, headers={"Referer": referer})
                if r.ok and len(r.body()) > 2000:
                    return r.body()
            except Exception:
                pass
            time.sleep(2 * (i + 1))
        return None


def guardar_webp(datos, destino):
    """Mismo proceso de actualizar_catalogo.py: solo tamaño y compresión, sin recortar."""
    from PIL import Image, ImageOps
    with Image.open(io.BytesIO(datos)) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "RGBA"):
            im = im.convert("RGBA" if "transparency" in im.info else "RGB")
        if im.width > ANCHO:
            im = im.resize((ANCHO, round(im.height * ANCHO / im.width)), Image.LANCZOS)
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        im.save(destino + ".tmp", "WEBP", quality=CALIDAD, method=4)
    os.replace(destino + ".tmp", destino)


# ---------------------------------------------------------------------- búsqueda
def buscar_nuevas(sitio, conocidos, desde, hasta, completo):
    """-> (lista [(id, url)] sin repetir, ¿se leyeron bien todos los listados?)"""
    nuevas, vistos, ok = {}, set(), True

    def recorrer(titulo, ruta_pag):
        nonlocal ok
        n, sumados, propios = 1, 0, set()
        while True:
            ids = sitio.ids_listado(ruta_pag(n))
            if ids is None:
                ok = False
                break
            if not set(ids) - propios:       # página vacía o repetida: se acabó
                break
            propios |= set(ids)
            for i, u in ids.items():
                if i not in vistos:
                    vistos.add(i)
                    if i not in conocidos:
                        nuevas[i] = u
                        sumados += 1
            if len(ids) < 20:                # página incompleta = la última
                break
            n += 1
        print(f"   {titulo}: {len(propios)} productos, {sumados} nuevos", flush=True)

    if completo:
        recorrer("Todos los productos", lambda n: f"/Products/list-r{n}.html")
    else:
        d = desde
        while d <= hasta:
            recorrer(d.isoformat(), lambda n, d=d: f"/Daily-{d.isoformat()}/list-r{n}.html")
            d += dt.timedelta(days=1)
        recorrer("New Arrivals", lambda n: NEW_ARRIVALS.format(pag="" if n == 1 else f"-{n}"))
    return sorted(nuevas.items(), key=lambda x: int(x[0])), ok


# ------------------------------------------------------------- revisión de fotos
def urls_conocidas(estado):
    """id -> url del proveedor, desde el estado y los reportes de corridas anteriores."""
    urls = {}
    rep = os.path.join(RAIZ, "reportes")
    for f in sorted(os.listdir(rep)) if os.path.isdir(rep) else []:
        if f.startswith("nuevas_") and f.endswith(".csv"):
            with open(os.path.join(rep, f), encoding="utf-8-sig") as fh:
                for r in csv.DictReader(fh, delimiter=";"):
                    if r.get("id") and r.get("url"):
                        urls[r["id"]] = r["url"]
    urls.update(estado.get("urls", {}))
    return urls


def ultima_corrida():
    rep = os.path.join(RAIZ, "reportes")
    fs = sorted(f for f in os.listdir(rep) if f.startswith("nuevas_") and f.endswith(".csv")) if os.path.isdir(rep) else []
    if not fs:
        return []
    with open(os.path.join(rep, fs[-1]), encoding="utf-8-sig") as fh:
        return [r["id"] for r in csv.DictReader(fh, delimiter=";") if r.get("id")]


def hoja_revision(productos, titulo):
    """reportes/revisar_fotos.html: todas las fotos nuevas en una sola página, para mirarlas."""
    import html
    rep = os.path.join(RAIZ, "reportes")
    os.makedirs(rep, exist_ok=True)
    tarjetas = "".join(
        f'<a href="../?p={html.escape(p["item_no"])}" target="_blank"><img loading="lazy" '
        f'src="../img/g/{html.escape(p["item_no"])}/1.webp"><b>{html.escape(p["item_no"])}</b>'
        f'<span>{html.escape(p["nombre"])}</span><i>${p["precio"]:,}</i></a>' for p in productos)
    with open(os.path.join(rep, "revisar_fotos.html"), "w", encoding="utf-8") as fh:
        fh.write(f"""<!doctype html><meta charset=utf-8><title>Revisar fotos</title><style>
body{{font:14px system-ui;background:#111;color:#eee;margin:20px}}h1{{font-size:20px}}
div{{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:12px}}
a{{background:#1c1c1c;border-radius:8px;padding:8px;color:#eee;text-decoration:none;display:flex;flex-direction:column;gap:4px}}
img{{width:100%;aspect-ratio:1;object-fit:contain;background:#fff;border-radius:6px}}b{{color:#e5b94e}}i{{color:#aaa}}
</style><h1>{html.escape(titulo)} · {len(productos)} productos</h1>
<p>Si alguna foto no es la camiseta, corra:  python herramientas/traer_nuevas.py --rehacer-fotos ID</p>
<div>{tarjetas}</div>""")
    return "reportes/revisar_fotos.html"


def rehacer_fotos(ids, estado, a):
    urls = urls_conocidas(estado)
    filas = {id_de_carpeta(f[5]): f for f in filas_excel() if f[5]}
    faltan = [i for i in ids if i not in urls]
    if faltan:
        print("No tengo la dirección del proveedor de:", ", ".join(faltan))
    sitio = Sitio(a.base, a.pausa, a.mostrar)
    listos = []
    try:
        for i in [x for x in ids if x in urls]:
            p = sitio.producto(urls[i])
            if not p:
                print(f"   {i}  ✗ no abrió; inténtelo más tarde")
                continue
            fotos = p["fotos"][:a.max_fotos] if a.max_fotos > 0 else p["fotos"]
            datos = [d for d in (sitio.bajar(u, urls[i]) for u in fotos) if d]
            if not datos:
                print(f"   {i}  ✗ sin foto")
                continue
            destino = os.path.join(IMG, i)
            shutil.rmtree(destino, ignore_errors=True)
            for n, d in enumerate(datos, 1):
                guardar_webp(d, os.path.join(destino, f"{n}.webp"))
            print(f"   {i}  ✔ {len(datos)} foto(s)  {p['nombre']}")
            f = filas.get(i)
            listos.append({"item_no": i, "nombre": f[3] if f else p["nombre"],
                           "precio": f[4] if f and f[4] else precio_cop(p["usd"])})
    finally:
        sitio.cerrar()
    if listos:
        subprocess.run([sys.executable, os.path.join(RAIZ, "herramientas", "actualizar_catalogo.py"),
                        "--excel", EXCEL, "--raiz", RAIZ, "--optimizar", "--ancho-mini", "0",
                        "--ancho-galeria", str(ANCHO), "--calidad", str(CALIDAD)], check=True,
                       stdout=subprocess.DEVNULL)
        print("\nRevise las fotos en  http://localhost:8000/" + hoja_revision(listos, "Fotos rehechas"))


# ---------------------------------------------------------------------- principal
def main():
    ap = argparse.ArgumentParser(description="Trae solo las camisetas nuevas de kitjj3.com al catálogo")
    ap.add_argument("--solo-ver", action="store_true", help="Lista las nuevas sin cambiar nada.")
    ap.add_argument("--desde", help="Fecha inicial AAAA-MM-DD (por defecto, la última corrida).")
    ap.add_argument("--completo", action="store_true", help="Revisa todos los listados del sitio.")
    ap.add_argument("--max-productos", type=int, default=0, help="Límite de productos (0 = todos).")
    ap.add_argument("--max-fotos", type=int, default=1, help="Fotos por producto (def. 1; 0 = todas).")
    ap.add_argument("--pausa", type=float, default=1.0, help="Segundos entre páginas (def. 1).")
    ap.add_argument("--mostrar", action="store_true", help="Mostrar el navegador.")
    ap.add_argument("--rehacer-fotos", metavar="IDS",
                    help='Vuelve a bajar la foto de esos ids (separados por coma) o de "ultima" corrida.')
    ap.add_argument("--base", default=BASE, help=argparse.SUPPRESS)
    a = ap.parse_args()

    for mod, pip in (("openpyxl", "openpyxl"), ("PIL", "pillow"), ("playwright", "playwright")):
        try:
            __import__(mod)
        except ImportError:
            sys.exit(f"Falta {pip}:  pip install playwright openpyxl pillow")
    if not os.path.isfile(EXCEL):
        sys.exit(f"No encuentro {EXCEL}")
    if not a.solo_ver:
        try:                     # en Windows falla si el Excel está abierto
            with open(EXCEL, "r+b"):
                pass
        except OSError:
            sys.exit("Cierre productos.xlsx antes de continuar.")

    estado = leer_json(ESTADO, {})
    if a.rehacer_fotos:
        ids = ultima_corrida() if a.rehacer_fotos.strip().lower() == "ultima" else \
            [x.strip() for x in a.rehacer_fotos.split(",") if x.strip()]
        rehacer_fotos(ids, estado, a)
        return
    equivalencias = estado.get("equivalencias", {})     # id de la URL -> Item NO. cuando son distintos
    pendientes = dict(estado.get("pendientes", {}))     # los que fallaron la vez pasada
    filas = filas_excel()
    conocidos = {id_de_carpeta(f[5]) for f in filas if f[5]}
    conocidos |= {str(p[0]) for p in leer_json(CATALOGO, {"p": []})["p"]}
    conocidos |= {k for k, v in equivalencias.items() if v in conocidos}
    print(f"En el catálogo ya hay {len(conocidos):,} productos: esos no se vuelven a consultar.")

    hoy = dt.date.today()
    if a.desde:
        desde = dt.date.fromisoformat(a.desde)
    elif estado.get("ultima_revision"):
        desde = dt.date.fromisoformat(estado["ultima_revision"]) - dt.timedelta(days=DIAS_REPASO)
    else:
        desde = dt.date.fromisoformat(PRIMERA_FECHA)

    sitio = Sitio(a.base, a.pausa, a.mostrar)
    hechos, fallos, sin_guardar, revisar = [], {}, [], []
    interrumpido = corte_peso = False
    ok = False
    try:
        print("Buscando productos nuevos…" if a.completo else f"Buscando lo creado desde {desde}…")
        # +1 día: el proveedor está en China y allá ya puede ser mañana
        nuevas, ok = buscar_nuevas(sitio, conocidos, desde, hoy + dt.timedelta(days=1), a.completo)
        encontrados = dict(nuevas)
        for i, u in pendientes.items():
            if i not in conocidos:
                encontrados.setdefault(i, u)
        cola = sorted(encontrados.items(), key=lambda x: int(x[0]))
        print(f"\n== {len(cola)} productos nuevos ==")
        if a.solo_ver:
            for i, u in cola:
                slug = unquote(urlparse(u).path).strip("/")
                print(f"   {i}  {limpiar_nombre(PID_RE.sub('', slug).replace('-', ' '))}")
            return
        total_nuevas = len(cola)
        if a.max_productos:
            cola = cola[:a.max_productos]
        cats = Categorias(filas)
        peso = peso_img_mb()

        def guardar():
            if sin_guardar:
                agregar_al_excel(sin_guardar)
                sin_guardar.clear()
            estado.update(equivalencias=equivalencias, pendientes=fallos)
            escribir_json(ESTADO, estado)

        try:
            for k, (pid, url) in enumerate(cola, 1):
                if peso > LIMITE_MB - 5:
                    corte_peso = True
                    print(f"\n⚠ Las fotos ya pesan {peso:,.0f} MB y GitHub Pages admite {LIMITE_MB} MB. Paro aquí.")
                    break
                p = sitio.producto(url)
                if not p:
                    print(f"[{k}/{len(cola)}] {pid}  ✗ no abrió bien; se reintenta la próxima vez")
                    fallos[pid] = url
                    continue
                if p["item_no"] != pid:
                    equivalencias[pid] = p["item_no"]
                if p["item_no"] in conocidos:
                    print(f"[{k}/{len(cola)}] {pid}  = {p['item_no']}, ya estaba: se omite")
                    continue
                destino = os.path.join(IMG, p["item_no"])
                fotos = p["fotos"][:a.max_fotos] if a.max_fotos > 0 else p["fotos"]
                n = 0
                for u in fotos:
                    datos = sitio.bajar(u, url)
                    if not datos:
                        continue
                    try:
                        guardar_webp(datos, os.path.join(destino, f"{n + 1}.webp"))
                        n += 1
                        peso += os.path.getsize(os.path.join(destino, f"{n}.webp")) / 1048576
                    except Exception as e:
                        print(f"   ! foto ilegible {u}: {e}")
                if not n:
                    print(f"[{k}/{len(cola)}] {pid}  ✗ sin foto; se reintenta la próxima vez")
                    fallos[pid] = url
                    shutil.rmtree(destino, ignore_errors=True)
                    continue
                ruta = " > ".join(p["migas"])
                cat, sub, seguro = cats.asignar(p["migas"], p["nombre"])
                p.update(categoria=cat, subcategoria=sub, ruta=ruta, precio=precio_cop(p["usd"]),
                         carpeta="/".join(["salida", "imagenes"] + [nombre_seguro(m) for m in p["migas"]]
                                          + [p["item_no"]]))
                if not seguro:
                    revisar.append(p)
                conocidos |= {pid, p["item_no"]}
                estado.setdefault("urls", {})[p["item_no"]] = url
                hechos.append(p)
                sin_guardar.append(p)
                print(f"[{k}/{len(cola)}] {p['item_no']}  {p['nombre']}\n"
                      f"        {cat} / {sub} · US$ {p['usd']:.2f} → ${p['precio']:,} · {n} foto(s)", flush=True)
                if len(sin_guardar) >= 25:
                    guardar()
        except KeyboardInterrupt:
            interrumpido = True
            print("\nInterrumpido: se guarda lo avanzado. Vuelva a correrlo para continuar.")
        # Los pendientes que no alcanzaron a procesarse no se pierden
        for i, u in pendientes.items():
            if i not in conocidos and equivalencias.get(i) not in conocidos:
                fallos.setdefault(i, u)
        # La fecha solo avanza si se revisó todo; si no, la próxima vez se vuelve a mirar
        completo = ok and not interrumpido and not corte_peso and len(cola) == total_nuevas
        if completo and not (a.desde and desde > dt.date.fromisoformat(
                estado.get("ultima_revision", PRIMERA_FECHA))):
            estado["ultima_revision"] = hoy.isoformat()
        guardar()
    except KeyboardInterrupt:
        print("\nInterrumpido antes de terminar la búsqueda: no se cambió nada.")
        return
    finally:
        sitio.cerrar()

    if hechos:
        rep = os.path.join(RAIZ, "reportes")
        os.makedirs(rep, exist_ok=True)
        ruta_rep = os.path.join(rep, f"nuevas_{dt.datetime.now():%Y-%m-%d_%H%M}.csv")
        dudosos = {p["item_no"] for p in revisar}
        with open(ruta_rep, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["id", "nombre", "categoria", "subcategoria", "ruta", "usd", "precio venta",
                        "revisar categoria", "url"])
            for p in hechos:
                w.writerow([p["item_no"], p["nombre"], p["categoria"], p["subcategoria"], p["ruta"],
                            p["usd"], p["precio"], "SI" if p["item_no"] in dudosos else "", p["url"]])
        print("\nActualizando el catálogo…")
        subprocess.run([sys.executable, os.path.join(RAIZ, "herramientas", "actualizar_catalogo.py"),
                        "--excel", EXCEL, "--raiz", RAIZ, "--optimizar", "--ancho-mini", "0",
                        "--ancho-galeria", str(ANCHO), "--calidad", str(CALIDAD)], check=True)
        print(f"\nReporte: reportes/{os.path.basename(ruta_rep)}")
        print("Revise las fotos en  http://localhost:8000/" + hoja_revision(hechos, "Productos nuevos"))
    print(f"\n✔ {len(hechos)} productos nuevos agregados · {len(fallos)} pendientes por reintentar"
          + (f" · {len(revisar)} con categoría por revisar" if revisar else ""))
    if not ok:
        print("⚠ Algún listado no abrió: vuelva a correrlo más tarde para no perder productos.")
    if hechos:
        print(f"Fotos del sitio: {peso_img_mb():,.0f} MB de {LIMITE_MB} MB que admite GitHub Pages.")


if __name__ == "__main__":
    main()
