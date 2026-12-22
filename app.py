"""Carta PDF a Excel de menú.

Sube la carta de un restaurante en PDF, Gemini (plan gratuito de Google AI Studio) lee cada página
y se descarga un Excel con 4 hojas: jerarquia productos, productos,
jerarquia extras y extras.

Configuración (variables de entorno o secretos de Streamlit):
  GEMINI_API_KEY     clave gratuita de Google AI Studio (obligatoria)
  APP_PASSWORD       contraseña para entrar a la página (opcional, recomendada)
  GEMINI_MODEL       modelo a usar (opcional, por defecto gemini-flash-latest)
  SECONDS_BETWEEN    segundos de espera entre páginas (opcional, por defecto 13)
"""
import base64
import io
import json
import os
import re
import unicodedata

import time

from google import genai
from google.genai import errors, types
import openpyxl
import pymupdf
import streamlit as st
from openpyxl.styles import Font

# ---------------------------------------------------------------- configuración
def secret(name, default=None):
    try:
        if name in st.secrets:
            return st.secrets[name]
    except Exception:
        pass
    return os.environ.get(name, default)

API_KEY = secret("GEMINI_API_KEY")
PASSWORD = secret("APP_PASSWORD")
MODEL = secret("GEMINI_MODEL", "gemini-flash-latest")
# si el modelo elegido no está disponible gratis, se prueba el siguiente
FALLBACK_MODELS = [MODEL] + [m for m in ("gemini-flash-latest", "gemini-3.6-flash", "gemini-3.5-flash",
                                         "gemini-3.5-flash-lite", "gemini-flash-lite-latest") if m != MODEL]
SECONDS_BETWEEN = float(secret("SECONDS_BETWEEN", 13))
MAX_PAGES = int(secret("MAX_PAGES", 30))

RULES = """Eres un analista que pasa cartas de restaurante a un sistema POS. Lee la imagen de UNA página de la carta (lee también el texto dentro de fotos, recuadros y tablas pequeñas) y devuelve SOLO JSON con esta forma:
{"categorias":[{"nombre":"BEBIDAS","padre":null},{"nombre":"CERVEZAS","padre":"BEBIDAS"}],
 "grupos":[{"nombre":"TAMAÑO MIXTA","min":1,"max":1,"multi":false,"opciones":[{"nombre":"PERSONAL","precio":20000}]}],
 "productos":[{"nombre":"SALCHIPAPA MIXTA","descripcion":"...","precio":0,"categoria":"SALCHIPAPAS","grupos":["TAMAÑO MIXTA","SALSAS SALCHIPAPA"]}]}
Reglas:
- Nombres de productos, categorías, grupos y opciones en MAYÚSCULAS, sin tildes (conserva la Ñ). Descripciones en texto normal, cortas, tomadas de la carta.
- Precios como número entero en pesos sin puntos ni símbolos ($ 15.000 -> 15000; "$ 44 mil" -> 44000).
- Categorías: el título de la sección. Usa subcategorías (padre) solo cuando la sección agrupa familias claras (ej. BEBIDAS > CERVEZAS, GASEOSAS Y AGUAS, LIMONADAS).
- Un producto con variantes de tamaño o porción que cambian el precio (Personal/Para 2/Para 4, Cuarto/Medio/Entero, Media/Botella/Copa, rangos de gramos): UN producto con precio 0 y un grupo obligatorio (min 1, max 1) con las opciones y su precio. Si otro producto tiene los mismos tamaños con precios distintos, crea un grupo propio por producto (ej. "TAMAÑO MIXTA", "TAMAÑO RANCHERA").
- Preparaciones distintas de un mismo plato que se listan con precio propio (ej. CHURRASCO ARGENTINO $33.000, CHURRASCO GRATINADO $33.000) van como productos separados con su precio, en una subcategoría con el nombre del plato si hay varios platos así.
- Elecciones sin costo que el cliente debe hacer (salsa, sabor, tipo de papa, proteína de un combo, con gas/sin gas, ajillo o apanado): grupo con opciones de precio 0. Obligatorio (min 1) si la carta dice "elige/escoge" o "X o Y"; si son opcionales usa min 0. max = cuántas puede elegir; si no se dice y son salsas/toppings opcionales, max = número de opciones.
- Si varios productos piden la misma elección pero en distinta cantidad (ej. 1 proteína, 2 proteínas), crea un grupo por cantidad: "PROTEINA PERRO (1)", "PROTEINAS PERRO (2)".
- Adiciones con precio (adición de carne, combo papa + gaseosa): grupo opcional (min 0) con las opciones y su precio, asignado a los productos a los que aplica.
- Lo que el plato trae siempre (acompañamientos fijos, juguete del menú infantil) va en la descripción, no como grupo.
- Bebidas con tamaño distinto (Coca-Cola 250 ml y 400 ml) van como productos separados con el tamaño en el nombre.
- Ignora avisos legales (propina, alergias) salvo para la descripción del producto afectado.
- No inventes nada que no esté en la página. Si la página no tiene productos (portada, contraportada), devuelve listas vacías.
- Reutiliza EXACTAMENTE los nombres de categorías y grupos ya existentes cuando correspondan."""

HEAD = {
    "jp": ["ID Jerarquia", "ID Nodo **", "Nombre Jerarquía Producto *", "ID nodo padre", "Visible a Clientes *", "Fotos", "Orden"],
    "pr": ["ID Producto **", "Nombre producto *", "Descripción", "Precio Base", "Costo", "Estado", "Jerarquías de Producto *", "Jerarquía de Extras *", None],
    "je": ["ID Jerarquia", "ID Nodo **", "Nombre Jerarquía Producto *", "ID nodo padre", "Visible a Clientes *", "Min", "Max", "Multi", "Orden"],
    "ex": ["ID Producto **", "Nombre producto *", "Descripción", "Precio Base", "Costo", "Estado", "Jerarquía de Extras *", None],
}
SHEETS = [("jerarquia productos ", "jp", "Categorías"), ("productos", "pr", "Productos"),
          ("jerarquia extras", "je", "Categorías modificadoras"), ("extras", "ex", "Modificadores")]

# ---------------------------------------------------------------- utilidades
def up(s):
    s = str(s or "").strip().upper().replace("Ñ", "\0")
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s.replace("\0", "Ñ"))

def num(v):
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v or "").lower()
    d = re.sub(r"[^\d]", "", s)
    if not d:
        return 0
    return int(d) * 1000 if "mil" in s and int(d) < 10000 else int(d)

def parse_json(text):
    text = re.sub(r"```(?:json)?", "", text or "", flags=re.I)
    a, b = text.find("{"), text.rfind("}")
    if a < 0 or b <= a:
        raise ValueError("Gemini no devolvió datos legibles")
    return json.loads(text[a:b + 1])

def render_pages(pdf_bytes):
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    pages = []
    for page in doc:
        scale = min(3, 1600 / max(page.rect.width, page.rect.height))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
        pages.append({"jpg": pix.tobytes("jpeg", jpg_quality=85), "text": page.get_text()[:12000]})
    return pages

class QuotaExhausted(Exception):
    pass


def is_quota_zero(e):
    txt = str(e).lower().replace(" ", "")
    return "limit:0" in txt or "'limit':0" in txt


def ask_gemini(client, model, page, prompt, notify):
    """Una consulta con reintentos por límite de velocidad (429) y errores temporales."""
    wait = 30
    for attempt in range(5):
        try:
            resp = client.models.generate_content(
                model=model,
                contents=[types.Part.from_bytes(data=page["jpg"], mime_type="image/jpeg"), prompt],
                config=types.GenerateContentConfig(response_mime_type="application/json",
                                                   max_output_tokens=16000, temperature=0.1))
            return parse_json(resp.text)
        except errors.ClientError as e:
            if e.code == 429:
                if is_quota_zero(e):
                    raise QuotaExhausted(str(e))
                if "per day" in str(e).lower() or "perday" in str(e).lower():
                    raise QuotaExhausted("Se agotó el cupo gratuito del día. Intenta mañana.")
                notify(f"Límite gratuito por minuto alcanzado; esperando {wait} s…")
                time.sleep(wait)
                wait = min(wait * 2, 120)
                continue
            raise
        except errors.ServerError as e:
            notify(f"Google respondió con un error temporal; reintentando en {wait} s…")
            time.sleep(wait)
            continue
        except (ValueError, json.JSONDecodeError):
            if attempt >= 1:
                raise
    raise RuntimeError("Google no respondió después de varios intentos")


def read_page(client, page, i, n, known, notify):
    prompt = (RULES + f"\n\nEsta es la página {i} de {n}.\n"
              f"Categorías ya existentes: {json.dumps(known['cats'], ensure_ascii=False)}\n"
              f"Grupos ya existentes: {json.dumps(known['groups'], ensure_ascii=False)}\n")
    if page["text"].strip():
        prompt += ("\nTexto extraído de la página (sin formato; úsalo para confirmar nombres y precios, "
                   "y guíate por la imagen para saber qué precio va con qué producto):\n" + page["text"])
    prompt += "\nDevuelve solo el JSON, sin texto antes ni después."
    while True:
        model = st.session_state.get("model", FALLBACK_MODELS[0])
        try:
            return ask_gemini(client, model, page, prompt, notify)
        except (QuotaExhausted, errors.ClientError) as e:
            code = getattr(e, "code", 429)
            if isinstance(e, QuotaExhausted) and "del día" in str(e):
                raise
            if code in (404, 429) or (code == 400 and "model" in str(e).lower()):
                idx = FALLBACK_MODELS.index(model) if model in FALLBACK_MODELS else -1
                if idx + 1 < len(FALLBACK_MODELS):
                    st.session_state.model = FALLBACK_MODELS[idx + 1]
                    notify(f"El modelo {model} no está disponible gratis; probando {st.session_state.model}…")
                    continue
                raise RuntimeError("Ningún modelo gratuito de Gemini está disponible para esta clave.") from e
            raise

# ---------------------------------------------------------------- unir y armar el Excel
def merge(acc, v):
    for c in v.get("categorias") or []:
        n = up(c.get("nombre"))
        if n and n not in acc["cats"]:
            acc["cats"][n] = {"name": n, "parent": up(c.get("padre")) or None}
    for g in v.get("grupos") or []:
        n = up(g.get("nombre"))
        if not n or n in acc["groups"]:
            continue
        opts = [{"name": up(o.get("nombre")), "price": num(o.get("precio"))} for o in g.get("opciones") or []]
        mn = num(g.get("min"))
        acc["groups"][n] = {"name": n, "min": mn, "max": max(num(g.get("max")), mn, 1),
                            "multi": 1 if g.get("multi") else 0, "opts": [o for o in opts if o["name"]]}
    for p in v.get("productos") or []:
        n = up(p.get("nombre"))
        if not n:
            continue
        cat = up(p.get("categoria")) or "OTROS"
        acc["cats"].setdefault(cat, {"name": cat, "parent": None})
        acc["prods"].append({"name": n, "desc": (str(p.get("descripcion") or "").strip() or None),
                             "price": num(p.get("precio")), "cat": cat,
                             "groups": [up(x) for x in p.get("grupos") or [] if up(x)]})

def build(acc):
    cats = acc["cats"]
    for c in list(cats.values()):
        if c["parent"] and c["parent"] not in cats:
            cats[c["parent"]] = {"name": c["parent"], "parent": None}
    cats.setdefault("OTROS", {"name": "OTROS", "parent": None})
    allc = list(cats.values())
    tops = [c for c in allc if not c["parent"] or c["parent"] == c["name"]]
    tops.sort(key=lambda c: c["name"] == "OTROS")
    code, jp = {}, [["AB.", 0, "Todos los Productos", None, 1, None, 10]]
    for i, t in enumerate(tops, 1):
        cid = f"AB.{i * 10:03d}"
        code[t["name"]] = cid
        jp.append([cid, i * 10, t["name"], "AB.", 1, None, i * 10])
        subs = [c for c in allc if c["parent"] == t["name"] and c is not t]
        for k, s in enumerate(subs, 1):
            sid = f"{cid}{k:03d}"
            code[s["name"]] = sid
            jp.append([sid, k, s["name"], cid, 1, None, k * 10])
    for c in allc:  # padres en cadena de más de 2 niveles: se cuelgan de la raíz
        if c["name"] not in code:
            n = (len(tops) + 1) * 10
            tops.append(c)
            code[c["name"]] = f"AB.{n:03d}"
            jp.append([code[c["name"]], n, c["name"], "AB.", 1, None, n])

    gcode, je, ex = {}, [["BA.", 0, "Todos los Extras, Complementos y Agregados", None, 0, 0, 0, 0, 10]], []
    for i, g in enumerate(acc["groups"].values(), 1):
        gid = f"BA.{i * 10:03d}"
        gcode[g["name"]] = gid
        je.append([gid, i * 10, g["name"], "BA.", 1, g["min"], g["max"], g["multi"], i * 10])
        for o in g["opts"]:
            ex.append([f"REX{1000 + len(ex)}", o["name"], None, o["price"], 0, 1, gid, 0])

    seen, pr = set(), []
    for p in acc["prods"]:
        key = (p["name"], p["cat"])
        if key in seen:
            continue
        seen.add(key)
        gs = [gcode[g] for g in p["groups"] if g in gcode]
        pr.append([f"R{1000 + len(pr)}", p["name"], p["desc"], p["price"], 0, 1, code[p["cat"]],
                   ",".join(gs) or None, 0])
    note = "Uso interno no cambiar codigo ni usar para otro producto"
    pr.append(["TOTEATDVYCOST", "Costo Delivery", note, None, 0, 0, code["OTROS"], None, 0])
    pr.append(["TOTEATDVYERROR", "Producto ERROR Integraciones", note, None, 0, 0, None, None, 0])
    return {"jp": jp, "pr": pr, "je": je, "ex": ex}

def to_xlsx(res):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, k, _ in SHEETS:
        ws = wb.create_sheet(name)
        ws.append(HEAD[k])
        for c in ws[1]:
            c.font = Font(name="Arial", bold=True)
        for r in res[k]:
            ws.append(r)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = Font(name="Arial")
        for j, w in enumerate([16, 36, 60 if k == "pr" else 34] + [14] * 6, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ---------------------------------------------------------------- interfaz
def main():
    st.set_page_config(page_title="Carta PDF a Excel", page_icon="📄", layout="wide")
    st.title("Carta en PDF a Excel de menú")
    st.write("Sube la carta del restaurante. Gemini lee cada página, incluidas las imágenes, y arma el Excel "
             "con categorías, productos, categorías modificadoras y modificadores.")

    if not API_KEY:
        st.error("Falta configurar GEMINI_API_KEY.")
        st.stop()
    if PASSWORD and not st.session_state.get("ok"):
        pw = st.text_input("Contraseña", type="password")
        if st.button("Entrar"):
            if pw == PASSWORD:
                st.session_state.ok = True
                st.rerun()
            st.error("Contraseña incorrecta.")
        st.stop()

    res = st.session_state.get("res")
    if res:
        show_results(res)
        st.divider()
        st.subheader("Procesar otra carta")

    f = st.file_uploader("PDF de la carta", type=["pdf"])
    if f and st.button("Procesar carta", type="primary"):
        try:
            process(f)
        except Exception as e:  # nunca fallar en silencio
            st.error("Ocurrió un error inesperado. Copia este mensaje y envíalo para revisarlo:")
            st.exception(e)
            st.stop()
        st.rerun()  # vuelve a dibujar la página con el resultado arriba


def process(f):
    try:
        pages = render_pages(f.getvalue())
    except Exception as e:
        st.error(f"No se pudo abrir el PDF: {e}")
        st.stop()
    if not pages:
        st.error("El PDF no tiene páginas.")
        st.stop()
    if len(pages) > MAX_PAGES:
        st.error(f"El PDF tiene {len(pages)} páginas; el máximo es {MAX_PAGES}.")
        st.stop()
    client = genai.Client(api_key=API_KEY, http_options=types.HttpOptions(timeout=180_000))
    info = st.empty()
    acc = {"cats": {}, "groups": {}, "prods": []}
    bar, fails = st.progress(0.0, "Empezando…"), []
    fname = "Menu " + re.sub(r"\.pdf$", "", f.name, flags=re.I) + ".xlsx"
    cols = st.columns(min(len(pages), 6))
    for i, pg in enumerate(pages):
        if i:
            bar.progress(i / len(pages), f"Esperando {SECONDS_BETWEEN:.0f} s por el límite gratuito…")
            time.sleep(SECONDS_BETWEEN)
        bar.progress(i / len(pages), f"Gemini está leyendo la página {i + 1} de {len(pages)}…")
        known = {"cats": [f"{c['parent']} > {c['name']}" if c["parent"] else c["name"] for c in acc["cats"].values()],
                 "groups": list(acc["groups"])}
        before = len(acc["prods"])
        stop = False
        try:
            merge(acc, read_page(client, pg, i + 1, len(pages), known, info.info))
            mark = f"✅ {len(acc['prods']) - before} productos"
        except errors.ClientError as e:
            if e.code in (400, 401, 403) and "key" in str(e).lower():
                st.error(f"La clave de Gemini no es válida o no tiene permiso: {e}")
                st.stop()
            fails.append(f"Página {i + 1}: {e}")
            mark = "❌ error"
        except QuotaExhausted as e:
            fails.append(f"Página {i + 1}: {e}")
            mark, stop = "❌ sin cupo", True
        except Exception as e:
            fails.append(f"Página {i + 1}: {type(e).__name__}: {e}")
            mark = "❌ error"
        cols[i % len(cols)].image(pg["jpg"], caption=f"Pág. {i + 1} · {mark}", width=110)
        # se guarda después de cada página: si algo se corta, lo leído no se pierde
        st.session_state.res = build(acc)
        st.session_state.fname = fname
        st.session_state.fails = fails
        st.session_state.model_used = st.session_state.get("model", FALLBACK_MODELS[0])
        if stop:
            break
    bar.progress(1.0, "Listo")
    info.empty()


def show_results(res):
    n_prod = len(res["pr"]) - 2
    for msg in st.session_state.get("fails", []):
        st.warning(msg)
    if n_prod == 0:
        st.error("Gemini no encontró productos en la carta. Revisa los avisos de arriba; si no hay ninguno, "
                 "envía el PDF para revisarlo.")
    else:
        st.success(f"Listo: {n_prod} productos encontrados en {st.session_state.get('fname', 'la carta')[5:-5]}.")
    st.download_button("⬇️ Descargar Excel", to_xlsx(res), file_name=st.session_state.get("fname", "Menu.xlsx"),
                       type="primary", width='stretch',
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    counts = [len(res["jp"]) - 1, n_prod, len(res["je"]) - 1, len(res["ex"])]
    for c, (_, _, label), n in zip(st.columns(4), SHEETS, counts):
        c.metric(label, n)
    for tab, (_, k, _) in zip(st.tabs([s[2] for s in SHEETS]), SHEETS):
        tab.dataframe([dict(zip([h or "" for h in HEAD[k]], r)) for r in res[k]], width='stretch')
    st.caption(f"Modelo: {st.session_state.get('model_used', MODEL)}. Revisa precios y nombres antes de cargar "
               "el archivo: Gemini puede equivocarse con letra pequeña.")

if __name__ == "__main__":
    main()
