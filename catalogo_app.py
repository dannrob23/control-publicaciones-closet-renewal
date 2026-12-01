import os
import re
import json
import shutil
import random
import subprocess
import sys
import zipfile
from datetime import date, datetime
from io import BytesIO

import pandas as pd
import requests
import streamlit as st
from PIL import Image


# ================= CONSTANTES =================
CSV_FILE = "catalogo.csv"
GSHEETS_CONFIG_FILE = "gsheets_config.json"
BASE_DIR = "inventario"
DISP_DIR = os.path.join(BASE_DIR, "DISPONIBLES")
VEND_DIR = os.path.join(BASE_DIR, "VENDIDOS")
RESUBIR_DIR = os.path.join(BASE_DIR, "LOTE_RESUBIR_LIMPIO")

# Asegurar existencia de directorios base
os.makedirs(DISP_DIR, exist_ok=True)
os.makedirs(VEND_DIR, exist_ok=True)
os.makedirs(RESUBIR_DIR, exist_ok=True)

# Columnas oficiales del catálogo maestro
COLUMNS = [
    "SKU", "Estado", "Titulo", "Precio", "Categoria",
    "Condicion", "Descripcion", "Etiquetas", "Ruta_Fotos", "Fecha_Ultima_Pub"
]

# Categorías exactas de Facebook Marketplace
CATEGORIAS_FB = [
    "Ropa y calzado de hombre",
    "Ropa y calzado de mujer",
    "Accesorios",
    "Bolsos y equipaje",
    "Juegos y juguetes",
    "Libros, películas y música",
    "Hogar y jardín",
    "Salud y belleza",
    "Bebés y niños",
    "Electrónica y computación",
    "Deportes y actividades al aire libre"
]

# Condiciones exactas de Facebook Marketplace
CONDICIONES_FB = [
    "Nuevo",
    "Usado - Como nuevo",
    "Usado - Buen estado",
    "Usado - Aceptable"
]

APPS_SCRIPT_CODE = """function getCatalogoSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Catalogo");
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName("Catalogo");
  }
  return sheet;
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var rows = payload.rows || [];
    var sheet = getCatalogoSheet();
    sheet.clearContents();
    if (rows.length > 0) {
      sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
      var header = sheet.getRange(1, 1, 1, rows[0].length);
      header.setFontWeight("bold").setBackground("#1f2937").setFontColor("#ffffff");
      sheet.setFrozenRows(1);
    }
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", count: Math.max(0, rows.length - 1) }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    var sheet = getCatalogoSheet();
    var values = sheet.getDataRange().getValues();
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", rows: values }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}"""


# ================= FUNCIONES DE UTILIDAD =================

def format_cop(valor: int) -> str:
    """Formatea un número entero a pesos colombianos con separador de miles: $45.000 COP."""
    try:
        val_int = int(valor)
        return f"${val_int:,.0f} COP".replace(",", ".")
    except (ValueError, TypeError):
        return "$0 COP"


def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza columnas y tipos del catálogo."""
    out = df.copy()
    for col in COLUMNS:
        if col not in out.columns:
            out[col] = ""
    out = out[COLUMNS]
    out["Precio"] = pd.to_numeric(out["Precio"], errors="coerce").fillna(0).astype(int)
    out["Estado"] = out["Estado"].astype(str).str.strip().str.upper()
    out["Estado"] = out["Estado"].replace({"": "DISPONIBLE", "NAN": "DISPONIBLE"})
    out["SKU"] = out["SKU"].astype(str).str.strip()
    return out.fillna("")


def load_data() -> pd.DataFrame:
    """Carga catalogo.csv asegurando codificación utf-8-sig y estructura correcta."""
    if not os.path.exists(CSV_FILE):
        df = pd.DataFrame(columns=COLUMNS)
        df.to_csv(CSV_FILE, index=False, encoding="utf-8-sig")
        return df

    try:
        df = pd.read_csv(CSV_FILE, encoding="utf-8-sig")
    except UnicodeDecodeError:
        df = pd.read_csv(CSV_FILE, encoding="utf-8")

    return normalize_dataframe(df)


def save_data(df: pd.DataFrame):
    """Guarda el DataFrame en catalogo.csv usando utf-8-sig para máxima compatibilidad."""
    df_to_save = normalize_dataframe(df)
    df_to_save.to_csv(CSV_FILE, index=False, encoding="utf-8-sig")


def asegurar_carpetas_catalogo(df: pd.DataFrame):
    """Garantiza que existan las subcarpetas DISPONIBLES/VENDIDOS para cada SKU del catálogo."""
    for _, r in df.iterrows():
        sku = str(r["SKU"]).strip()
        if not sku:
            continue
        base = DISP_DIR if str(r["Estado"]).upper() == "DISPONIBLE" else VEND_DIR
        os.makedirs(os.path.join(base, sku), exist_ok=True)


def next_sku(df: pd.DataFrame) -> str:
    """Calcula automáticamente el siguiente código consecutivo SKU-XXX."""
    nums = []
    for s in df["SKU"].astype(str):
        m = re.search(r"SKU-(\d+)", s, re.IGNORECASE)
        if m:
            nums.append(int(m.group(1)))
    nxt = max(nums, default=0) + 1
    return f"SKU-{nxt:03d}"


def sanear_y_guardar_imagen(pil_img: Image.Image, dest_path: str):
    """
    Elimina metadatos EXIF y altera imperceptiblemente 1 píxel
    en la esquina superior izquierda para forzar un hash SHA256 completamente nuevo.
    """
    os.makedirs(os.path.dirname(os.path.abspath(dest_path)), exist_ok=True)
    img = pil_img.convert("RGB")
    px = img.load()
    r, g, b = px[0, 0]
    px[0, 0] = ((r + random.randint(1, 4)) % 256, g, b)
    img.save(dest_path, "JPEG", quality=92, optimize=True)


def open_folder_os(path: str):
    """Abre la carpeta en el explorador local si se ejecuta en escritorio, o informa en la nube."""
    abs_path = os.path.abspath(path)
    os.makedirs(abs_path, exist_ok=True)
    try:
        if sys.platform.startswith("win") or os.name == "nt":
            subprocess.Popen(["explorer", abs_path])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", abs_path])
        elif os.environ.get("DISPLAY"):
            subprocess.Popen(["xdg-open", abs_path])
        else:
            st.info(f"Modo nube activo: usa el botón de descarga `.zip` para obtener los archivos de `{path}`.")
    except Exception as e:
        st.info(f"No se pudo abrir el explorador de archivos en este entorno ({e}). Usa la descarga `.zip`.")


def crear_zip_carpeta(folder_path: str) -> bytes:
    """Empaqueta una carpeta completa en un archivo ZIP en memoria para descarga."""
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(folder_path):
            for fn in sorted(files):
                full_path = os.path.join(root, fn)
                rel_path = os.path.relpath(full_path, folder_path)
                zf.write(full_path, arcname=rel_path)
    buf.seek(0)
    return buf.getvalue()


def mover_carpeta_inventario(sku: str, ruta_actual: str, destino_base: str) -> str:
    """Mueve físicamente la carpeta de imágenes entre DISPONIBLES y VENDIDOS."""
    nueva_ruta = os.path.join(destino_base, sku)
    abs_nueva_ruta = os.path.abspath(nueva_ruta)
    os.makedirs(abs_nueva_ruta, exist_ok=True)

    if ruta_actual and os.path.exists(ruta_actual):
        abs_actual = os.path.abspath(ruta_actual)
        if abs_actual != abs_nueva_ruta:
            for item in os.listdir(abs_actual):
                s_item = os.path.join(abs_actual, item)
                d_item = os.path.join(abs_nueva_ruta, item)
                if os.path.isfile(s_item):
                    if os.path.exists(d_item):
                        os.remove(d_item)
                    shutil.move(s_item, d_item)
            try:
                os.rmdir(abs_actual)
            except Exception:
                pass

    return nueva_ruta.replace("\\", "/")


# ================= PARSER DE DESCRIPCIÓN DE GEMINI =================

def _match_opcion(texto: str, opciones: list, default: str) -> str:
    """Busca la mejor coincidencia entre un texto y una lista oficial de opciones."""
    t = texto.strip().lower()
    if not t:
        return default
    for op in opciones:
        if op.lower() == t:
            return op
    for op in opciones:
        if op.lower() in t or t in op.lower():
            return op
    return default


def _inferir_categoria(texto: str) -> str:
    """Infiere la categoría de Facebook Marketplace a partir de palabras clave en el texto."""
    t = texto.lower()
    if any(w in t for w in ["mujer", "dama", "blusa", "vestido", "falda", "tacones", "femenin"]):
        return "Ropa y calzado de mujer"
    if any(w in t for w in ["hombre", "caballero", "masculin", "boxer", "corbata"]):
        return "Ropa y calzado de hombre"
    if any(w in t for w in ["gorra", "gafas", "reloj", "cinturon", "cinturón", "bufanda", "accesorio"]):
        return "Accesorios"
    if any(w in t for w in ["bolso", "morral", "maleta", "cartera", "mochila", "riñonera"]):
        return "Bolsos y equipaje"
    if any(w in t for w in ["rompecabezas", "juguete", "lego", "juego"]):
        return "Juegos y juguetes"
    if any(w in t for w in ["libro", "novela", "vinilo", "película", "pelicula"]):
        return "Libros, películas y música"
    return CATEGORIAS_FB[0]


def _inferir_condicion(texto: str) -> str:
    """Infiere la condición de Marketplace a partir de palabras clave."""
    t = texto.lower()
    if "como nuevo" in t or "impecable" in t or "excelente estado" in t or "10/10" in t or "9.5/10" in t:
        return "Usado - Como nuevo"
    if "nuevo con etiqueta" in t or "totalmente nuevo" in t or "sin usar" in t:
        return "Nuevo"
    if "aceptable" in t or "detalle" in t or "desgaste" in t:
        return "Usado - Aceptable"
    return "Usado - Buen estado"


def _extraer_precio_cop(texto: str, default: int = 40000) -> int:
    """Extrae un precio en COP desde formatos como '$45.000', '45000 COP', 'Precio: 45,000'."""
    # Buscar primero cerca de la palabra precio o con signo $
    patrones = [
        r"(?:precio|valor|costo)\s*[:\-]?\s*\$?\s*(\d{1,3}(?:[.,]\d{3})+|\d{4,7})",
        r"\$\s*(\d{1,3}(?:[.,]\d{3})+|\d{4,7})",
        r"(\d{1,3}(?:[.,]\d{3})+)\s*(?:cop|pesos)"
    ]
    for pat in patrones:
        m = re.search(pat, texto, re.IGNORECASE)
        if m:
            num_str = re.sub(r"[^\d]", "", m.group(1))
            if num_str:
                val = int(num_str)
                if 1000 <= val <= 50000000:
                    return val
    return default


def parsear_respuesta_gemini(texto_raw: str) -> dict:
    """
    Convierte la respuesta pegada desde una habilidad/Gem de Gemini en los campos del formulario.
    Soporta:
      1) JSON puro o dentro de bloque ```json ... ```
      2) Texto estructurado con etiquetas (Título:, Precio:, Categoría:, Condición:, Descripción:, Etiquetas:)
      3) Texto libre / publicación directa con título, cuerpo, precio y hashtags.
    """
    texto = (texto_raw or "").strip()
    resultado = {
        "Titulo": "",
        "Precio": 40000,
        "Categoria": CATEGORIAS_FB[0],
        "Condicion": CONDICIONES_FB[1],
        "Descripcion": "",
        "Etiquetas": ""
    }
    if not texto:
        return resultado

    # 1. Intentar detectar JSON
    json_match = re.search(r"\{[\s\S]*\}", texto)
    if json_match:
        try:
            data = json.loads(json_match.group(0))
            if isinstance(data, dict) and any(k.lower() in ("titulo", "título", "descripcion", "descripción") for k in data):
                norm = {k.lower(): v for k, v in data.items()}
                titulo = str(norm.get("titulo") or norm.get("título") or "").strip()[:58]
                precio_raw = str(norm.get("precio", 40000))
                precio_digits = re.sub(r"[^\d]", "", precio_raw)
                precio = int(precio_digits) if precio_digits else 40000
                cat = _match_opcion(str(norm.get("categoria") or norm.get("categoría") or ""), CATEGORIAS_FB, _inferir_categoria(texto))
                cond = _match_opcion(str(norm.get("condicion") or norm.get("condición") or ""), CONDICIONES_FB, _inferir_condicion(texto))
                desc = str(norm.get("descripcion") or norm.get("descripción") or "").strip()
                tags = norm.get("etiquetas") or norm.get("tags") or ""
                if isinstance(tags, list):
                    tags = ", ".join(str(x).strip().lower() for x in tags if str(x).strip())
                else:
                    tags = str(tags).strip().lower()
                return {
                    "Titulo": titulo,
                    "Precio": precio,
                    "Categoria": cat,
                    "Condicion": cond,
                    "Descripcion": desc,
                    "Etiquetas": tags
                }
        except Exception:
            pass

    # 2. Intentar detectar campos etiquetados (soporta **Campo:**, - Campo:, emojis, etc.)
    campo_regex = re.compile(
        r"^\s*(?:[-*•>#]+\s*)?(?:[^\w\sáéíóúñÁÉÍÓÚÑ]*\s*)?\*{0,2}"
        r"(t[ií]tulo|precio|categor[ií]a|condici[oó]n|estado|descripci[oó]n|etiquetas|tags|palabras\s*clave)"
        r"\*{0,2}\s*:\s*\*{0,2}(.*)$",
        re.IGNORECASE
    )

    secciones = {}
    clave_actual = None
    for linea in texto.splitlines():
        m = campo_regex.match(linea)
        if m:
            raw_key = m.group(1).lower()
            val_inline = m.group(2).strip().strip("*").strip()
            if "t" in raw_key and "tulo" in raw_key:
                clave_actual = "Titulo"
            elif "precio" in raw_key:
                clave_actual = "Precio"
            elif "categor" in raw_key:
                clave_actual = "Categoria"
            elif "condici" in raw_key or raw_key == "estado":
                clave_actual = "Condicion"
            elif "descripci" in raw_key:
                clave_actual = "Descripcion"
            else:
                clave_actual = "Etiquetas"
            secciones.setdefault(clave_actual, [])
            if val_inline:
                secciones[clave_actual].append(val_inline)
        elif clave_actual:
            secciones[clave_actual].append(linea)

    if secciones and ("Titulo" in secciones or "Descripcion" in secciones):
        titulo_txt = " ".join(secciones.get("Titulo", [])).strip()[:58]
        precio_txt = " ".join(secciones.get("Precio", []))
        cat_txt = " ".join(secciones.get("Categoria", []))
        cond_txt = " ".join(secciones.get("Condicion", []))
        desc_txt = "\n".join(secciones.get("Descripcion", [])).strip()
        tags_txt = " ".join(secciones.get("Etiquetas", [])).strip()

        # Limpiar hashtags en etiquetas si vinieran como #tag
        if tags_txt and "#" in tags_txt:
            hashtags = re.findall(r"#([\wáéíóúñÁÉÍÓÚÑ]+)", tags_txt)
            if hashtags:
                tags_txt = ", ".join(h.lower() for h in hashtags)

        resultado["Titulo"] = titulo_txt
        resultado["Precio"] = _extraer_precio_cop(precio_txt or texto, 40000)
        resultado["Categoria"] = _match_opcion(cat_txt, CATEGORIAS_FB, _inferir_categoria(texto))
        resultado["Condicion"] = _match_opcion(cond_txt, CONDICIONES_FB, _inferir_condicion(texto))
        resultado["Descripcion"] = desc_txt if desc_txt else texto
        resultado["Etiquetas"] = tags_txt.lower()
        return resultado

    # 3. Modo texto libre (la descripción directa que genera la habilidad de Gemini)
    lineas = [ln.strip() for ln in texto.splitlines() if ln.strip()]
    hashtags = re.findall(r"#([\wáéíóúñÁÉÍÓÚÑ]+)", texto)
    tags_limpias = ", ".join(dict.fromkeys(h.lower() for h in hashtags)) if hashtags else ""

    # Eliminar líneas que son solo hashtags del cuerpo de la descripción
    cuerpo_lineas = []
    for ln in texto.splitlines():
        sin_tags = re.sub(r"#[\wáéíóúñÁÉÍÓÚÑ]+", "", ln).strip()
        if ln.strip() and not sin_tags:
            continue
        cuerpo_lineas.append(ln)
    cuerpo = "\n".join(cuerpo_lineas).strip()

    # Usar la primera línea como candidato a título (limpiando markdown)
    primera_linea = re.sub(r"^\*{1,2}|^\#{1,3}\s*|\*{1,2}$", "", lineas[0]).strip() if lineas else ""
    resultado["Titulo"] = primera_linea[:58]
    resultado["Precio"] = _extraer_precio_cop(texto, 40000)
    resultado["Categoria"] = _inferir_categoria(texto)
    resultado["Condicion"] = _inferir_condicion(texto)
    resultado["Descripcion"] = cuerpo if cuerpo else texto
    resultado["Etiquetas"] = tags_limpias
    return resultado


# ================= SINCRONIZACIÓN CON GOOGLE SHEETS =================

def load_gsheets_config() -> dict:
    """Carga la configuración de Google Sheets desde gsheets_config.json, st.secrets o variables de entorno."""
    default_cfg = {"webhook_url": "", "auto_sync": True, "last_sync": ""}
    if os.path.exists(GSHEETS_CONFIG_FILE):
        try:
            with open(GSHEETS_CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            default_cfg.update(data)
        except Exception:
            pass

    if not default_cfg.get("webhook_url"):
        secret_url = ""
        try:
            secret_url = st.secrets.get("GSHEETS_WEBHOOK_URL", "")
        except Exception:
            secret_url = ""
        default_cfg["webhook_url"] = (secret_url or os.getenv("GSHEETS_WEBHOOK_URL", "")).strip()

    return default_cfg


def save_gsheets_config(cfg: dict):
    """Guarda la configuración local de Google Sheets."""
    with open(GSHEETS_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def sync_push_gsheets(df: pd.DataFrame, webhook_url: str) -> tuple[bool, str]:
    """Envía el catálogo completo al Web App de Google Apps Script."""
    url = (webhook_url or "").strip()
    if not url:
        return False, "No hay URL de Google Apps Script configurada."

    df_norm = normalize_dataframe(df)
    rows = [COLUMNS] + df_norm.astype(str).values.tolist()
    payload = {"action": "sync", "rows": rows}

    try:
        resp = requests.post(
            url,
            data=json.dumps(payload),
            headers={"Content-Type": "text/plain;charset=utf-8"},
            timeout=25,
            allow_redirects=True
        )
        if resp.status_code == 401 or "accounts.google.com" in resp.url:
            return False, (
                "HTTP 401: Acceso denegado por Google. En Apps Script debes ir a "
                "**Implementar → Gestionar implementaciones → Editar (✏️)** y cambiar "
                "**'Quién tiene acceso'** a **'Cualquier persona'** (no 'Solo yo' ni 'Cualquier usuario con cuenta de Google')."
            )
        if resp.status_code != 200:
            return False, f"HTTP {resp.status_code} al conectar con Google Sheets."
        try:
            data = resp.json()
            if data.get("status") == "ok":
                return True, f"Sincronizados {data.get('count', len(df_norm))} registros en Google Sheets."
            return False, f"Error en Apps Script: {data.get('message', 'desconocido')}"
        except ValueError:
            return False, "La URL no devolvió JSON válido. Verifica que implementaste el Apps Script como 'Aplicación web' con acceso 'Cualquier persona'."
    except Exception as e:
        return False, f"Error de conexión con Google Sheets: {e}"


def sync_pull_gsheets(webhook_url: str) -> tuple[bool, pd.DataFrame | None, str]:
    """Descarga los registros desde Google Sheets usando el Web App de Google Apps Script."""
    url = (webhook_url or "").strip()
    if not url:
        return False, None, "No hay URL de Google Apps Script configurada."

    try:
        resp = requests.get(url, timeout=25, allow_redirects=True)
        if resp.status_code == 401 or "accounts.google.com" in resp.url:
            return False, None, (
                "HTTP 401: Acceso denegado por Google. En Apps Script cambia "
                "**'Quién tiene acceso'** a **'Cualquier persona'** (no 'Solo yo' ni 'Cualquier usuario con cuenta de Google')."
            )
        if resp.status_code != 200:
            return False, None, f"HTTP {resp.status_code} al leer Google Sheets."
        try:
            data = resp.json()
        except ValueError:
            return False, None, "La URL no devolvió JSON válido. Verifica que implementaste como 'Aplicación web' con acceso 'Cualquier persona'."
        if data.get("status") != "ok":
            return False, None, f"Error en Apps Script: {data.get('message', 'desconocido')}"
        rows = data.get("rows", [])
        if not rows or len(rows) < 2:
            return False, None, "La hoja de cálculo en Google Sheets está vacía."
        headers = [str(h).strip() for h in rows[0]]
        df_sheet = pd.DataFrame(rows[1:], columns=headers)
        df_norm = normalize_dataframe(df_sheet)
        return True, df_norm, f"Descargados {len(df_norm)} registros desde Google Sheets."
    except Exception as e:
        return False, None, f"Error al descargar desde Google Sheets: {e}"


def guardar_y_sincronizar(df: pd.DataFrame):
    """Guarda en catalogo.csv y sincroniza automáticamente con Google Sheets si está activo."""
    save_data(df)
    cfg = load_gsheets_config()
    if cfg.get("webhook_url") and cfg.get("auto_sync", True):
        ok, msg = sync_push_gsheets(df, cfg["webhook_url"])
        if ok:
            cfg["last_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            save_gsheets_config(cfg)
            st.toast(f"☁️ {msg}")
        else:
            st.toast(f"⚠️ Guardado localmente. Error Sheets: {msg}")


# ================= APLICACIÓN PRINCIPAL STREAMLIT =================

def run_app():
    st.set_page_config(
        page_title="Clóset Renewal - Inventario & Respaldo",
        page_icon="🧥",
        layout="wide"
    )

    df = load_data()
    gs_cfg = load_gsheets_config()

    # En Streamlit Cloud (sin gsheets_config.json local), sincroniza una vez al iniciar la sesión
    if (
        gs_cfg.get("webhook_url")
        and not os.path.exists(GSHEETS_CONFIG_FILE)
        and not st.session_state.get("cloud_initial_pull")
    ):
        st.session_state["cloud_initial_pull"] = True
        ok_init, df_init, _ = sync_pull_gsheets(gs_cfg["webhook_url"])
        if ok_init and df_init is not None and not df_init.empty:
            save_data(df_init)
            df = df_init

    asegurar_carpetas_catalogo(df)

    # ================= SIDEBAR: MÉTRICAS Y SINCRONIZACIÓN =================
    with st.sidebar:
        st.title("🧥 Clóset Renewal")
        st.caption("Inventario, Gemini Gem & Respaldo Anti-Borrado")
        st.divider()

        total_disp = int((df["Estado"] == "DISPONIBLE").sum())
        total_vend = int((df["Estado"] == "VENDIDO").sum())
        valor_disp = int(df.loc[df["Estado"] == "DISPONIBLE", "Precio"].sum())

        st.subheader("📊 Métricas en Vivo")
        col_kpi1, col_kpi2 = st.columns(2)
        col_kpi1.metric("🟢 Disponibles", total_disp)
        col_kpi2.metric("🔴 Vendidos", total_vend)
        st.metric("💰 Capital en Inventario", format_cop(valor_disp))

        st.divider()

        # Estado de Google Sheets en Sidebar
        st.subheader("☁️ Google Sheets")
        if gs_cfg.get("webhook_url"):
            st.success("Conectado")
            if gs_cfg.get("last_sync"):
                st.caption(f"Última sincronización:\n`{gs_cfg['last_sync']}`")
            if st.button("🔄 Sincronizar ahora", width="stretch"):
                ok, msg = sync_push_gsheets(df, gs_cfg["webhook_url"])
                if ok:
                    gs_cfg["last_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_gsheets_config(gs_cfg)
                    st.success(msg)
                else:
                    st.error(msg)
        else:
            st.info("Sin vincular aún. Configúralo en la pestaña **Base de Datos & Google Sheets**.")

        st.divider()
        st.caption(
            "💡 **Flujo sin API Keys:**\n"
            "1. Sube fotos a tu **habilidad en Gemini** y copia la descripción.\n"
            "2. Pégala en **Nueva Prenda** junto a tus fotos para sanearlas y guardarlas.\n"
            "3. Todo queda respaldado en `catalogo.csv` y **Google Sheets**."
        )

    # ================= PESTAÑAS PRINCIPALES =================
    tab_catalogo, tab_nueva, tab_emergencia, tab_database = st.tabs([
        "📋 Catálogo & Publicación Rápida",
        "📸 Nueva Prenda (Gemini + Saneamiento)",
        "🚨 Modo Emergencia (Restauración Masiva)",
        "📊 Base de Datos & Google Sheets"
    ])

    # -------------------------------------------------------------
    # PESTAÑA 1: CATÁLOGO & PUBLICACIÓN RÁPIDA
    # -------------------------------------------------------------
    with tab_catalogo:
        col_f1, col_f2, col_f3 = st.columns([2, 2, 3])
        filtro_estado = col_f1.selectbox("Filtrar por Estado", ["DISPONIBLE", "VENDIDO", "TODOS"], index=0)
        filtro_cat = col_f2.selectbox("Filtrar por Categoría", ["TODAS"] + CATEGORIAS_FB, index=0)
        busqueda = col_f3.text_input("🔍 Buscar por SKU, Título o Etiquetas", "")

        view_df = df.copy()
        if filtro_estado != "TODOS":
            view_df = view_df[view_df["Estado"] == filtro_estado]
        if filtro_cat != "TODAS":
            view_df = view_df[view_df["Categoria"] == filtro_cat]
        if busqueda.strip():
            q = busqueda.strip().lower()
            view_df = view_df[
                view_df["SKU"].str.lower().str.contains(q, na=False) |
                view_df["Titulo"].str.lower().str.contains(q, na=False) |
                view_df["Etiquetas"].str.lower().str.contains(q, na=False)
            ]

        st.markdown(f"**Mostrando `{len(view_df)}` artículo(s):**")

        if view_df.empty:
            st.warning("No se encontraron prendas con los filtros seleccionados.")

        for _, row in view_df.iterrows():
            sku = str(row["SKU"])
            estado = str(row["Estado"])
            ruta = str(row["Ruta_Fotos"])

            with st.container(border=True):
                c_img, c_info, c_copy, c_act = st.columns([1.3, 3.2, 3.5, 1.5])

                fotos = []
                if ruta and os.path.exists(ruta):
                    fotos = sorted([
                        os.path.join(ruta, f) for f in os.listdir(ruta)
                        if f.lower().endswith((".jpg", ".jpeg", ".png", ".webp"))
                    ])

                with c_img:
                    if fotos:
                        st.image(fotos[0], width="stretch")
                        st.caption(f"📸 **{len(fotos)} foto(s)**")
                    else:
                        st.info("📷 Sin fotos")
                        st.caption(f"Carpeta: `{os.path.basename(ruta) if ruta else 'N/A'}`")

                with c_info:
                    badge = "🟢 DISPONIBLE" if estado == "DISPONIBLE" else "🔴 VENDIDO"
                    st.markdown(f"### `{sku}` · {badge}")
                    st.markdown(f"**{row['Titulo']}**")
                    st.markdown(f"🏷️ **Precio:** `{format_cop(row['Precio'])}`")
                    st.markdown(f"📁 **Categoría:** {row['Categoria']}")
                    st.caption(f"Condición: **{row['Condicion']}** | Última pub: {row['Fecha_Ultima_Pub']}")

                with c_copy:
                    st.caption("📋 **Título** (copiar):")
                    st.code(row["Titulo"] if str(row["Titulo"]).strip() else "(Sin título)", language=None)
                    st.caption("📋 **Descripción** (copiar):")
                    st.code(row["Descripcion"] if str(row["Descripcion"]).strip() else "(Sin descripción)", language=None)
                    st.caption("📋 **Etiquetas** (copiar):")
                    st.code(row["Etiquetas"] if str(row["Etiquetas"]).strip() else "(Sin etiquetas)", language=None)

                with c_act:
                    st.write("")
                    if st.button("📂 Abrir fotos", key=f"open_{sku}", width="stretch"):
                        open_folder_os(ruta if ruta else os.path.join(DISP_DIR, sku))

                    if estado == "DISPONIBLE":
                        if st.button("🏷️ Marcar como Vendido", key=f"sell_{sku}", width="stretch", type="secondary"):
                            nueva_ruta = mover_carpeta_inventario(sku, ruta, VEND_DIR)
                            df.loc[df["SKU"] == sku, "Estado"] = "VENDIDO"
                            df.loc[df["SKU"] == sku, "Ruta_Fotos"] = nueva_ruta
                            guardar_y_sincronizar(df)
                            st.toast(f"¡{sku} marcado como VENDIDO!")
                            st.rerun()
                    else:
                        if st.button("♻️ Reactivar", key=f"react_{sku}", width="stretch", type="primary"):
                            nueva_ruta = mover_carpeta_inventario(sku, ruta, DISP_DIR)
                            df.loc[df["SKU"] == sku, "Estado"] = "DISPONIBLE"
                            df.loc[df["SKU"] == sku, "Ruta_Fotos"] = nueva_ruta
                            guardar_y_sincronizar(df)
                            st.toast(f"¡{sku} reactivado como DISPONIBLE!")
                            st.rerun()

    # -------------------------------------------------------------
    # PESTAÑA 2: NUEVA PRENDA (GEMINI + SANEAMIENTO)
    # -------------------------------------------------------------
    with tab_nueva:
        st.subheader("➕ Agregar Nueva Prenda con tu Habilidad de Gemini")
        sku_sugerido = next_sku(df)
        st.info(f"Siguiente código consecutivo generado: **`{sku_sugerido}`** (Sin necesidad de API Keys)")

        # Paso 1: Subir fotografías
        uploaded_files = st.file_uploader(
            "1️⃣ Sube las fotografías de la prenda (1. Frente | 2. Espalda | 3. Etiqueta / Talla | 4. Detalles)",
            type=["jpg", "jpeg", "png", "webp"],
            accept_multiple_files=True,
            key="fotos_uploader"
        )

        if uploaded_files:
            st.markdown("**Vista previa de fotos subidas:**")
            cols_prev = st.columns(min(len(uploaded_files), 5))
            for i, uf in enumerate(uploaded_files):
                uf.seek(0)
                img = Image.open(uf)
                uf.seek(0)
                if i < 5:
                    cols_prev[i].image(img, caption=f"Foto {i+1}", width="stretch")

        st.markdown("---")

        # Paso 2: Pegar resultado de la habilidad de Gemini
        st.markdown("### 2️⃣ Pega aquí la respuesta de tu Gem / habilidad de Gemini")
        with st.expander("📋 Tip opcional: Si quieres que Gemini te dé los 6 campos exactos, agrega esto al final de tu Gem"):
            st.code(
                "Devuelve el resultado exactamente con estas etiquetas:\n"
                "Título: [máximo 58 caracteres, sin palabras bloqueadas]\n"
                "Precio: [valor sugerido en COP, solo números]\n"
                "Categoría: [Ropa y calzado de hombre | Ropa y calzado de mujer | Accesorios | Bolsos y equipaje]\n"
                "Condición: [Nuevo | Usado - Como nuevo | Usado - Buen estado | Usado - Aceptable]\n"
                "Descripción: [descripción completa con medidas Ancho/Largo y entrega en Bogotá/envío]\n"
                "Etiquetas: [6 a 8 palabras clave separadas por comas]",
                language=None
            )

        gemini_raw = st.text_area(
            "Pega aquí el texto completo que te generó Gemini (acepta descripción libre, formato con etiquetas o JSON):",
            height=170,
            key="gemini_paste_box",
            placeholder="Ejemplo:\nTítulo: Chaqueta Nike hombre talla L\nPrecio: 65000\nDescripción: ...\n\nO pega directamente la descripción completa que te dio Gemini y la app extraerá título, precio, descripción y #etiquetas automáticamente."
        )

        col_parse, col_clear = st.columns([2, 1])
        with col_parse:
            if st.button("📥 Cargar texto de Gemini al formulario", type="primary", width="stretch"):
                if not gemini_raw.strip():
                    st.warning("Primero pega el texto generado por Gemini en el cuadro de arriba.")
                else:
                    parsed = parsear_respuesta_gemini(gemini_raw)
                    st.session_state["ia_draft"] = parsed
                    st.session_state["draft_version"] = st.session_state.get("draft_version", 0) + 1
                    st.success("¡Texto cargado en el formulario! Revisa los campos abajo y haz clic en Guardar.")
                    st.rerun()
        with col_clear:
            if st.button("🧹 Limpiar formulario", width="stretch"):
                st.session_state.pop("ia_draft", None)
                st.session_state["draft_version"] = st.session_state.get("draft_version", 0) + 1
                st.rerun()

        draft = st.session_state.get("ia_draft", {})
        draft_v = st.session_state.get("draft_version", 0)

        st.markdown("---")
        st.markdown("### 3️⃣ Ficha del Artículo (Editable antes de guardar)")

        with st.form("form_nueva_prenda", clear_on_submit=False):
            c_form1, c_form2 = st.columns([3, 1])
            sku_final = c_form1.text_input("Código SKU", value=sku_sugerido, key=f"sku_in_{draft_v}")
            precio_val = int(draft.get("Precio", 40000))
            precio_in = c_form2.number_input("Precio sugerido (COP)", min_value=0, step=5000, value=precio_val, key=f"precio_in_{draft_v}")

            titulo_def = draft.get("Titulo", "")
            titulo_in = st.text_input(
                "Título (máximo 58 caracteres - Optimizado para Meta sin palabras prohibidas)",
                value=titulo_def,
                max_chars=58,
                key=f"titulo_in_{draft_v}",
                help="Máximo 58 caracteres. Sin palabras como 'réplica', 'triple A', 'garantizado' ni teléfonos."
            )

            c_form3, c_form4 = st.columns(2)
            cat_default = draft.get("Categoria", CATEGORIAS_FB[0])
            cat_idx = CATEGORIAS_FB.index(cat_default) if cat_default in CATEGORIAS_FB else 0
            cat_in = c_form3.selectbox("Categoría (Facebook Marketplace)", CATEGORIAS_FB, index=cat_idx, key=f"cat_in_{draft_v}")

            cond_default = draft.get("Condicion", CONDICIONES_FB[1])
            cond_idx = CONDICIONES_FB.index(cond_default) if cond_default in CONDICIONES_FB else 1
            cond_in = c_form4.selectbox("Condición", CONDICIONES_FB, index=cond_idx, key=f"cond_in_{draft_v}")

            desc_default = draft.get(
                "Descripcion",
                "Prenda en excelente estado.\n\n"
                "Medidas aproximadas:\n"
                "- Ancho (axila a axila): __ cm\n"
                "- Largo (hombro a basta): __ cm\n\n"
                "📍 Entregas en Bogotá (punto de encuentro o mensajería).\n"
                "📦 Envíos a todo el país a cargo del comprador."
            )
            desc_in = st.text_area("Descripción completa", value=desc_default, height=160, key=f"desc_in_{draft_v}")

            tags_default = draft.get("Etiquetas", "ropa, segunda mano, bogota, vintage, moda circular")
            tags_in = st.text_input("Etiquetas (6 a 8 palabras clave separadas por comas)", value=tags_default, key=f"tags_in_{draft_v}")

            btn_guardar = st.form_submit_button("💾 Guardar en Inventario, Sanear Fotos y Sincronizar", type="primary", width="stretch")

            if btn_guardar:
                if not titulo_in.strip():
                    st.error("El título es obligatorio.")
                elif not sku_final.strip():
                    st.error("El código SKU es obligatorio.")
                else:
                    sku_clean = sku_final.strip().upper()
                    carpeta_sku = os.path.join(DISP_DIR, sku_clean)
                    os.makedirs(carpeta_sku, exist_ok=True)

                    fotos_guardadas = 0
                    if uploaded_files:
                        for idx_f, uf in enumerate(uploaded_files, 1):
                            uf.seek(0)
                            img = Image.open(uf)
                            dest_file = os.path.join(carpeta_sku, f"{idx_f:02d}.jpg")
                            sanear_y_guardar_imagen(img, dest_file)
                            fotos_guardadas += 1

                    nueva_fila = pd.DataFrame([{
                        "SKU": sku_clean,
                        "Estado": "DISPONIBLE",
                        "Titulo": titulo_in.strip(),
                        "Precio": int(precio_in),
                        "Categoria": cat_in,
                        "Condicion": cond_in,
                        "Descripcion": desc_in.strip(),
                        "Etiquetas": tags_in.strip().lower(),
                        "Ruta_Fotos": carpeta_sku.replace("\\", "/"),
                        "Fecha_Ultima_Pub": str(date.today())
                    }])

                    if sku_clean in df["SKU"].values:
                        df_actualizado = df[df["SKU"] != sku_clean]
                        df_actualizado = pd.concat([nueva_fila, df_actualizado], ignore_index=True)
                    else:
                        df_actualizado = pd.concat([nueva_fila, df], ignore_index=True)

                    guardar_y_sincronizar(df_actualizado)
                    st.session_state.pop("ia_draft", None)
                    st.session_state["draft_version"] = draft_v + 1
                    st.success(f"✅ ¡Artículo `{sku_clean}` guardado con {fotos_guardadas} foto(s) saneada(s)!")
                    st.rerun()

    # -------------------------------------------------------------
    # PESTAÑA 3: MODO EMERGENCIA (RESTAURACIÓN MASIVA ANTI-BLOQUEO)
    # -------------------------------------------------------------
    with tab_emergencia:
        st.subheader("🚨 Modo Emergencia: Restauración Masiva Anti-Bloqueo")
        st.markdown(
            """
            **¿Cómo funciona?**
            Los algoritmos de Meta (Facebook Marketplace) y plataformas de moda circular rastrean publicaciones
            usando **hashes criptográficos (SHA256)** y metadatos **EXIF** de las imágenes. Cuando detectan imágenes
            idénticas a publicaciones previas, aplican bloqueos algorítmicos o *shadowbans*.

            Esta herramienta procesa en lote todos los artículos con estado **`DISPONIBLE`**:
            1. Elimina metadatos EXIF (cámara, hora, ubicación GPS).
            2. Modifica imperceptiblemente 1 píxel en una esquina, generando un **nuevo hash SHA256 único**.
            3. Exporta las imágenes limpias a la carpeta `inventario/LOTE_RESUBIR_LIMPIO/<SKU>/` listas para republicar.
            """
        )

        disp_items = df[df["Estado"] == "DISPONIBLE"]
        st.write(f"Prendas disponibles listas para procesar: **{len(disp_items)}**")

        c_btn_emerg, _ = st.columns([2, 3])
        with c_btn_emerg:
            if st.button("🔄 Generar Lote Limpio para Resubir", type="primary", width="stretch"):
                if disp_items.empty:
                    st.warning("No hay artículos con estado DISPONIBLE para procesar.")
                else:
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    procesados = 0
                    fotos_totales = 0
                    sin_fotos = 0

                    for idx_item, (_, r) in enumerate(disp_items.iterrows()):
                        sku_it = str(r["SKU"])
                        src = str(r["Ruta_Fotos"])
                        dst = os.path.join(RESUBIR_DIR, sku_it)

                        status_text.text(f"Saneando fotos de {sku_it}...")
                        if src and os.path.exists(src):
                            archivos_img = sorted([
                                f for f in os.listdir(src)
                                if f.lower().endswith((".jpg", ".jpeg", ".png", ".webp"))
                            ])
                            if archivos_img:
                                os.makedirs(dst, exist_ok=True)
                                for i, fn in enumerate(archivos_img, 1):
                                    img_path = os.path.join(src, fn)
                                    try:
                                        with Image.open(img_path) as im:
                                            sanear_y_guardar_imagen(im, os.path.join(dst, f"{i:02d}.jpg"))
                                            fotos_totales += 1
                                    except Exception as err:
                                        st.warning(f"Error procesando {img_path}: {err}")
                                procesados += 1
                            else:
                                sin_fotos += 1
                        else:
                            sin_fotos += 1

                        progress_bar.progress((idx_item + 1) / len(disp_items))

                    status_text.empty()
                    progress_bar.empty()
                    st.success(
                        f"🎉 **¡Lote Limpio Completado!** Se sanearon **{fotos_totales} fotos** en **{procesados} carpetas** de artículos. "
                        f"({sin_fotos} artículos aún no tenían fotos)."
                    )
                    open_folder_os(RESUBIR_DIR)

        # Ofrecer descarga ZIP siempre que existan fotos en LOTE_RESUBIR_LIMPIO (ideal para Streamlit Cloud)
        lote_files = []
        for _, _, fns in os.walk(RESUBIR_DIR):
            lote_files.extend(fns)
        if lote_files:
            zip_bytes = crear_zip_carpeta(RESUBIR_DIR)
            st.download_button(
                label=f"📦 Descargar Lote Limpio (.zip — {len(lote_files)} foto(s))",
                data=zip_bytes,
                file_name=f"LOTE_RESUBIR_LIMPIO_{date.today()}.zip",
                mime="application/zip",
                width="content"
            )

        st.markdown("---")
        st.warning(
            "🛡️ **Consejos de Seguridad para Republicar:**\n"
            "1. **Publica en lotes pequeños:** No subas más de 5 a 8 artículos cada 20-30 minutos.\n"
            "2. **Varía sutilmente los títulos:** Cambia el orden de las palabras clave si es necesario.\n"
            "3. **Usa las fotos saneadas:** Toma siempre las fotos desde `inventario/LOTE_RESUBIR_LIMPIO/`."
        )

    # -------------------------------------------------------------
    # PESTAÑA 4: BASE DE DATOS & GOOGLE SHEETS
    # -------------------------------------------------------------
    with tab_database:
        st.subheader("☁️ Sincronización con Google Sheets (Gratis, sin API Keys ni Google Cloud)")
        with st.expander("⚙️ Configurar conexión con Google Sheets (toma 1 minuto, solo se hace una vez)", expanded=not bool(gs_cfg.get("webhook_url"))):
            st.markdown(
                """
                1. Abre tu hoja de cálculo en **[Google Sheets](https://sheets.new)** (o una existente).
                2. En el menú superior ve a **Extensiones → Apps Script**.
                3. Borra el código que aparece y **pega exactamente este código**:
                """
            )
            st.code(APPS_SCRIPT_CODE, language="javascript")
            st.markdown(
                """
                4. Haz clic en **Implementar → Nueva implementación** → selecciona tipo **Aplicación web**.
                5. Configura exactamente estas dos opciones:
                   - **Ejecutar como:** `Yo (tu correo)`
                   - **Quién tiene acceso:** **`Cualquier persona`** *(muy importante: NO elijas "Solo yo" ni "Cualquier usuario con cuenta de Google", o dará error HTTP 401)*.
                6. Haz clic en **Implementar**, autoriza los permisos, copia la **URL de la aplicación web** (`https://script.google.com/macros/s/.../exec`) y pégala abajo:
                """
            )

            url_in = st.text_input(
                "URL de Google Apps Script (Web App):",
                value=gs_cfg.get("webhook_url", ""),
                placeholder="https://script.google.com/macros/s/AKfycb.../exec"
            )
            auto_in = st.checkbox(
                "Sincronizar automáticamente con Google Sheets cada vez que guarde, venda o edite una prenda",
                value=gs_cfg.get("auto_sync", True)
            )
            if st.button("💾 Guardar configuración de Google Sheets", width="content"):
                gs_cfg["webhook_url"] = url_in.strip()
                gs_cfg["auto_sync"] = auto_in
                save_gsheets_config(gs_cfg)
                st.success("Configuración de Google Sheets guardada.")
                st.rerun()

        col_gs1, col_gs2, col_gs3 = st.columns(3)
        with col_gs1:
            if st.button("📤 Subir todo el catálogo a Google Sheets", type="primary", width="stretch"):
                ok, msg = sync_push_gsheets(df, gs_cfg.get("webhook_url", ""))
                if ok:
                    gs_cfg["last_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_gsheets_config(gs_cfg)
                    st.success(msg)
                else:
                    st.error(msg)
        with col_gs2:
            if st.button("📥 Descargar cambios desde Google Sheets", width="stretch"):
                ok, df_sheet, msg = sync_pull_gsheets(gs_cfg.get("webhook_url", ""))
                if ok and df_sheet is not None:
                    save_data(df_sheet)
                    asegurar_carpetas_catalogo(df_sheet)
                    gs_cfg["last_sync"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_gsheets_config(gs_cfg)
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)
        with col_gs3:
            csv_data = df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button(
                label="📥 Descargar copia de catalogo.csv",
                data=csv_data,
                file_name="catalogo_backup.csv",
                mime="text/csv",
                width="stretch"
            )

        st.divider()
        st.subheader("📊 Editor de Base de Datos (catalogo.csv)")
        st.caption("Edita cualquier celda directamente en la tabla y presiona 'Guardar cambios de la tabla'.")

        edited_df = st.data_editor(
            df,
            num_rows="dynamic",
            width="stretch",
            key="editor_catalogo"
        )

        if st.button("💾 Guardar cambios de la tabla", type="primary", width="content"):
            guardar_y_sincronizar(edited_df)
            asegurar_carpetas_catalogo(edited_df)
            st.success("✅ `catalogo.csv` actualizado correctamente.")
            st.rerun()


if __name__ == "__main__":
    run_app()
