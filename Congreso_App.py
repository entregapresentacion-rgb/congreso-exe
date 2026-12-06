import os
import re
import sys
import json
import time
import shutil
import socket
import traceback
import platform
import subprocess
import datetime as dt
import webview
import pandas as pd

SISTEMA = platform.system()

INVALID_CHARS = set('<>:"/\\|?*') | {chr(i) for i in range(32)}
RESERVED = (
    {"CON", "PRN", "AUX", "NUL"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)
MAX_NAME_BYTES = 240

ORDEN_COLUMNAS_PRIORITARIAS = [
    ("ESTADO PPT", ["estado ppt", "estado_ppt"]),
    ("CARPETA PONENCIA", ["carpeta ponencia", "carpeta_ponencia"]),
    ("SALA", ["sala"]),
    ("DÍA", ["dia", "fecha"]),
    ("HORA INICIO", ["hora inicio", "hora_inicio", "inicio"]),
    ("HORA FIN", ["hora fin", "hora_fin", "fin"]),
    ("TÍTULO SESIÓN ES", ["titulo sesion es", "titulo sesion", "titulo de sesion", "sesion"]),
]

NOMBRE_BACKUP_LOCAL = "BACKUP_LOCAL"


def _cut_bytes(s, n=MAX_NAME_BYTES):
    b = s.encode("utf-8")
    if len(b) <= n:
        return s
    return b[:n].decode("utf-8", errors="ignore")


def sanitize_name(s):
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return "_vacio"
    val = str(s).replace("\xa0", " ")
    clean = "".join(" " if ch in INVALID_CHARS else ch for ch in val)
    clean = re.sub(r"\s+", " ", clean).strip()
    clean = clean.rstrip(". ")
    if clean.upper() in RESERVED:
        clean += "_"
    clean = _cut_bytes(clean, MAX_NAME_BYTES).rstrip(". ").strip()
    return clean if clean else "_vacio"


def truncate50(s):
    if s is None:
        return ""
    s = str(s)
    return s if len(s) <= 50 else s[:50]


def _parsear_fecha_o_dia(valor, day_choice=0):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None, None
    if isinstance(valor, (dt.datetime, dt.date)):
        d_obj = valor.date() if isinstance(valor, dt.datetime) else valor
        return d_obj, d_obj.day
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    texto = str(valor).replace("\xa0", " ").strip().strip("\"' ").strip()
    if not texto:
        return None, None

    if re.fullmatch(r"[0-9]{8}", texto):
        try:
            parsed = dt.datetime.strptime(texto, "%Y%m%d").date()
            return parsed, parsed.day
        except ValueError:
            pass

    if re.fullmatch(r"[0-9]{1,2}", texto):
        d = int(texto)
        if 1 <= d <= 31:
            return None, d

    partes = [p for p in re.split(r"[/\-.\s]+", texto) if p != ""]
    if len(partes) == 3 and all(re.fullmatch(r"[0-9]{1,4}", p) for p in partes):
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y", "%d.%m.%Y"):
            try:
                parsed = dt.datetime.strptime(texto, fmt).date()
                return parsed, parsed.day
            except ValueError:
                continue
        idx = day_choice if 0 <= day_choice < 3 else 0
        try:
            d = int(partes[idx])
            if 1 <= d <= 31:
                return None, d
        except ValueError:
            pass

    for fmt in ("%d %B %Y", "%B %d, %Y", "%d %b %Y"):
        try:
            parsed = dt.datetime.strptime(texto, fmt).date()
            return parsed, parsed.day
        except ValueError:
            continue

    m_dia = re.search(r"\b([0-2]?[0-9]|3[01])\b", texto)
    if m_dia:
        d = int(m_dia.group(1))
        if 1 <= d <= 31:
            return None, d

    return None, None


def formatear_dia_valor(valor, day_choice=0):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return "_sin_fecha"
    if isinstance(valor, (dt.datetime, dt.date)):
        return f"DIA {valor.day:02d}"
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    texto = str(valor).replace("\xa0", " ").strip().strip("\"' ").strip()
    if not texto:
        return "_sin_fecha"
    if re.fullmatch(r"[0-9]{8}", texto):
        try:
            parsed = dt.datetime.strptime(texto, "%Y%m%d")
            return f"DIA {parsed.day:02d}"
        except ValueError:
            pass
    if re.fullmatch(r"[0-9]{1,2}", texto):
        d = int(texto)
        return f"DIA {d:02d}" if 1 <= d <= 31 else "DIA " + sanitize_name(texto)
    partes = [p for p in re.split(r"[/\-.\s]+", texto) if p != ""]
    if len(partes) == 3 and all(re.fullmatch(r"[0-9]{1,4}", p) for p in partes):
        idx = day_choice if 0 <= day_choice < 3 else 0
        try:
            d = int(partes[idx])
            if 1 <= d <= 31:
                return f"DIA {d:02d}"
        except ValueError:
            pass
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y%m%d", "%d %B %Y", "%B %d, %Y", "%d %b %Y"):
        try:
            parsed = dt.datetime.strptime(texto, fmt)
            return f"DIA {parsed.day:02d}"
        except ValueError:
            continue
    return "DIA " + sanitize_name(texto)


def obtener_ruta_base():
    if getattr(sys, "frozen", False):
        exe_real = os.path.realpath(sys.executable)
        ruta = os.path.dirname(exe_real)
        if SISTEMA == "Darwin":
            partes = ruta.split(os.sep)
            for i, parte in enumerate(partes):
                if parte.endswith(".app"):
                    carpeta_app = os.path.sep.join(partes[:i])
                    return carpeta_app if carpeta_app else "/"
        if os.path.basename(ruta) == "_internal":
            ruta = os.path.dirname(ruta)
        return ruta
    return os.path.abspath(os.path.dirname(os.path.realpath(__file__)))


def _candidatos_carpeta_datos():
    candidatos = []
    env_ruta = os.environ.get("CONGRESO_RUTA", "").strip()
    if env_ruta:
        candidatos.append(env_ruta)

    base = obtener_ruta_base()
    home = os.path.expanduser("~")
    candidatos.extend([
        base,
        os.path.abspath(os.path.join(base, "..")),
        os.path.abspath(os.path.join(base, "..", "..")),
        os.path.abspath(os.getcwd()),
        os.path.join(home, "Desktop"),
        os.path.join(home, "Escritorio"),
    ])

    unicos = []
    for c in candidatos:
        if c:
            c_norm = os.path.abspath(c)
            if c_norm not in unicos:
                unicos.append(c_norm)
    return unicos


def cargar_html_ui(nombre_archivo):
    bases_ui = []
    if getattr(sys, "_MEIPASS", None):
        bases_ui.append(os.path.join(sys._MEIPASS, "ui"))
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        bases_ui.append(os.path.join(exe_dir, "ui"))
        bases_ui.append(os.path.join(exe_dir, "_internal", "ui"))
        bases_ui.append(os.path.abspath(os.path.join(exe_dir, "..", "Resources", "ui")))
    bases_ui.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "ui"))

    for carpeta in bases_ui:
        ruta = os.path.join(carpeta, nombre_archivo)
        if os.path.exists(ruta):
            with open(ruta, "r", encoding="utf-8") as f:
                return f.read()
    return None


def _render_simple(template_str, **ctx):
    out = template_str
    for k, v in ctx.items():
        token = "{{ " + k + " }}"
        if token in out:
            out = out.replace(token, "" if v is None else str(v))
    return out


HTML_ERROR_TEMPLATE = (
    "<!DOCTYPE html><html lang='es'><head><meta charset='UTF-8'>"
    "<title>Error en Congreso_App</title></head>"
    "<body style='background:#111726;color:#fff;font-family:sans-serif;padding:30px;'>"
    "<h2 style='color:#f87171;'>Se produjo un error en Congreso_App</h2>"
    "<p>Ruta activa: <code>{{ ruta_activa }}</code></p>"
    "<pre style='background:#1e293b;padding:16px;border-radius:8px;overflow:auto;color:#fca5a5;'>"
    "{{ detalle_error }}</pre></body></html>"
)

HTML_RED_FALLBACK = (
    "<!DOCTYPE html><html lang='es'><head><meta charset='UTF-8'>"
    "<title>Red y Equipos</title></head>"
    "<body style='background:#111726;color:#fff;font-family:sans-serif;padding:30px;'>"
    "<h3>Red y Equipos</h3><pre id='infoRed'>Cargando...</pre>"
    "<button onclick='window.pywebview.api.ir_a_agenda()'>Volver a la Agenda</button>"
    "<script>window.addEventListener('pywebviewready',function(){"
    "window.pywebview.api.obtener_estado_red().then(function(d){"
    "document.getElementById('infoRed').textContent=JSON.stringify(d,null,2);});});</script>"
    "</body></html>"
)

try:
    HTML_APP = cargar_html_ui("app.html") or _render_simple(
        HTML_ERROR_TEMPLATE,
        ruta_activa=obtener_ruta_base(),
        detalle_error="No se encontró ui/app.html en el paquete.",
    )
    HTML_RED = cargar_html_ui("red.html") or HTML_RED_FALLBACK
except Exception:
    HTML_APP = _render_simple(
        HTML_ERROR_TEMPLATE,
        ruta_activa=obtener_ruta_base(),
        detalle_error=traceback.format_exc(),
    )
    HTML_RED = HTML_RED_FALLBACK


def obtener_ip_local():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "127.0.0.1"


def obtener_ruta_backup_local():
    if SISTEMA == "Windows" and os.path.exists("C:\\"):
        raiz_c = "C:\\"
    else:
        raiz_c = os.path.expanduser("~")
    ruta_bk = os.path.join(raiz_c, NOMBRE_BACKUP_LOCAL)
    os.makedirs(ruta_bk, exist_ok=True)
    return ruta_bk


def crear_acceso_directo_escritorio():
    ruta_bk = obtener_ruta_backup_local()
    escritorio = os.path.join(os.path.expanduser("~"), "Desktop")
    if not os.path.exists(escritorio):
        escritorio = os.path.join(os.path.expanduser("~"), "Escritorio")
    if not os.path.exists(escritorio):
        return None

    nombre_base = "BACKUP_LOCAL"
    try:
        if SISTEMA == "Windows":
            url_path = os.path.join(escritorio, f"{nombre_base}.url")
            if not os.path.exists(url_path):
                uri = "file:///" + os.path.abspath(ruta_bk).replace("\\", "/")
                with open(url_path, "w", encoding="utf-8") as f:
                    f.write("[InternetShortcut]\n")
                    f.write(f"URL={uri}\n")
            return url_path
        elif SISTEMA == "Darwin":
            webloc_path = os.path.join(escritorio, f"{nombre_base}.webloc")
            if not os.path.exists(webloc_path):
                uri = "file://" + os.path.abspath(ruta_bk)
                lineas = [
                    '<?xml version="1.0" encoding="UTF-8"?>',
                    '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">',
                    "<plist version=\"1.0\"><dict><key>URL</key><string>",
                    uri,
                    "</string></dict></plist>",
                ]
                with open(webloc_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(lineas) + "\n")
            return webloc_path
        else:
            desktop_path = os.path.join(escritorio, f"{nombre_base}.desktop")
            if not os.path.exists(desktop_path):
                lineas = [
                    "[Desktop Entry]",
                    "Type=Application",
                    "Name=BACKUP_LOCAL",
                    f'Exec=xdg-open "{ruta_bk}"',
                    "Icon=folder",
                    "Terminal=false",
                ]
                with open(desktop_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(lineas) + "\n")
            return desktop_path
    except Exception:
        return None


def copiar_a_backup_local_sin_borrar(ruta_rel_carpeta, nombre_archivo, archivo_origen_abs):
    ruta_bk_raiz = obtener_ruta_backup_local()
    rel_limpia = os.path.normpath(ruta_rel_carpeta).lstrip("/\\")
    carpeta_bk_destino = os.path.join(ruta_bk_raiz, rel_limpia)
    os.makedirs(carpeta_bk_destino, exist_ok=True)

    base_name, ext = os.path.splitext(nombre_archivo)
    candidato = os.path.join(carpeta_bk_destino, nombre_archivo)
    contador = 2
    while os.path.exists(candidato):
        candidato = os.path.join(carpeta_bk_destino, f"{base_name}_copia{contador}{ext}")
        contador += 1

    shutil.copy2(archivo_origen_abs, candidato)
    return candidato


def sincronizar_estructura_backup_local(ruta_activa):
    ruta_bk_raiz = obtener_ruta_backup_local()
    ruta_ppt_raiz = os.path.join(ruta_activa, "PPT")
    os.makedirs(ruta_ppt_raiz, exist_ok=True)
    os.makedirs(os.path.join(ruta_bk_raiz, "PPT"), exist_ok=True)

    copiados = 0
    for dirpath, _, filenames in os.walk(ruta_ppt_raiz):
        rel_dir = os.path.relpath(dirpath, ruta_activa)
        dest_dir = os.path.join(ruta_bk_raiz, rel_dir)
        os.makedirs(dest_dir, exist_ok=True)
        for fname in filenames:
            if fname.startswith("."):
                continue
            src_file = os.path.join(dirpath, fname)
            dst_file = os.path.join(dest_dir, fname)
            if not os.path.exists(dst_file):
                shutil.copy2(src_file, dst_file)
                copiados += 1
    return copiados


def norm_col(nombre):
    s = str(nombre).replace("\xa0", " ").lower().strip()
    for a, b in [("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u"), ("ñ", "n")]:
        s = s.replace(a, b)
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def cargar_datos_congreso():
    candidatos = _candidatos_carpeta_datos()
    ruta_activa = candidatos[0] if candidatos else obtener_ruta_base()

    for r in candidatos:
        ruta_json = os.path.join(r, "config_congreso.json")
        ruta_excel = os.path.join(r, "programa.xlsx")
        if os.path.exists(ruta_json) and os.path.exists(ruta_excel):
            ruta_activa = r
            with open(ruta_json, "r", encoding="utf-8") as f:
                config = json.load(f)

            df = pd.read_excel(ruta_excel, engine="openpyxl").fillna("")

            ruta_puesto_sesion = os.path.join(ruta_activa, ".puesto_bloqueado_sesion.json")
            puesto_bloqueado = None
            if os.path.exists(ruta_puesto_sesion):
                try:
                    with open(ruta_puesto_sesion, "r", encoding="utf-8") as fp:
                        puesto_bloqueado = json.load(fp).get("puesto")
                except Exception:
                    puesto_bloqueado = None

            config["_puesto_bloqueado"] = puesto_bloqueado
            config["_ruta_puesto_sesion"] = ruta_puesto_sesion
            return config, df, ruta_activa

    return None, None, ruta_activa


def buscar_columna(columnas, candidatos):
    for cand in candidatos:
        ncand = norm_col(cand)
        for c in columnas:
            if norm_col(c) == ncand:
                return c
    for cand in candidatos:
        ncand = norm_col(cand)
        for c in columnas:
            if ncand and ncand in norm_col(c):
                return c
    return None


def ordenar_columnas_tabla(columnas_raw, config=None):
    cols = [str(c) for c in columnas_raw]
    ordenadas = []
    usadas = set()

    for etiqueta_defecto, aliases in ORDEN_COLUMNAS_PRIORITARIAS:
        encontrada = buscar_columna([c for c in cols if c not in usadas], aliases)
        if encontrada:
            ordenadas.append(encontrada)
            usadas.add(encontrada)
        else:
            ordenadas.append(etiqueta_defecto)

    if config and isinstance(config.get("orden_columnas_tabla"), list):
        for c_cfg in config["orden_columnas_tabla"]:
            if c_cfg in cols and c_cfg not in usadas:
                ordenadas.append(c_cfg)
                usadas.add(c_cfg)

    for c in cols:
        if c not in usadas:
            ordenadas.append(c)
            usadas.add(c)

    return ordenadas


def resolver_columnas_nivel_3(config, columnas_raw):
    alias_defecto = [
        ["hora inicio", "hora inicio sesion", "inicio"],
        ["hora fin", "hora final", "fin"],
        ["titulo sesion es", "titulo sesion", "titulo de sesion", "sesion", "titulo"],
        ["sala"],
        ["dia", "fecha"],
    ]

    n3_cfg = config.get("nivel_3_columnas") if config else None
    if not n3_cfg and config:
        for item in config.get("orden_carpetas", []):
            if isinstance(item, list) and item:
                first_norm = norm_col(item[0])
                if not any(k in first_norm for k in ("participante", "ponente", "autor", "speaker")):
                    n3_cfg = item
                    break

    resueltas = []
    usadas = set()

    if n3_cfg:
        for etiqueta_o_col in n3_cfg:
            if not etiqueta_o_col:
                continue
            if etiqueta_o_col in columnas_raw and etiqueta_o_col not in usadas:
                resueltas.append(etiqueta_o_col)
                usadas.add(etiqueta_o_col)
                continue
            encontrada = buscar_columna([c for c in columnas_raw if c not in usadas], [etiqueta_o_col])
            if encontrada:
                resueltas.append(encontrada)
                usadas.add(encontrada)

    if not resueltas:
        for grupo in alias_defecto:
            encontrada = buscar_columna([c for c in columnas_raw if c not in usadas], grupo)
            if encontrada:
                resueltas.append(encontrada)
                usadas.add(encontrada)

    return resueltas


def _formatear_nivel_3(row, cols, sep, max_chars):
    partes_limpias = []
    for c in cols:
        if c and c in row:
            raw_val = sanitize_name(row[c])
            partes_limpias.append(truncate50(raw_val)[:max_chars])
    combinado = sep.join(partes_limpias)
    return sanitize_name(combinado)


def construir_ruta_sesion(row, config, columnas_raw):
    partes = ["PPT"]
    sep_n3 = config.get("separador_nivel_3", " - ")
    max_n3 = int(config.get("max_chars_nivel_3", 50))
    formato_dia_nn = bool(config.get("formato_dia_nn", True))

    col_sala = config.get("nivel_1") or buscar_columna(columnas_raw, ["sala"])
    col_dia = config.get("nivel_2") or buscar_columna(columnas_raw, ["dia", "fecha"])
    n3_cols = resolver_columnas_nivel_3(config, columnas_raw)

    orden_carpetas = config.get("orden_carpetas", [])
    if orden_carpetas:
        for item in orden_carpetas:
            if isinstance(item, list):
                first_norm = norm_col(item[0]) if item else ""
                if any(k in first_norm for k in ("participante", "ponente", "autor", "speaker")):
                    continue
                partes.append(_formatear_nivel_3(row, n3_cols, sep_n3, max_n3))
            elif isinstance(item, str) and item in row:
                if col_dia and item == col_dia and formato_dia_nn:
                    partes.append(sanitize_name(formatear_dia_valor(row[item])))
                else:
                    partes.append(sanitize_name(row[item]))
        if n3_cols and not any(
            isinstance(x, list) and not any(k in norm_col(x[0] if x else "") for k in ("participante", "ponente", "autor", "speaker"))
            for x in orden_carpetas
        ):
            partes.append(_formatear_nivel_3(row, n3_cols, sep_n3, max_n3))
    else:
        if col_sala and col_sala in row:
            partes.append(sanitize_name(row[col_sala]))
        if col_dia and col_dia in row:
            val_dia = formatear_dia_valor(row[col_dia]) if formato_dia_nn else row[col_dia]
            partes.append(sanitize_name(val_dia))
        if n3_cols:
            partes.append(_formatear_nivel_3(row, n3_cols, sep_n3, max_n3))

    return os.path.join(*partes)


def _separar_nombres_celda(raw_val):
    texto = str(raw_val or "").replace("\xa0", " ").strip()
    if not texto:
        return []
    candidatos = re.split(r"[;|\n\r]+", texto)
    resultado = []
    for item in candidatos:
        parte = item.strip(" \t\r\n-–—")
        if parte:
            resultado.append(parte)
    return resultado


def obtener_participantes_fila(row, columnas, config=None):
    columnas_objetivo = []
    if config and isinstance(config.get("nivel_4_columnas"), list) and config["nivel_4_columnas"]:
        for col_cfg in config["nivel_4_columnas"]:
            if col_cfg in columnas:
                columnas_objetivo.append(col_cfg)
            else:
                encontrada = buscar_columna(columnas, [col_cfg])
                if encontrada:
                    columnas_objetivo.append(encontrada)

    if not columnas_objetivo:
        for c in columnas:
            nc = norm_col(c)
            if re.fullmatch(r"participante\s*\d*", nc) or re.fullmatch(r"ponente\s*\d*", nc):
                columnas_objetivo.append(c)

    participantes = []
    claves_vistas = set()

    for c in columnas_objetivo:
        val_celda = row[c] if c in row else ""
        for nombre in _separar_nombres_celda(val_celda):
            nombre_san = sanitize_name(nombre)
            if nombre_san == "_vacio":
                continue
            clave = re.sub(r"\s+", " ", nombre_san.lower()).strip()
            if clave not in claves_vistas:
                claves_vistas.add(clave)
                participantes.append(nombre.replace("\xa0", " ").strip())

    return participantes


def contar_archivos_en_carpeta(ruta_abs):
    if not os.path.exists(ruta_abs):
        return 0
    total = 0
    for _, _, files in os.walk(ruta_abs):
        for f in files:
            if not f.startswith(".") and not f.startswith("~$"):
                total += 1
    return total


def ordenar_columnas_por_nivel_3(columnas, n3_cols, config=None):
    base_ordenada = ordenar_columnas_tabla(columnas, config)
    ordenadas = []
    usadas = set()

    for c in n3_cols:
        if c in base_ordenada and c not in usadas:
            ordenadas.append(c)
            usadas.add(c)

    for c in base_ordenada:
        if c not in usadas:
            ordenadas.append(c)
            usadas.add(c)

    return ordenadas


def _construir_info_red(config, ruta_activa):
    ip_local = obtener_ip_local()
    hostname = socket.gethostname()
    ruta_bk = obtener_ruta_backup_local()
    ruta_ppt = os.path.join(ruta_activa, "PPT")
    acceso_esc = crear_acceso_directo_escritorio()
    archivos_bk = contar_archivos_en_carpeta(ruta_bk)
    puesto_bloq = (config or {}).get("_puesto_bloqueado") or ""
    equipos = (config or {}).get("equipos", [])

    equipos_detalle = []
    for eq in equipos:
        es_adm = str(eq).upper().startswith("ADM")
        equipos_detalle.append({
            "nombre": eq,
            "es_admin": es_adm,
            "bloqueado_aqui": bool(puesto_bloq and str(puesto_bloq).upper() == str(eq).upper()),
        })

    return {
        "ok": True,
        "ip_local": ip_local,
        "hostname": hostname,
        "workgroup": (config or {}).get("workgroup", "N/A"),
        "puesto_bloqueado": puesto_bloq,
        "ruta_ppt": ruta_ppt,
        "ruta_backup": ruta_bk,
        "acceso_escritorio": acceso_esc,
        "archivos_backup": archivos_bk,
        "equipos_detalle": equipos_detalle,
    }


def _ejecutar_ps_oculto(comando_ps, timeout=None, wait=True):
    args = [
        "powershell",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-WindowStyle",
        "Hidden",
        "-Command",
        comando_ps,
    ]
    kwargs = {
        "creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0),
        "stdout": subprocess.DEVNULL,
        "stderr": subprocess.DEVNULL,
    }
    if wait:
        kwargs["timeout"] = timeout
        return subprocess.run(args, **kwargs)
    return subprocess.Popen(args, **kwargs)


def _traer_agenda_al_frente_windows():
    if SISTEMA != "Windows":
        return
    try:
        cmd = (
            "Add-Type @'\n"
            "using System;\n"
            "using System.Runtime.InteropServices;\n"
            "public class WinAgendaFront {\n"
            "  [DllImport(\"user32.dll\")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);\n"
            "  [DllImport(\"user32.dll\")] public static extern bool SetForegroundWindow(IntPtr hWnd);\n"
            "}\n"
            "'@; "
            "$procs = Get-Process | Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle -like '*CongresoApp*' }; "
            "foreach ($p in $procs) { "
            "  [WinAgendaFront]::ShowWindow($p.MainWindowHandle, 9) | Out-Null; "
            "  [WinAgendaFront]::ShowWindow($p.MainWindowHandle, 3) | Out-Null; "
            "  [WinAgendaFront]::SetForegroundWindow($p.MainWindowHandle) | Out-Null "
            "}"
        )
        _ejecutar_ps_oculto(cmd, timeout=4, wait=True)
    except Exception:
        pass


def _extraer_minutos_hora(valor):
    if valor is None:
        return None
    if isinstance(valor, dt.datetime):
        return valor.hour * 60 + valor.minute
    if isinstance(valor, dt.time):
        return valor.hour * 60 + valor.minute
    s = str(valor).replace("\xa0", " ").strip()
    if not s:
        return None
    m = re.search(r"\b(\d{1,2}):(\d{2})(?::(\d{2}))?\b", s)
    if m:
        hh = int(m.group(1))
        mm = int(m.group(2))
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return hh * 60 + mm
    return None


def _resolver_dia_por_defecto(dias_meta):
    if not dias_meta:
        return ""

    hoy = dt.date.today()

    fechas_validas = [m for m in dias_meta if m.get("fecha_obj") is not None]
    if fechas_validas:
        fechas_ordenadas = sorted(fechas_validas, key=lambda x: x["fecha_obj"])
        for item in fechas_ordenadas:
            if item["fecha_obj"] == hoy:
                return item["dia_val"]
        if hoy < fechas_ordenadas[0]["fecha_obj"]:
            return fechas_ordenadas[0]["dia_val"]
        return fechas_ordenadas[-1]["dia_val"]

    dias_num = [m for m in dias_meta if m.get("dia_num") is not None]
    if dias_num:
        dias_ordenados = sorted(dias_num, key=lambda x: x["dia_num"])
        for item in dias_ordenados:
            if item["dia_num"] == hoy.day:
                return item["dia_val"]
        if hoy.day < dias_ordenados[0]["dia_num"]:
            return dias_ordenados[0]["dia_val"]
        return dias_ordenados[-1]["dia_val"]

    return dias_meta[0]["dia_val"]


class ApiBridge:
    def __init__(self, window):
        self._window = window

    def ir_a_red(self):
        self._window.load_html(HTML_RED)

    def ir_a_agenda(self):
        self._window.load_html(HTML_APP)

    def obtener_estado_red(self):
        config, _, ruta_activa = cargar_datos_congreso()
        return _construir_info_red(config, ruta_activa)

    def obtener_datos_agenda(self):
        ruta_activa = obtener_ruta_base()
        try:
            config, df, ruta_activa = cargar_datos_congreso()
            ruta_backup = obtener_ruta_backup_local()
            crear_acceso_directo_escritorio()

            if config is None or df is None:
                return {
                    "ok": True,
                    "config_cargada": False,
                    "ruta_activa": ruta_activa,
                    "ruta_backup": ruta_backup,
                }

            columnas_raw = list(df.columns)
            n3_cols_resueltas = resolver_columnas_nivel_3(config, columnas_raw)
            columnas_ordenadas = ordenar_columnas_por_nivel_3(columnas_raw, n3_cols_resueltas, config)

            col_sala = config.get("nivel_1") or buscar_columna(columnas_raw, ["sala"])
            col_dia = config.get("nivel_2") or buscar_columna(columnas_raw, ["dia", "fecha"])
            col_hora_inicio = buscar_columna(columnas_raw, ["hora inicio", "hora_inicio", "inicio", "hora"])
            col_titulo_ponencia = buscar_columna(columnas_raw, ["titulo ponencia", "ponencia", "comunicacion", "titulo charla"])
            formato_dia_nn = bool(config.get("formato_dia_nn", True))

            puesto_bloqueado = config.get("_puesto_bloqueado")
            puesto_activo = puesto_bloqueado or ""
            es_admin = str(puesto_activo).upper().startswith("ADM") or puesto_activo == ""
            sala_restringida = None if (not puesto_activo or es_admin) else sanitize_name(puesto_activo)

            sesiones_map = {}
            sesiones_agrupadas = []
            dias_meta = []
            dias_vistos = set()
            salas_unicas = []

            for _, row in df.iterrows():
                ruta_sesion = construir_ruta_sesion(row, config, columnas_raw)
                sala_val = sanitize_name(row[col_sala]) if (col_sala and col_sala in row and str(row[col_sala]).strip()) else ""
                if sala_val == "_vacio":
                    sala_val = ""
                raw_dia = row[col_dia] if (col_dia and col_dia in row) else ""
                dia_val = formatear_dia_valor(raw_dia) if (col_dia and formato_dia_nn) else (str(raw_dia).strip() or "Sin Día")
                fecha_obj, dia_num = _parsear_fecha_o_dia(raw_dia)
                min_inicio = _extraer_minutos_hora(row[col_hora_inicio]) if (col_hora_inicio and col_hora_inicio in row) else None

                if dia_val and dia_val not in dias_vistos:
                    dias_vistos.add(dia_val)
                    dias_meta.append({
                        "dia_val": dia_val,
                        "fecha_obj": fecha_obj,
                        "dia_num": dia_num,
                    })

                if sala_val and sala_val not in salas_unicas:
                    salas_unicas.append(sala_val)

                if ruta_sesion not in sesiones_map:
                    campos_n3 = []
                    for c in (n3_cols_resueltas or columnas_ordenadas[:5]):
                        if c in row:
                            val_c = str(row[c]).replace("\xa0", " ").strip()
                            if val_c:
                                campos_n3.append({"etiqueta": c, "valor": val_c})

                    meta_textos = [f"{m['etiqueta']} {m['valor']}" for m in campos_n3]
                    texto_sesion = " ".join([ruta_sesion, sala_val, dia_val] + meta_textos)
                    sesion_obj = {
                        "ruta_sesion": ruta_sesion,
                        "sala": sala_val,
                        "dia": dia_val,
                        "fecha_obj": fecha_obj,
                        "dia_num": dia_num,
                        "min_inicio": min_inicio,
                        "campos_nivel_3": campos_n3,
                        "texto_busqueda": texto_sesion,
                        "ponentes": [],
                        "_ponentes_vistos": set(),
                    }
                    sesiones_map[ruta_sesion] = sesion_obj
                    sesiones_agrupadas.append(sesion_obj)
                else:
                    sesion_obj = sesiones_map[ruta_sesion]
                    if sesion_obj["min_inicio"] is None and min_inicio is not None:
                        sesion_obj["min_inicio"] = min_inicio

                participantes = obtener_participantes_fila(row, columnas_raw, config) or ["Sin ponente"]
                detalle_extra = str(row[col_titulo_ponencia]).replace("\xa0", " ").strip() if (col_titulo_ponencia and col_titulo_ponencia in row) else ""
                datos_fila_txt = " ".join(str(row[c]).replace("\xa0", " ") for c in columnas_raw if c in row)

                for p in participantes:
                    p_san = sanitize_name(p)
                    clave_p = re.sub(r"\s+", " ", p_san.lower()).strip()
                    if clave_p in sesion_obj["_ponentes_vistos"]:
                        continue
                    sesion_obj["_ponentes_vistos"].add(clave_p)

                    ruta_carpeta = os.path.join(ruta_sesion, p_san) if p_san != "_vacio" else ruta_sesion
                    ruta_abs = os.path.join(ruta_activa, ruta_carpeta)
                    num_archivos = contar_archivos_en_carpeta(ruta_abs)
                    tiene_ppt = num_archivos > 0

                    sesion_obj["ponentes"].append({
                        "ponente": p,
                        "detalle_extra": detalle_extra,
                        "ruta_carpeta": ruta_carpeta,
                        "tiene_ppt": tiene_ppt,
                        "num_archivos": num_archivos,
                        "texto_busqueda": f"{p} {detalle_extra} {datos_fila_txt}",
                    })

            def _clave_orden_sesion(idx_y_s):
                idx_orig, s = idx_y_s
                f_key = s["fecha_obj"].toordinal() if s.get("fecha_obj") else 99999999
                d_key = s["dia_num"] if s.get("dia_num") is not None else 999
                h_key = s["min_inicio"] if s.get("min_inicio") is not None else 99999
                return (f_key, d_key, h_key, idx_orig)

            sesiones_ordenadas = [
                s for _, s in sorted(enumerate(sesiones_agrupadas), key=_clave_orden_sesion)
            ]

            for s in sesiones_ordenadas:
                s.pop("_ponentes_vistos", None)
                s.pop("fecha_obj", None)
                s.pop("dia_num", None)

            def _clave_orden_dia(idx_y_m):
                idx_d, m = idx_y_m
                f_key = m["fecha_obj"].toordinal() if m.get("fecha_obj") else 99999999
                d_key = m["dia_num"] if m.get("dia_num") is not None else 999
                return (f_key, d_key, idx_d)

            dias_ordenados_meta = [
                m for _, m in sorted(enumerate(dias_meta), key=_clave_orden_dia)
            ]
            dias_unicos_ordenados = [m["dia_val"] for m in dias_ordenados_meta]
            dia_por_defecto = _resolver_dia_por_defecto(dias_ordenados_meta)

            total_ponentes = sum(len(s["ponentes"]) for s in sesiones_ordenadas)
            con_archivo = sum(1 for s in sesiones_ordenadas for p in s["ponentes"] if p["tiene_ppt"])
            archivos_backup = contar_archivos_en_carpeta(ruta_backup)

            return {
                "ok": True,
                "config_cargada": True,
                "workgroup": config.get("workgroup", "N/A"),
                "equipos": config.get("equipos", []),
                "sesiones_agrupadas": sesiones_ordenadas,
                "total_ponentes": total_ponentes,
                "con_archivo": con_archivo,
                "dias_unicos": dias_unicos_ordenados,
                "dia_por_defecto": dia_por_defecto,
                "salas_unicas": salas_unicas,
                "puesto_activo": puesto_activo,
                "puesto_bloqueado": puesto_bloqueado,
                "sala_restringida": sala_restringida,
                "es_admin": es_admin,
                "archivos_backup": archivos_backup,
                "ruta_backup": ruta_backup,
            }
        except Exception:
            return {
                "ok": False,
                "config_cargada": False,
                "ruta_activa": ruta_activa,
                "error_traceback": traceback.format_exc(),
            }

    def fijar_puesto(self, puesto):
        config, _, _ = cargar_datos_congreso()
        if config is None:
            return {"ok": False, "mensaje": "No hay configuracion cargada."}
        puesto = (puesto or "").strip()
        if puesto not in config.get("equipos", []):
            return {"ok": False, "mensaje": "Puesto no valido."}

        with open(config["_ruta_puesto_sesion"], "w", encoding="utf-8") as fp:
            json.dump({"puesto": puesto}, fp)

        if not puesto.upper().startswith("ADM"):
            return {"ok": True, "mensaje": f"Sala '{puesto}' fijada y bloqueada (solo lectura)."}
        return {"ok": True, "mensaje": f"Puesto ADMIN '{puesto}' activado."}

    def crear_carpetas(self):
        config, df, ruta_activa = cargar_datos_congreso()
        if config is None:
            return {"ok": False, "mensaje": "Faltan archivos de configuracion."}
        puesto = config.get("_puesto_bloqueado") or ""
        if puesto and not puesto.upper().startswith("ADM"):
            return {"ok": False, "mensaje": "Solo los puestos ADMIN pueden crear o modificar carpetas."}

        ruta_bk = obtener_ruta_backup_local()
        crear_acceso_directo_escritorio()

        columnas_raw = list(df.columns)
        creadas = 0
        rutas_creadas = set()

        for _, row in df.iterrows():
            ruta_sesion = construir_ruta_sesion(row, config, columnas_raw)
            ruta_abs = os.path.join(ruta_activa, ruta_sesion)
            if ruta_abs not in rutas_creadas and not os.path.exists(ruta_abs):
                os.makedirs(ruta_abs, exist_ok=True)
                rutas_creadas.add(ruta_abs)
                creadas += 1

            for p in obtener_participantes_fila(row, columnas_raw, config):
                p_san = sanitize_name(p)
                if p_san == "_vacio":
                    continue
                p_abs = os.path.join(ruta_abs, p_san)
                if p_abs not in rutas_creadas and not os.path.exists(p_abs):
                    os.makedirs(p_abs, exist_ok=True)
                    rutas_creadas.add(p_abs)
                    creadas += 1

        copiados_bk = sincronizar_estructura_backup_local(ruta_activa)
        return {
            "ok": True,
            "mensaje": f"Carpetas listas ({creadas} nuevas). {ruta_bk} sincronizado ({copiados_bk} archivos copiados, sin borrar nada).",
        }

    def abrir_ruta(self, ruta_rel, crear=True):
        config, _, ruta_activa = cargar_datos_congreso()
        ruta_rel = ruta_rel or "PPT"
        puesto = config.get("_puesto_bloqueado") or "" if config else ""
        es_admin = (not puesto) or puesto.upper().startswith("ADM")

        ruta_abs = os.path.join(ruta_activa, ruta_rel)
        if crear and es_admin:
            os.makedirs(ruta_abs, exist_ok=True)
        elif not os.path.exists(ruta_abs):
            return {"ok": False, "mensaje": "La carpeta aun no existe en disco."}

        if SISTEMA == "Windows":
            os.startfile(ruta_abs)
        elif SISTEMA == "Darwin":
            subprocess.Popen(["open", ruta_abs])
        else:
            subprocess.Popen(["xdg-open", ruta_abs])
        return {"ok": True}

    def seleccionar_y_subir_presentacion(self, ruta_rel):
        config, _, ruta_activa = cargar_datos_congreso()
        puesto = config.get("_puesto_bloqueado") or "" if config else ""
        if puesto and not puesto.upper().startswith("ADM"):
            return {"ok": False, "mensaje": "Acceso denegado: las salas solo pueden ver presentaciones."}

        resultado = self._window.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=False)
        if not resultado:
            return {"ok": False, "cancelado": True}

        archivo_origen = resultado[0] if isinstance(resultado, (list, tuple)) else resultado
        if not archivo_origen or not os.path.exists(archivo_origen):
            return {"ok": False, "mensaje": "No se pudo leer el archivo seleccionado."}

        ruta_rel = ruta_rel or "PPT"
        carpeta_destino = os.path.join(ruta_activa, ruta_rel)
        os.makedirs(carpeta_destino, exist_ok=True)
        nombre_base, ext = os.path.splitext(os.path.basename(archivo_origen))
        nombre_seguro = sanitize_name(nombre_base) + sanitize_name(ext).replace("_vacio", "")
        destino_ppt_abs = os.path.join(carpeta_destino, nombre_seguro)

        shutil.copy2(archivo_origen, destino_ppt_abs)

        ruta_bk_copia = copiar_a_backup_local_sin_borrar(ruta_rel, nombre_seguro, destino_ppt_abs)
        crear_acceso_directo_escritorio()

        if SISTEMA == "Windows":
            self._lanzar_presentacion_windows(destino_ppt_abs, cerrar_al_terminar=False, esperar=False)

        num_archivos = contar_archivos_en_carpeta(carpeta_destino)
        return {
            "ok": True,
            "ruta_carpeta": ruta_rel,
            "num_archivos": num_archivos,
            "mensaje": f"Presentacion '{nombre_seguro}' cargada (backup en {ruta_bk_copia}). Vista del moderador iniciada.",
        }

    def _obtener_primer_archivo_presentacion(self, carpeta_abs):
        if not os.path.exists(carpeta_abs):
            return None
        prioridad_ext = [
            ".pptx", ".pptm", ".ppt", ".ppsx", ".pps",
            ".pdf",
            ".mp4", ".mov", ".avi", ".mkv", ".wmv", ".m4v",
            ".exe",
        ]
        archivos = []
        for root, _, files in os.walk(carpeta_abs):
            for f in sorted(files):
                if f.startswith(".") or f.startswith("~$"):
                    continue
                ruta_f = os.path.abspath(os.path.join(root, f))
                ext = os.path.splitext(f)[1].lower()
                archivos.append((ruta_f, ext))
        if not archivos:
            return None
        for ext_p in prioridad_ext:
            for ruta_f, ext in archivos:
                if ext == ext_p:
                    return ruta_f
        return archivos[0][0]

    def _buscar_powerpnt_exe(self):
        candidatos = [
            r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
            r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE",
            r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE",
            r"C:\Program Files (x86)\Microsoft Office\Office16\POWERPNT.EXE",
            r"C:\Program Files\Microsoft Office\root\Office15\POWERPNT.EXE",
            r"C:\Program Files (x86)\Microsoft Office\root\Office15\POWERPNT.EXE",
        ]
        for c in candidatos:
            if os.path.exists(c):
                return c
        return shutil.which("POWERPNT.EXE") or "POWERPNT.EXE"

    def _lanzar_presentacion_windows(self, ruta_archivo, cerrar_al_terminar=True, esperar=True):
        ruta_abs = os.path.abspath(ruta_archivo)
        ext = os.path.splitext(ruta_abs)[1].lower()
        ruta_ps = ruta_abs.replace("'", "''")
        pp_exe_ps = self._buscar_powerpnt_exe().replace("'", "''")
        cerrar_ps = "$true" if cerrar_al_terminar else "$false"
        solo_lectura_ps = "$true" if cerrar_al_terminar else "$false"

        if ext in (".pptx", ".pptm", ".ppt", ".ppsx", ".pps"):
            lineas = [
                "$ErrorActionPreference = 'SilentlyContinue'",
                "Add-Type -AssemblyName System.Windows.Forms",
                "Add-Type @'",
                "using System;",
                "using System.Runtime.InteropServices;",
                "public class WinPresModerador {",
                "  [DllImport(\"user32.dll\")] public static extern bool SetForegroundWindow(IntPtr hWnd);",
                "  [DllImport(\"user32.dll\")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);",
                "}",
                "'@",
                "$rutaPpt = '" + ruta_ps + "'",
                "$ppExe = '" + pp_exe_ps + "'",
                "$cerrarAlFin = " + cerrar_ps,
                "$soloLectura = " + solo_lectura_ps,
                "$pp = $null; $pres = $null; $ssw = $null; $paseIniciado = $false",
                "try {",
                "  try { $pp = [System.Runtime.Interopservices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { $pp = $null }",
                "  if ($null -eq $pp) { $pp = New-Object -ComObject PowerPoint.Application }",
                "  $pp.Visible = 1",
                "  $pp.WindowState = 3",
                "  foreach ($openPres in @($pp.Presentations)) {",
                "    if ($openPres.FullName -ieq $rutaPpt) {",
                "      try { $openPres.SlideShowWindow.View.Exit() } catch {}",
                "      try { $openPres.Close() } catch {}",
                "    }",
                "  }",
                "  $pres = $pp.Presentations.Open($rutaPpt, $soloLectura, $false, $true)",
                "  if ($null -ne $pres) {",
                "    $pres.SlideShowSettings.ShowType = 1",
                "    $pres.SlideShowSettings.RangeType = 1",
                "    $pres.SlideShowSettings.AdvanceMode = 1",
                "    $numMonitores = ([System.Windows.Forms.Screen]::AllScreens).Count",
                "    if ($numMonitores -gt 1) { $pp.ShowPresenterView = 1 } else { $pp.ShowPresenterView = 0 }",
                "    try { $ssw = $pres.SlideShowSettings.Run() } catch { $ssw = $null }",
                "    Start-Sleep -Milliseconds 700",
                "    try { $null = $pres.SlideShowWindow.View.State; $paseIniciado = $true } catch { $paseIniciado = $false }",
                "    if (-not $paseIniciado) {",
                "      try { $pres.Windows.Item(1).Activate() } catch {}",
                "      Start-Sleep -Milliseconds 250",
                "      [System.Windows.Forms.SendKeys]::SendWait('{F5}')",
                "      Start-Sleep -Milliseconds 900",
                "      try { $null = $pres.SlideShowWindow.View.State; $paseIniciado = $true } catch { $paseIniciado = $false }",
                "    }",
                "  }",
                "} catch { $paseIniciado = $false }",
                "$ppProcs = Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 }",
                "foreach ($p in $ppProcs) {",
                "  [WinPresModerador]::ShowWindow($p.MainWindowHandle, 9) | Out-Null",
                "  [WinPresModerador]::ShowWindow($p.MainWindowHandle, 3) | Out-Null",
                "  [WinPresModerador]::SetForegroundWindow($p.MainWindowHandle) | Out-Null",
                "}",
            ]
            if esperar:
                lineas.extend([
                    "$dioInicio = $paseIniciado",
                    "while ($true) {",
                    "  Start-Sleep -Milliseconds 300",
                    "  $presViva = $false",
                    "  try { $null = $pres.Name; $presViva = $true } catch { $presViva = $false }",
                    "  if (-not $presViva) { break }",
                    "  $enPase = $false",
                    "  try {",
                    "    $st = [int]$pres.SlideShowWindow.View.State",
                    "    if ($st -eq 1 -or $st -eq 2 -or $st -eq 3 -or $st -eq 4) { $enPase = $true; $dioInicio = $true }",
                    "  } catch { $enPase = $false }",
                    "  if ($dioInicio -and (-not $enPase)) { break }",
                    "  $vivo = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue).Count -gt 0",
                    "  if (-not $vivo) { break }",
                    "}",
                    "if ($cerrarAlFin) {",
                    "  try { if ($null -ne $pres) { try { $pres.SlideShowWindow.View.Exit() } catch {}; $pres.Close() } } catch {}",
                    "  try {",
                    "    $restantes = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue)",
                    "    foreach ($rp in $restantes) { try { $null = $rp.CloseMainWindow() } catch {} }",
                    "    Start-Sleep -Milliseconds 400",
                    "    Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue",
                    "  } catch {}",
                    "} else {",
                    "  try { if ($null -ne $pres) { try { $pres.SlideShowWindow.View.Exit() } catch {} } } catch {}",
                    "  try { if ($null -ne $pp) { $pp.Visible = 1; $pp.WindowState = 3 } } catch {}",
                    "}",
                ])
            lineas.extend([
                "foreach ($obj in @($ssw, $pres, $pp)) { try { if ($null -ne $obj) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } } catch {} }",
                "[GC]::Collect(); [GC]::WaitForPendingFinalizers()",
            ])
            _ejecutar_ps_oculto("\n".join(lineas), timeout=None, wait=esperar)
            if esperar and cerrar_al_terminar:
                _traer_agenda_al_frente_windows()
            return

        if ext == ".pdf":
            edge_paths = [
                r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            ]
            edge_exe = next((p for p in edge_paths if os.path.exists(p)), None)
            if edge_exe:
                proc = subprocess.Popen([edge_exe, "--new-window", "--start-fullscreen", ruta_abs])
                if esperar:
                    proc.wait()
                    if cerrar_al_terminar:
                        _traer_agenda_al_frente_windows()
                return

        if ext in (".mp4", ".mov", ".avi", ".mkv", ".wmv", ".m4v"):
            wmplayer = r"C:\Program Files\Windows Media Player\wmplayer.exe"
            if os.path.exists(wmplayer):
                proc = subprocess.Popen([wmplayer, "/fullscreen", ruta_abs])
                if esperar:
                    proc.wait()
                    if cerrar_al_terminar:
                        _traer_agenda_al_frente_windows()
                return

        os.startfile(ruta_abs)
        if esperar and cerrar_al_terminar:
            time.sleep(1.0)
            _traer_agenda_al_frente_windows()

    def reproducir_presentacion(self, ruta_rel):
        config, _, ruta_activa = cargar_datos_congreso()
        puesto = (config or {}).get("_puesto_bloqueado") or ""
        es_admin = (not puesto) or puesto.upper().startswith("ADM")
        cerrar_al_fin = not es_admin

        carpeta_abs = os.path.join(ruta_activa, ruta_rel or "PPT")
        archivo = self._obtener_primer_archivo_presentacion(carpeta_abs)
        if not archivo or not os.path.exists(archivo):
            return {"ok": False, "mensaje": "No se encontro ninguna presentacion en la carpeta del ponente."}

        nombre_archivo = os.path.basename(archivo)
        try:
            if SISTEMA == "Windows":
                self._lanzar_presentacion_windows(archivo, cerrar_al_terminar=cerrar_al_fin, esperar=True)
            else:
                subprocess.Popen(["open", archivo])

            msg = (
                f"Presentacion '{nombre_archivo}' cerrada al finalizar."
                if cerrar_al_fin
                else f"Pase finalizado: '{nombre_archivo}' abierta en PowerPoint para editar o revisar."
            )
            return {"ok": True, "mensaje": msg}
        except Exception as e:
            if cerrar_al_fin:
                _traer_agenda_al_frente_windows()
            return {"ok": False, "mensaje": f"Error al reproducir '{nombre_archivo}': {e}"}


def limpiar_bloqueo_al_salir(ruta_archivo_bloqueo):
    try:
        if ruta_archivo_bloqueo and os.path.exists(ruta_archivo_bloqueo):
            os.remove(ruta_archivo_bloqueo)
    except Exception:
        pass


def main():
    cfg, _, _ = cargar_datos_congreso()
    try:
        obtener_ruta_backup_local()
        crear_acceso_directo_escritorio()
    except Exception:
        pass

    ruta_bloq = cfg.get("_ruta_puesto_sesion") if cfg else None
    limpiar_bloqueo_al_salir(ruta_bloq)

    window = webview.create_window(
        "CongresoApp | Agenda por Sesiones",
        html=HTML_APP,
        maximized=True,
    )
    api = ApiBridge(window)
    window.expose(
        api.ir_a_red,
        api.ir_a_agenda,
        api.obtener_estado_red,
        api.obtener_datos_agenda,
        api.fijar_puesto,
        api.crear_carpetas,
        api.abrir_ruta,
        api.seleccionar_y_subir_presentacion,
        api.reproducir_presentacion,
    )

    def _al_iniciar():
        _traer_agenda_al_frente_windows()

    try:
        webview.start(_al_iniciar)
    finally:
        limpiar_bloqueo_al_salir(ruta_bloq)


if __name__ == "__main__":
    main()
