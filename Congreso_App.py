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

PS_REPRODUCIR_PPT = r"""
$ErrorActionPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class CongresoWin {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);
}
"@

$rutaPpt = '__RUTA_PPT__'
$pp =$null
$pres =$null
$ssw =$null

try {
    try {
        $pp = [System.Runtime.Interopservices.Marshal]::GetActiveObject("PowerPoint.Application")
    } catch {
        $pp = New-Object -ComObject PowerPoint.Application
    }

    $pp.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

    try {
        foreach ($openPres in @($pp.Presentations)) {
            if ($openPres.FullName -ieq$rutaPpt) {
                try { $openPres.SlideShowWindow.View.Exit() } catch {}
                $openPres.Saved = [Microsoft.Office.Core.MsoTriState]::msoTrue$openPres.Close()
            }
        }
    } catch {}

    $pres = $pp.Presentations.Open($rutaPpt, $true,$false, $true)$pres.SlideShowSettings.ShowType = 1
    $pres.SlideShowSettings.RangeType = 1$pres.SlideShowSettings.AdvanceMode = 1

    $numMonitores = ([System.Windows.Forms.Screen]::AllScreens).Count
    if ($numMonitores -gt 1) {$pp.ShowPresenterView = [Microsoft.Office.Core.MsoTriState]::msoTrue
    } else {
        $pp.ShowPresenterView = [Microsoft.Office.Core.MsoTriState]::msoFalse
    }

    $ssw =$pres.SlideShowSettings.Run()
    Start-Sleep -Milliseconds 600

    try {
        if ($null -ne $ssw) {$ssw.Activate()
            if ($ssw.HWND -ne 0) { [CongresoWin]::ShowWindowAsync([IntPtr]$ssw.HWND, 3) | Out-Null
                [CongresoWin]::SetForegroundWindow([IntPtr]$ssw.HWND) | Out-Null
            }
        }
    } catch {}

    $ws = New-Object -ComObject WScript.Shell
    $ppProc = Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
    if ($ppProc) {$null = $ws.AppActivate($ppProc.Id)
    }

    while ($true) {
        Start-Sleep -Milliseconds 350
        $paseActivo =$false
        try {
            $w =$pres.SlideShowWindow
            if ($null -ne$w) {
                $viewState =$w.View.State
                if ($viewState -eq 1 -or$viewState -eq 2) {
                    $paseActivo =$true
                }
            }
        } catch {
            $paseActivo =$false
        }
        if (-not $paseActivo) {
            break
        }
    }
} finally {
    try {
        if ($null -ne$pres) {
            try { $pres.SlideShowWindow.View.Exit() } catch {}
            Start-Sleep -Milliseconds 200
            $pres.Saved = [Microsoft.Office.Core.MsoTriState]::msoTrue$pres.Close()
        }
    } catch {}

    try {
        if ($null -ne$pp) {
            $quedan = @($pp.Presentations).Count
            if ($quedan -eq 0) {$pp.Quit()
            }
        }
    } catch {}

    foreach ($obj in @($ssw, $pres,$pp)) {
        try {
            if ($null -ne$obj) {
                [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($obj)
            }
        } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    try {
        $ws2 = New-Object -ComObject WScript.Shell
        $appProcs = Get-Process | Where-Object { $_.MainWindowHandle -ne 0 -and$_.MainWindowTitle -like '*CongresoApp*' }
        foreach ($ap in$appProcs) {
            [CongresoWin]::ShowWindowAsync($ap.MainWindowHandle, 9) | Out-Null
            [CongresoWin]::SetForegroundWindow($ap.MainWindowHandle) \vert{} Out-Null$null = $ws2.AppActivate($ap.Id)
        }
    } catch {}
}
"""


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


HTML_ERROR_TEMPLATE = """<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8"><title>Error en Congreso_App</title></head>
<body style="background:#111726;color:#fff;font-family:sans-serif;padding:30px;">
  <h2 style="color:#f87171;">Se produjo un error al cargar Congreso_App</h2>
  <p>Ruta activa detectada: <code>{{ ruta_activa }}</code></p>
  <pre style="background:#1e293b;padding:16px;border-radius:8px;overflow:auto;color:#fca5a5;">{{ detalle_error }}</pre>
</body>
</html>"""

HTML_RED_FALLBACK = """<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8"><title>Red y Equipos</title></head>
<body style="background:#111726;color:#fff;font-family:sans-serif;padding:30px;">
  <h3>Red y Equipos</h3>
  <p id="infoRed">Cargando información de red...</p>
  <button onclick="window.pywebview.api.ir_a_agenda()">Volver a la Agenda</button>
  <script>
    window.addEventListener('pywebviewready', function() {
      window.pywebview.api.obtener_estado_red().then(function(d) {
        document.getElementById('infoRed').textContent = JSON.stringify(d, null, 2);
      });
    });
  </script>
</body>
</html>"""


def _render_simple(template_str, **ctx):
    out = template_str
    for k, v in ctx.items():
        token = "{{ " + k + " }}"
        if token in out:
            out = out.replace(token, "" if v is None else str(v))
    return out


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
                    f.write(f"[InternetShortcut]\nURL={uri}\n")
            return url_path
        elif SISTEMA == "Darwin":
            webloc_path = os.path.join(escritorio, f"{nombre_base}.webloc")
            if not os.path.exists(webloc_path):
                uri = "file://" + os.path.abspath(ruta_bk)
                plist = (
                    '<?xml version="1.0" encoding="UTF-8"?>\n'
                    '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" '
                    '"http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n'
                    '<plist version="1.0"><dict><key>URL</key><string>'
                    f"{uri}</string></dict></plist>\n"
                )
                with open(webloc_path, "w", encoding="utf-8") as f:
                    f.write(plist)
            return webloc_path
        else:
            desktop_path = os.path.join(escritorio, f"{nombre_base}.desktop")
            if not os.path.exists(desktop_path):
                with open(desktop_path, "w", encoding="utf-8
