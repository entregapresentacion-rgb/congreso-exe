def reproducir_presentacion(self, ruta_rel):
        _, _, ruta_activa = cargar_datos_congreso()
        carpeta_abs = os.path.join(ruta_activa, ruta_rel or "PPT")
        archivo = self._obtener_primer_archivo_presentacion(carpeta_abs)
        if not archivo or not os.path.exists(archivo):
            return {"ok": False, "mensaje": "No se encontró ninguna presentación en la carpeta del ponente."}

        ext = os.path.splitext(archivo)[1].lower()
        nombre_archivo = os.path.basename(archivo)
        nombre_sin_ext = os.path.splitext(nombre_archivo)[0]
        creationflags_oculto = getattr(subprocess, "CREATE_NO_WINDOW", 0)

        try:
            if SISTEMA == "Windows":
                if ext in (".pptx", ".pptm", ".ppt", ".ppsx", ".pps"):
                    ruta_ps = archivo.replace("'", "''")
                    ps_ppt = f"""
$ErrorActionPreference = 'SilentlyContinue'
$pp = $null
$pres = $null
$ssw = $null
try {{
    $pp = New-Object -ComObject PowerPoint.Application
    $pp.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
    try {{
        $pp.SlideShowWindows | ForEach-Object {{ $_.View.Exit() }}
    }} catch {{}}
    $pres = $pp.Presentations.Open('{ruta_ps}', $false, $false, $true)
    $pres.SlideShowSettings.ShowType = 1
    try {{
        $numMonitores = ([System.Windows.Forms.Screen]::AllScreens).Count
        if ($numMonitores -gt 1) {{
            $pp.ShowPresenterView = [Microsoft.Office.Core.MsoTriState]::msoTrue
        }}
    }} catch {{}}
    $ssw = $pres.SlideShowSettings.Run()
    Start-Sleep -Milliseconds 500
    try {{ $ssw.Activate() }} catch {{}}
    $ws = New-Object -ComObject WScript.Shell
    $ppProc = Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($ppProc) {{ $null = $ws.AppActivate($ppProc.Id) }}
    while ($true) {{
        Start-Sleep -Milliseconds 400
        try {{
            $w = $pres.SlideShowWindow
            if ($null -eq $w) {{ break }}
            $pos = $w.View.CurrentShowPosition
            if ($pos -lt 1) {{ break }}
        }} catch {{
            break
        }}
    }}
}} catch {{
    $p = Start-Process -FilePath '{ruta_ps}' -PassThru
    if ($p) {{ $p.WaitForExit() }}
}} finally {{
    try {{
        if ($null -ne $pres) {{
            $pres.Saved = [Microsoft.Office.Core.MsoTriState]::msoTrue
            $pres.Close()
        }}
    }} catch {{}}
    try {{
        $restantes = 0
        if ($null -ne $pp) {{ $restantes = @($pp.Presentations).Count }}
        if ($null -ne $pp -and $restantes -eq 0) {{
            $pp.Quit()
        }}
    }} catch {{}}
    foreach ($obj in @($ssw, $pres, $pp)) {{
        try {{
            if ($null -ne $obj) {{
                [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($obj)
            }}
        }} catch {{}}
    }}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}}
"""
                    subprocess.run(
                        [
                            "powershell",
                            "-NoProfile",
                            "-NonInteractive",
                            "-ExecutionPolicy",
                            "Bypass",
                            "-WindowStyle",
                            "Hidden",
                            "-Command",
                            ps_ppt,
                        ],
                        creationflags=creationflags_oculto,
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=None,
                    )
                elif ext == ".pdf":
                    edge_paths = [
                        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
                    ]
                    edge_exe = next((p for p in edge_paths if os.path.exists(p)), None)
                    if edge_exe:
                        proc = subprocess.Popen(
                            [edge_exe, "--new-window", "--start-fullscreen", archivo],
                            creationflags=creationflags_oculto,
                        )
                        time.sleep(0.8)
                        self._activar_ventana_por_titulo_o_proceso(nombre_sin_ext)
                        proc.wait()
                    else:
                        os.startfile(archivo)
                        time.sleep(0.8)
                        self._activar_ventana_por_titulo_o_proceso(nombre_sin_ext)
                elif ext in (".mp4", ".mov", ".avi", ".mkv", ".wmv", ".m4v"):
                    wmplayer = r"C:\Program Files\Windows Media Player\wmplayer.exe"
                    if os.path.exists(wmplayer):
                        proc = subprocess.Popen(
                            [wmplayer, "/fullscreen", archivo],
                            creationflags=creationflags_oculto,
                        )
                        time.sleep(0.8)
                        self._activar_ventana_por_titulo_o_proceso(nombre_sin_ext)
                        proc.wait()
                    else:
                        os.startfile(archivo)
                        time.sleep(0.8)
                        self._activar_ventana_por_titulo_o_proceso(nombre_sin_ext)
                elif ext == ".exe":
                    proc = subprocess.Popen(
                        [archivo],
                        cwd=os.path.dirname(archivo),
                        creationflags=creationflags_oculto,
                    )
                    time.sleep(0.6)
                    self._activar_ventana_por_titulo_o_proceso(nombre_sin_ext)
                    proc.wait()
                else:
                    os.startfile(archivo)
                    time.sleep(0.8)
                    self._activar_ventana_por_titulo_o_proceso(nombre_sin_ext)

                self._traer_ventana_agenda_al_frente()
            else:
                subprocess.Popen(["open", archivo])

            return {
                "ok": True,
                "mensaje": f"Presentación '{nombre_archivo}' finalizada. De vuelta en la agenda.",
            }
        except Exception as e:
            self._traer_ventana_agenda_al_frente()
            return {"ok": False, "mensaje": f"Error al reproducir '{nombre_archivo}': {e}"}
