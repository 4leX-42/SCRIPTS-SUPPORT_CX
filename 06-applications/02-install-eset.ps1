#Requires -RunAsAdministrator

<#
.SYNOPSIS
    [ES] Instala ESET Endpoint sin asistencia, incluso cuando el instalador no admite modo silencioso.
    [EN] Installs ESET Endpoint unattended, even when the installer has no silent mode.
.DESCRIPTION
    - Deteccion precisa: busca "ESET Endpoint" (NO matchea "ESET Management Agent")
    - Modo Recording: lanza el instalador y espera a que termines manualmente
    - Diagnostico completo: pre/post install con registro, servicios y procesos
    - Log detallado en LOGS_Script
.PARAMETER Modo
    'Diagnostico' = Solo muestra estado actual (no instala)
    'Instalar'    = Recording mode: lanza instalador, espera interaccion manual
    'Silent'      = Intenta --silent --accepteula (puede no funcionar)
.EXAMPLE
    .\ESET-Deploy.ps1 -Modo Instalar
    .\ESET-Deploy.ps1 -Modo Diagnostico
.NOTES
    Contexto: admin
#>
param(
    [ValidateSet('Diagnostico','Instalar','Silent')]
    [string]$Modo = 'Instalar'
)

$ErrorActionPreference = 'Continue'
$Source  = if ($env:SOPORTE_ORIGEN_PAQUETES) { $env:SOPORTE_ORIGEN_PAQUETES } else { '\\servidor\utilidades\1.Node_Preparation' }
$LogDir  = "$env:USERPROFILE\LOGS_Script"
if (-not (Test-Path $LogDir)) { New-Item -Path $LogDir -ItemType Directory -Force | Out-Null }
$LogFile = "$LogDir\ESET_Deploy_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"

# ==============================================
# FUNCIONES
# ==============================================

function Write-Log {
    param([string]$Msg, [string]$Level = 'INFO')
    $entry = "[$(Get-Date -Format 'HH:mm:ss')] [$Level] $Msg"
    switch ($Level) {
        'ERROR' { Write-Host $entry -ForegroundColor Red }
        'WARN'  { Write-Host $entry -ForegroundColor Yellow }
        'OK'    { Write-Host $entry -ForegroundColor Green }
        default { if (-not $Script:Ui.Live) { Write-Host $entry } }   # con la interfaz, lo mismo ya sale en su linea de color
    }
    Add-Content -Path $LogFile -Value $entry
}

function Get-ESETStatus {
    <#
    .SYNOPSIS  Diagnostico completo de ESET - registro, servicios, procesos
               Detecta SOLO "ESET Endpoint" (no confunde con Management Agent)
    #>
    param([string]$Label = 'CHECK')

    Write-Host ""
    Write-Host "  +====================================================+" -ForegroundColor Cyan
    Write-Host "  |  $Label" -ForegroundColor Cyan -NoNewline
    Write-Host (' ' * (50 - $Label.Length)) -NoNewline
    Write-Host "|" -ForegroundColor Cyan
    Write-Host "  +====================================================+" -ForegroundColor Cyan
    Write-Log ""
    Write-Log "== $Label =="

    # -- Registro: lectura FRESCA (sin cache) --
    Write-Log "  Leyendo registro (sin cache)..."
    $allApps = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    ) | ForEach-Object {
        Get-ItemProperty $_ -EA SilentlyContinue
    } | Where-Object { $_.DisplayName }

    # Buscar CUALQUIER entrada ESET para diagnostico
    $allEset = @($allApps | Where-Object { $_.DisplayName -like '*ESET*' })
    # Buscar SOLO ESET Endpoint (la que nos importa)
    $endpointOnly = @($allApps | Where-Object {
        $_.DisplayName -like '*ESET Endpoint*'
    })

    Write-Host ""
    Write-Host "  -- Registro (todas las entradas ESET) --" -ForegroundColor DarkGray
    Write-Log "  --- Registro: Todas las entradas ESET ---"

    if ($allEset) {
        foreach ($app in $allEset) {
            $isEndpoint = $app.DisplayName -like '*ESET Endpoint*'
            $marker = if ($isEndpoint) { ' ** ENDPOINT **' } else { ' (otro producto)' }
            $color  = if ($isEndpoint) { 'Green' } else { 'DarkGray' }

            Write-Host "    $($app.DisplayName)$marker" -ForegroundColor $color
            Write-Host "      Version: $($app.DisplayVersion)  |  Instalado: $($app.InstallDate)" -ForegroundColor DarkGray
            Write-Log "    $($app.DisplayName)$marker"
            Write-Log "      Version: $($app.DisplayVersion), InstallDate: $($app.InstallDate), Publisher: $($app.Publisher)"
        }
    } else {
        Write-Host "    (ninguna entrada ESET en registro)" -ForegroundColor Yellow
        Write-Log "    (ninguna entrada ESET en registro)"
    }

    # -- Servicios --
    Write-Host ""
    Write-Host "  -- Servicios ESET --" -ForegroundColor DarkGray
    Write-Log "  --- Servicios ---"

    $services = Get-Service | Where-Object {
        $_.DisplayName -match 'ESET|ekrn|esets' -or $_.Name -match 'ekrn|esets'
    }

    if ($services) {
        foreach ($svc in $services) {
            $statusColor = switch ($svc.Status) {
                'Running' { 'Green' }
                'Stopped' { 'Red' }
                default   { 'Yellow' }
            }
            Write-Host "    $($svc.Name) ($($svc.DisplayName))" -NoNewline
            Write-Host " -> $($svc.Status)" -ForegroundColor $statusColor
            Write-Log "    $($svc.Name) ($($svc.DisplayName)) -> $($svc.Status)"
        }
    } else {
        Write-Host "    (ningun servicio ESET activo)" -ForegroundColor Yellow
        Write-Log "    (ningun servicio ESET activo)"
    }

    # -- Procesos --
    Write-Host ""
    Write-Host "  -- Procesos ESET --" -ForegroundColor DarkGray
    Write-Log "  --- Procesos ---"

    $procs = Get-Process | Where-Object {
        $_.Name -match 'ekrn|egui|eset|esets|epi_win'
    }

    if ($procs) {
        foreach ($p in $procs) {
            $mem = [math]::Round($p.WorkingSet64 / 1MB, 1)
            Write-Host "    PID $($p.Id): $($p.Name) (${mem}MB)" -ForegroundColor DarkGray
            Write-Log "    PID $($p.Id): $($p.Name) (${mem}MB, Path: $($p.Path))"
        }
    } else {
        Write-Host "    (ningun proceso ESET corriendo)" -ForegroundColor Yellow
        Write-Log "    (ningun proceso ESET corriendo)"
    }

    # -- Ficheros en disco --
    Write-Host ""
    Write-Host "  -- Ficheros en disco --" -ForegroundColor DarkGray
    Write-Log "  --- Ficheros en disco ---"

    $esetPaths = @(
        "$env:ProgramFiles\ESET",
        "${env:ProgramFiles(x86)}\ESET",
        "$env:ProgramData\ESET"
    )
    foreach ($p in $esetPaths) {
        if (Test-Path $p) {
            $size = (Get-ChildItem $p -Recurse -EA SilentlyContinue | Measure-Object -Property Length -Sum).Sum
            $sizeMB = [math]::Round($size / 1MB, 1)
            Write-Host "    $p (${sizeMB}MB)" -ForegroundColor Green
            Write-Log "    EXISTE: $p (${sizeMB}MB)"
        } else {
            Write-Host "    $p (no existe)" -ForegroundColor DarkGray
            Write-Log "    NO EXISTE: $p"
        }
    }

    # -- Resultado --
    Write-Host ""
    $result = @{
        EndpointInstalled = ($endpointOnly.Count -gt 0)
        ServiceRunning    = @($services | Where-Object { $_.Status -eq 'Running' }).Count -gt 0
        AnyEset           = ($allEset.Count -gt 0)
        EndpointEntries   = $endpointOnly
    }

    if ($result.EndpointInstalled) {
        Write-Host "  RESULTADO: ESET Endpoint INSTALADO" -ForegroundColor Green
        Write-Log "  RESULTADO: ESET Endpoint INSTALADO"
        if ($result.ServiceRunning) {
            Write-Host "  Servicio ekrn: ACTIVO" -ForegroundColor Green
            Write-Log "  Servicio ekrn: ACTIVO"
        }
    } elseif ($result.AnyEset) {
        Write-Host "  RESULTADO: Hay productos ESET pero NO es Endpoint" -ForegroundColor Yellow
        Write-Host "  (ESET Management Agent u otro - NO cuenta como Endpoint instalado)" -ForegroundColor Yellow
        Write-Log "  RESULTADO: ESET presente pero NO Endpoint"
    } else {
        Write-Host "  RESULTADO: ESET Endpoint NO INSTALADO" -ForegroundColor Red
        Write-Log "  RESULTADO: ESET Endpoint NO INSTALADO"
    }

    return $result
}

# ==============================================
# EJECUCION
# ==============================================

#region Interfaz de consola (generada con 99-repo-tools/04-embed-ui.ps1, no editar aqui)
# Interfaz de consola: logo animado, pasos que se pliegan y estilo comun. Solo dibuja, no cambia lo que hace el script.
# Sale en una consola de verdad de Windows 10 o 11 (en la clasica de Windows 10, sin logo). Redirigida, remota o mas antigua: el texto de siempre.
# Se edita en 99-repo-tools/console-ui.psm1 y se copia a los scripts con 99-repo-tools/04-embed-ui.ps1.
$Script:UiPrompt = [string][char]0x203A      # >
$Script:UiClasica = -not $env:WT_SESSION -and [Environment]::OSVersion.Version.Build -lt 22621   # consola de Windows 10: sin logo y con simbolos que tiene su letra
$Script:Sq = [string][char]$(if ($Script:UiClasica) { 0x25A0 } else { 0x25CF })     # paso hecho o en curso
$Script:Sqo = [string][char]0x25CB    # paso que falta
$Script:Rail = [string][char]0x2502   # linea vertical
$Script:Coin = $(if ($Script:UiClasica) { 'B' } else { [string][char]0x20BF })   # moneda que avanza por la barra
$Script:Bar1 = [string][char]$(if ($Script:UiClasica) { 0x2500 } else { 0x2501 }); $Script:Bar0 = [string][char]0x2500
$Script:UiEsc = [string][char]27
$Script:UiRgb = @{ a = '214;32;52'; h = '255;120;126'; f = '237;237;237'; m = '158;158;158'; d = '92;92;92'; y = '242;193;78'; b = '255;255;255;1'; n = '92;92;92;22'; c = '250;180;30' }   # a = rojo de marca (donde estas), h = rojo claro (fallo), f = blanco (hecho), b = negrita, n = la quita, c = barra de progreso
$Script:Ui16 = @{ a = 'Red'; h = 'Red'; f = 'White'; m = 'Gray'; d = 'DarkGray'; y = 'Yellow'; b = 'White'; n = 'DarkGray'; c = 'Yellow' }   # consola sin color de 24 bits
$Script:Ui = @{ Live = $false; Size = ''; Hold = $false; OnPrompt = $null; Vt = $false; Steps = @(); At = -1; Title = ''; Foot = ''; Trim = $false; Errs = 0; Warns = 0; Progress = 'Continue'; Fin = $false; Fresh = $false; Buf = ''; Last = ''; Sum = @{}; Prompt = $false
    Head = ''; Body = @(); Alerts = @(); Dyn = @(); Prev = @(); Shown = -1; Top = 0; NoLogo = $false }

#region Logo animado (solo dibujo). Lo pinta otro hilo en las lineas 2 a 5; la interfaz va debajo (Ui.Top)
# Solo en Windows 11 o Windows Terminal: la fuente de la consola clasica no trae estos puntos. Si un paso no cabe, se oculta.
$Script:Logo = $null
$Script:LogoWorker = {
param($S, $UiHost)
$CICLO = 12000.0
$esc = [char]27; $W = 40
$bit = @(@(1, 2, 4, 64), @(8, 16, 32, 128))   # bit braille por columna y fila
$ROJO = 191, 20, 41; $OSCURO = 160, 11, 32; $LUZ = 255, 120, 126; $GRIS = 118, 132, 143; $BLANCO = 237, 237, 237
function Get-Azar([double]$n) { $v = [math]::Sin($n * 127.1 + 3.7) * 43758.5453; $v - [math]::Floor($v) }
function Get-Mezcla($a, $b, [double]$k) { $k = [math]::Max(0.0, [math]::Min(1.0, $k)); '{0};{1};{2}' -f [int]($a[0] + ($b[0] - $a[0]) * $k), [int]($a[1] + ($b[1] - $a[1]) * $k), [int]($a[2] + ($b[2] - $a[2]) * $k) }
function Get-Tono($a, [double]$k) { '{0};{1};{2}' -f [int]($a[0] * $k), [int]($a[1] * $k), [int]($a[2] * $k) }
function Get-Linea([hashtable]$celdas, [int]$fila) {
    $sb = [Text.StringBuilder]::new(1024)
    for ($c = 0; $c -lt $W; $c++) { $x = $celdas[$fila * 100 + $c]; if ($x) { [void]$sb.Append("$esc[38;2;$($x[1])m$($x[0])") } else { [void]$sb.Append(' ') } }
    [void]$sb.Append("$esc[0m$esc[K`n"); $sb.ToString()
}
function Add-Nombre([hashtable]$g, [int]$fila) { $i = 0; foreach ($l in 'ANDERSEN'.ToCharArray()) { $g[$fila * 100 + $i * 4] = @("$esc[1m$l$esc[22m", '255;255;255'); $i++ } }
$puntos = [Collections.Generic.List[object]]::new()
foreach ($x in 0..55) {
    $u = $x / 55; $arr = 11 - 11 * [math]::Pow([math]::Min(1.0, $u / 0.76), 1.9); $aba = 11 - 11 * [math]::Pow([math]::Max(0.0, ($u - 0.12) / 0.88), 1.9)
    foreach ($y in [int]$arr..[int]$aba) { $puntos.Add(@(([int][math]::Floor($y / 4) * 100 + 4 + ($x -shr 1)), $bit[$x -band 1][$y % 4], ((Get-Azar ($x * 7.3 + $y * 31.1)) * 6.283), ($CICLO / 6.283185307 / (3 + [int][math]::Floor(3 * (Get-Azar ($x * 3.1 + $y * 17.9))))), $u)) }
}
$tono = @{}; foreach ($p in $puntos) { $tono[$p[0]] = $p[4] }
function Get-Efecto2([double]$t, [bool]$fijo) {
    $g = @{}; $m = @{}; $ola = ($t % 6000) / 1500 - 0.25; $entra = $t / 700
    foreach ($p in $puntos) {
        if ($fijo) { $m[$p[0]] = [int]$m[$p[0]] -bor $p[1]; continue }
        if ($p[4] -gt $entra) { continue }
        $d = $p[4] - $ola
        if ([math]::Sin($t / $p[3] + $p[2]) -gt -0.55 -or ($d -gt -0.18 -and $d -lt 0.1)) { $m[$p[0]] = [int]$m[$p[0]] -bor $p[1] }
    }
    foreach ($k in $m.Keys) {
        $u = $tono[$k]; $d = $u - $ola; $l = if ($fijo) { 0.0 } else { [math]::Exp(-[math]::Pow($d / $(if ($d -lt 0) { 0.2 } else { 0.09 }), 2)) }
        $base = (Get-Mezcla $ROJO $OSCURO ([math]::Floor($k / 100) * 0.35)).Split(';').ForEach({ [int]$_ })
        $q = if ($fijo) { 1.0 } else { 0.62 + 0.38 * [math]::Sin($t * 18.849555922 / $CICLO + $k * 1.7) }
        $g[$k] = @([string][char](0x2800 + $m[$k]), (Get-Mezcla (Get-Tono $base (0.6 + 0.4 * $q)).Split(';').ForEach({ [int]$_ }) $LUZ $l))
    }
    foreach ($i in 0..8) {
        $v = $CICLO / (8 + [int][math]::Floor(3 * (Get-Azar ($i * 5.3)))); $f = (($t + 900 * (Get-Azar ($i * 9.1)) * 3) % $v) / $v; if ($fijo -or $t -lt 800) { break }
        $x = [int](54 + 16 * $f * (0.5 + (Get-Azar ($i * 2.7)))); $y = [int](3 - 3.4 * $f + 3 * (Get-Azar ($i * 6.1))); if ($y -lt 0 -or $y -gt 11 -or $x -gt 70) { continue }
        $k = [int][math]::Floor($y / 4) * 100 + 4 + ($x -shr 1); if (-not $g.ContainsKey($k)) { $g[$k] = @([string][char](0x2800 + $bit[$x -band 1][$y % 4]), (Get-Tono $LUZ (1 - $f))) }
    }
    Add-Nombre $g 3; $g
}

function Get-LogoFrame([double]$t, [bool]$fijo) {
    $g = Get-Efecto2 $t $fijo; $o = ''
    foreach ($r in 0..3) { $o += "$esc[$($r + 2);2H" + (Get-Linea $g $r).TrimEnd("`n") }
    return "$esc[?2026h${esc}7$o${esc}8$esc[?2026l"
}
[Threading.Thread]::CurrentThread.Priority = 'BelowNormal'
$cache = New-Object 'string[]' 300; $clock = [Diagnostics.Stopwatch]::StartNew()
$last = ''; $same = 0
while (-not $S.Stop) {
    if ($S.Page) {
        # La ventana ha cambiado de tamano: con el nuevo quieto 200 ms, se repinta entera
        $z = "$([Console]::WindowWidth)x$([Console]::WindowHeight)"
        if ($z -ne $S.Size) { if ($z -eq $last) { $same++ } else { $last = $z; $same = 0 } } else { $last = ''; $same = 0 }
        if ($same -ge 5) { $UiHost.Write("$esc[?7l$esc[2J$($S.Page)$esc[?7h"); $S.Size = $z; $same = 0 }
    }
    $n = [int][math]::Floor($clock.Elapsed.TotalMilliseconds / 40); $i = $n % 300
    if ($S.Show) {
        $c = if ($n -ge 300 -and $cache[$i]) { $cache[$i] } else { Get-LogoFrame ($n * 40) $false }
        if ($n -ge 300) { $cache[$i] = $c }
        [Threading.Monitor]::Enter($S.SyncRoot)
        try { if ($S.Show) { $UiHost.Write($c); $S.Frames++ } } finally { [Threading.Monitor]::Exit($S.SyncRoot) }
    }
    $wait = ($n + 1) * 40 - $clock.Elapsed.TotalMilliseconds; if ($wait -gt 1) { [Threading.Thread]::Sleep([int]$wait) }
}
if ($S.Show) { $UiHost.Write((Get-LogoFrame 0 $true)) }
}
function Start-Logo {
    # Si algo falla, la interfaz sigue igual sin logo
    try {
        if (-not $Script:Ui.Vt -or [Console]::WindowWidth -lt 42) { return }
        if ($Script:UiClasica) { return }
        $s = [hashtable]::Synchronized(@{ Stop = $false; Show = $false; Frames = 0; Page = ''; Size = '' })
        $ps = [powershell]::Create(); [void]$ps.AddScript($Script:LogoWorker.ToString()).AddArgument($s).AddArgument($Host.UI)
        $Script:Logo = @{ State = $s; Ps = $ps; Run = $ps.BeginInvoke() }
    } catch { $Script:Logo = $null }
}
function Stop-Logo {
    # Deja la flecha completa y quieta
    if (-not $Script:Logo) { return }
    $Script:Logo.State.Stop = $true
    try { [void]$Script:Logo.Run.AsyncWaitHandle.WaitOne(1000) } catch {}
    $Script:Logo = $null
}
function Set-UiTop([int]$Top) {
    # Cambia el hueco del logo con el hilo parado, para que no pinte encima de la interfaz
    $u = $Script:Ui; if ($u.Top -eq $Top) { return }
    $s = $Script:Logo.State
    [Threading.Monitor]::Enter($s.SyncRoot)
    try { $u.Top = $Top; & $Script:UiCls; $u.Prev = @(); $s.Show = ($Top -gt 0) } finally { [Threading.Monitor]::Exit($s.SyncRoot) }
}
function Clear-Ui { try { if ($Script:Ui.Top) { Microsoft.PowerShell.Utility\Write-Host "$($Script:UiEsc)[$($Script:Ui.Top + 1);1H$($Script:UiEsc)[J" -NoNewline } else { & $Script:UiCls } } catch {} }
#endregion

function Start-Ui {
    try {
        if ([Console]::IsOutputRedirected -or [Console]::IsInputRedirected -or [Console]::WindowHeight -lt 10) { return }
        $Script:Ui.Vt = [bool]$Host.UI.SupportsVirtualTerminal
        $Script:Ui.Live = $true
        & $Script:UiCls
        Start-Logo
    } catch { $Script:Ui.Live = $false }
}
function Get-UiRoom {
    # Lineas libres para el contenido del paso, con el logo puesto
    $u = $Script:Ui
    $used = 6 + [Math]::Max(0, $u.At) + [int]($u.At -gt 0) + $u.Dyn.Count + $(if ($u.Foot) { 2 } else { 0 })
    $used += $u.Alerts.Count
    return [Math]::Max(1, [Console]::WindowHeight - 7 - $used)
}
function Test-UiConsole {
    # La interfaz solo sale en una consola de verdad de Windows 10 o 11; si no, el script pinta como siempre
    try {
        if ([Console]::IsOutputRedirected -or [Console]::IsInputRedirected) { return $false }
        if ([Console]::WindowHeight -lt 24 -or [Console]::WindowWidth -lt 60) { return $false }
        if ("$($ExecutionContext.SessionState.LanguageMode)" -ne 'FullLanguage') { return $false }
        return [bool]($Host.UI.SupportsVirtualTerminal -and ($env:WT_SESSION -or [Environment]::OSVersion.Version.Build -ge 15063))
    } catch { return $false }
}
function Get-UiCut([string]$Text, [int]$Less) {
    # Una sola linea en pantalla; el texto entero esta en el log
    $m = (Get-UiWidth) - $Less; if ($Text.Length -gt $m) { return $Text.Substring(0, $m - 3) + '...' }; return $Text
}
function Get-UiWidth { $w = 79; try { $w = [Console]::WindowWidth - 1 } catch {}; return [Math]::Max(40, [Math]::Min(96, $w)) }
function Get-SegLength($Seg) { $n = 0; for ($i = 1; $i -lt $Seg.Count; $i += 2) { $n += "$($Seg[$i])".Length }; return $n }
function Limit-Seg($Seg, [int]$Max) {
    # Recorta una linea al ancho: una linea partida por la consola descolocaria el resto
    $r = @(); $n = 0
    for ($i = 1; $i -lt $Seg.Count; $i += 2) {
        $t = "$($Seg[$i])"; if ($n + $t.Length -gt $Max) { $t = $t.Substring(0, [Math]::Max(0, $Max - $n)) }
        $n += $t.Length; $r += $Seg[$i - 1], $t
    }
    return , $r
}
function Split-UiText([string]$Text, [int]$Width) {
    $out = @(); $line = ''
    foreach ($w in $Text -split ' ') {
        while ($w.Length -gt $Width) { if ($line) { $out += $line; $line = '' }; $out += $w.Substring(0, $Width); $w = $w.Substring($Width) }
        if ($line -and ($line.Length + 1 + $w.Length) -gt $Width) { $out += $line; $line = $w } elseif ($line) { $line += " $w" } else { $line = $w }
    }
    return @($out + $line)
}
function ConvertTo-AnsiLine($Seg) { $s = ''; for ($i = 1; $i -lt $Seg.Count; $i += 2) { if ("$($Seg[$i])") { $s += "$($Script:UiEsc)[38;2;$($Script:UiRgb[$Seg[$i - 1]])m$($Seg[$i])" } }; return "$s$($Script:UiEsc)[0m" }
function Write-SegPlain($Seg) {
    if ($Script:Ui.Vt) { Microsoft.PowerShell.Utility\Write-Host (ConvertTo-AnsiLine $Seg); return }
    for ($i = 1; $i -lt $Seg.Count; $i += 2) { if ("$($Seg[$i])") { Microsoft.PowerShell.Utility\Write-Host $Seg[$i] -ForegroundColor $Script:Ui16[$Seg[$i - 1]] -NoNewline } }
    Microsoft.PowerShell.Utility\Write-Host ''
}
function Disable-Ui {
    # Ha fallado el dibujo: se apaga y el script sigue con texto. Lo que habia en el paso se repite para no perder nada
    $u = $Script:Ui; $u.Live = $false; $u.Hold = $false
    try { Stop-Logo } catch {}
    try { Microsoft.PowerShell.Utility\Write-Host "$(if ($u.Vt) { "$($Script:UiEsc)[?25h$($Script:UiEsc)[?7h$($Script:UiEsc)[0m" })"; foreach ($b in @($u.Body) + @($u.Dyn)) { Microsoft.PowerShell.Utility\Write-Host ('  ' + (-join @(for ($i = 1; $i -lt $b.Count; $i += 2) { $b[$i] }))) } } catch {}
}
function Update-Ui { try { Show-UiFrame } catch { Disable-Ui } }
function Show-UiFrame {
    if (-not $Script:Ui.Live -or $Script:Ui.Hold) { return }
    if ($Script:Ui.Trim) { $room = Get-UiRoom; while ($Script:Ui.Body.Count -gt 1 -and $Script:Ui.Body.Count -gt $room) { $Script:Ui.Body.RemoveAt(0) } }   # Hold: se juntan lineas y se pintan de una vez
    $u = $Script:Ui; $w = Get-UiWidth
    $z = "$([Console]::WindowWidth)x$([Console]::WindowHeight)"
    if ($u.Size -ne $z) { if ($u.Size) { & $Script:UiCls; $u.Prev = @(); $u.Shown = -1 }; $u.Size = $z }
    if ($Script:Logo) { $Script:Logo.State.Page = '' }
    $rows = New-Object System.Collections.Generic.List[object]
    if ($Script:UiClasica) { $rows.Add(@('f', '')); $rows.Add(@('b', '  A   N   D   E   R   S   E   N')) }   # sin logo, el nombre
    $rows.Add(@('f', '')); $rows.Add(@('a', '  > ', 'b', ($u.Title.ToCharArray() -join ' '), 'n', "   $env:COMPUTERNAME")); $rows.Add(@('f', ''))
    $pad = 15; foreach ($x in $u.Steps) { $pad = [Math]::Max($pad, $x.Length) }
    for ($i = 0; $i -lt $u.At; $i++) { $rows.Add(@('f', "  $($Script:Sq)", 'm', ('  ' + $u.Steps[$i].PadRight($pad) + ' ' + $u.Sum[$u.Steps[$i]]))) }
    $promptRow = -1
    if ($u.At -ge 0) {
        if ($u.At) { $rows.Add(@('d', "  $($Script:Rail)")) }
        $rows.Add(@('a', "  $($Script:Sq)  ", 'b', "$($u.Steps[$u.At])")); $rows.Add(@('a', "  $($Script:Rail)"))
        foreach ($b in $u.Body) { $rows.Add(@('a', "  $($Script:Rail)  ") + $b) }
        foreach ($b in $u.Dyn) { $rows.Add(@('a', "  $($Script:Rail)  ") + $b) }
        $promptRow = $rows.Count - 1
        if ($u.Foot -and -not $u.Prompt) { $rows.Add(@('a', "  $($Script:Rail)")); $rows.Add(@('a', "  $($Script:Rail)  ", 'd', $u.Foot)) }
        if ($u.Body.Count -or $u.Dyn.Count -or $u.Foot) { $rows.Add(@('a', "  $($Script:Rail)")) }
    }
    foreach ($x in $u.Alerts) { foreach ($t in (Split-UiText $x ($w - 6))) { $rows.Add(@('h', "  x  $t")) } }
    $h = [Console]::WindowHeight - 2
    if ($Script:Logo) {
        if ($rows.Count -gt $h - 5) { $u.NoLogo = $true }   # no cabe: sin logo hasta el paso siguiente
        Set-UiTop $(if ($u.NoLogo) { 0 } else { 5 })
        $h -= $u.Top
    }
    # Los pasos que faltan solo se ensenan si caben
    $left = $u.Steps.Count - $u.At - 1
    if ($rows.Count + $left -le $h) { for ($i = $u.At + 1; $i -lt $u.Steps.Count; $i++) { $rows.Add(@('d', "  $($Script:Sqo)", 'm', "  $($u.Steps[$i])")) } }
    if ($rows.Count -gt $h) {
        # No cabe (lista larga, ventana pequena): el contenido va seguido, con desplazamiento, para que no se pierda ninguna linea
        if ($u.Shown -lt 0) { Clear-Ui; $u.Shown = 0; Write-SegPlain @('a', "  $($Script:Sq)  ", 'b', "$($u.Steps[$u.At])") }
        for (; $u.Shown -lt $u.Body.Count; $u.Shown++) { Write-SegPlain (@('f', '     ') + $u.Body[$u.Shown]) }
        if ($u.Dyn.Count) {
            $s = Limit-Seg (@('f', '     ') + $u.Dyn[-1]) $w
            if ($u.Prompt) { foreach ($b in @($u.Dyn | Select-Object -SkipLast 1)) { Write-SegPlain (@('f', '     ') + $b) }; Microsoft.PowerShell.Utility\Write-Host (-join @(for ($i = 1; $i -lt $s.Count; $i += 2) { $s[$i] })) -ForegroundColor White -NoNewline }
            else { $t = ''; for ($i = 1; $i -lt $s.Count; $i += 2) { $t += $s[$i] }; Microsoft.PowerShell.Utility\Write-Host ("`r" + $t.PadRight($w) + "`r") -NoNewline }
        }
        $u.Prev = @(); return
    }
    if ($u.Shown -ge 0) { Clear-Ui; $u.Shown = -1; $u.Prev = @() }
    $new = @($rows | ForEach-Object { ConvertTo-AnsiLine (Limit-Seg $_ $w) })
    $max = [Math]::Max($new.Count, $u.Prev.Count)
    if ($u.Vt) {
        $sb = New-Object Text.StringBuilder; [void]$sb.Append("$($Script:UiEsc)[?25l")
        for ($i = 0; $i -lt $max; $i++) {
            $n = if ($i -lt $new.Count) { $new[$i] } else { '' }
            if ($i -ge $u.Prev.Count -or $u.Prev[$i] -cne $n) { [void]$sb.Append("$($Script:UiEsc)[$($i + 1 + $u.Top);1H$n$($Script:UiEsc)[K") }
        }
        [void]$sb.Append("$($Script:UiEsc)[$($new.Count + 1 + $u.Top);1H$($Script:UiEsc)[J")
        if ($u.Prompt) { [void]$sb.Append("$($Script:UiEsc)[$($promptRow + 1 + $u.Top);$([Math]::Min($w, (Get-SegLength $rows[$promptRow])) + 1)H") } else { [void]$sb.Append("$($Script:UiEsc)[$($new.Count + 1 + $u.Top);1H") }
        if ($u.Prompt) { [void]$sb.Append("$($Script:UiEsc)[?25h") }
        Microsoft.PowerShell.Utility\Write-Host $sb.ToString() -NoNewline
        if ($Script:Logo) {
            $pg = New-Object Text.StringBuilder; for ($i = 0; $i -lt $new.Count; $i++) { [void]$pg.Append("$($Script:UiEsc)[$($i + 1 + $u.Top);1H$($new[$i])") }
            $end = if ($u.Prompt) { "$($promptRow + 1 + $u.Top);$([Math]::Min($w, (Get-SegLength $rows[$promptRow])) + 1)" } else { "$($new.Count + 1 + $u.Top);1" }
            $Script:Logo.State.Size = $z; $Script:Logo.State.Page = "$pg$($Script:UiEsc)[${end}H"
        }
    } else {
        $top = [Console]::WindowTop
        for ($i = 0; $i -lt $max; $i++) {
            $n = if ($i -lt $new.Count) { $new[$i] } else { '' }
            if ($i -lt $u.Prev.Count -and $u.Prev[$i] -ceq $n) { continue }
            [Console]::SetCursorPosition(0, $top + $i); Microsoft.PowerShell.Utility\Write-Host (' ' * $w) -NoNewline; [Console]::SetCursorPosition(0, $top + $i)
            if ($i -lt $rows.Count) { $s = Limit-Seg $rows[$i] $w; for ($j = 1; $j -lt $s.Count; $j += 2) { if ("$($s[$j])") { Microsoft.PowerShell.Utility\Write-Host $s[$j] -ForegroundColor $Script:Ui16[$s[$j - 1]] -NoNewline } } }
        }
        if ($u.Prompt) { [Console]::SetCursorPosition([Math]::Min($w, (Get-SegLength $rows[$promptRow])), $top + $promptRow) } else { [Console]::SetCursorPosition(0, $top + $new.Count) }
    }
    $u.Prev = $new
}
function Set-UiStep([string]$Name) {
    # Abre un paso; el anterior se pliega con su resumen (Set-UiSummary)
    $u = $Script:Ui
    if ($u.Steps -notcontains $Name) { $u.Steps = @($u.Steps | Select-Object -First ($u.At + 1)) + $Name + @($u.Steps | Select-Object -Skip ($u.At + 1)) }
    $u.At = [Array]::IndexOf($u.Steps, $Name); $u.Body.Clear(); $u.Dyn = @(); $u.NoLogo = $false; $u.Foot = ''
    if ($u.Trim) { $u.Alerts.Clear(); $u.Errs = 0; $u.Warns = 0 }
    if ($u.Shown -ge 0) { Microsoft.PowerShell.Utility\Write-Host ''; $u.Shown = -1; Clear-Ui; $u.Prev = @() }
    if ($u.Live) { Update-Ui } else { Microsoft.PowerShell.Utility\Write-Host ''; Write-SegPlain @('a', "  $($Script:Sq)  ", 'b', $Name) }
}
function Set-UiSummary([string]$Name, [string]$Text) { $Script:Ui.Sum[$Name] = $Text }
function Set-UiDyn([object[]]$Lines = @()) { if ($Script:Ui.Live) { $Script:Ui.Dyn = @($Lines); Update-Ui } }
function Add-UiLine($Seg) { if ($Script:Ui.Live) { $Script:Ui.Body.Add($Seg); Update-Ui } else { Write-SegPlain (@('f', '     ') + $Seg) } }
function Add-UiText([string]$Color, [string]$Text, [string]$Mark = '') {
    # Texto largo en varias lineas; la marca (!, x) solo en la primera. Redirigido va entero en una linea
    if (-not $Script:Ui.Live) { Add-UiLine @($Color, "$Mark$Text"); return }
    $first = $true
    foreach ($t in (Split-UiText $Text ((Get-UiWidth) - 6 - $Mark.Length))) { $Script:Ui.Body.Add(@($Color, $(if ($first) { $Mark } else { ' ' * $Mark.Length }), $(if ($Mark) { 'f' } else { $Color }), $t)); $first = $false }
    Update-Ui
}
function Get-UiBar([double]$Frac, [int]$Width) {
    $n = [int][Math]::Floor([Math]::Max(0.0, [Math]::Min(1.0, $Frac)) * ($Width - 1))
    return , @('c', ($Script:Bar1 * $n), 'c', $Script:Coin, 'd', ($Script:Bar0 * ($Width - 1 - $n)))
}

function Select-UiRow([string]$Title, [string[]]$Rows) {
    # Menu de flechas: devuelve el indice, o -1 con Esc
    $sel = 0
    while ($true) {
        $d = @(, @('m', $Title)) + , @('f', '')
        for ($i = 0; $i -lt $Rows.Count; $i++) { $on = $i -eq $sel; $d += , @('a', $(if ($on) { '> ' } else { '  ' }), $(if ($on) { 'b' } else { 'm' }), (Get-UiCut "$($i + 1)  $($Rows[$i])" 9)) }
        Set-UiDyn ($d + , @('f', '') + , @('d', 'flechas y enter, o el numero; esc cancela'))
        $k = [Console]::ReadKey($true)
        switch ("$($k.Key)") {
            'UpArrow'   { $sel = ($sel + $Rows.Count - 1) % $Rows.Count }
            'DownArrow' { $sel = ($sel + 1) % $Rows.Count }
            'Enter'     { Set-UiDyn; return $sel }
            'Escape'    { Set-UiDyn; return -1 }
            default     { if ("$($k.KeyChar)" -match '^[1-9]$' -and [int]"$($k.KeyChar)" -le $Rows.Count) { Set-UiDyn; return ([int]"$($k.KeyChar)" - 1) } }
        }
    }
}

# --- Puente: con la interfaz abierta, Write-Host y Read-Host del script pintan en el paso ---
function Open-Ui([string]$Title, [string[]]$Steps) {
    if (-not (Test-UiConsole)) { return }
    $u = $Script:Ui; $u.Title = $Title; $u.Steps = @($Steps); $u.At = -1; $u.Trim = $true; $u.Sum = @{}; $u.Fin = $false
    $u.Body = New-Object System.Collections.Generic.List[object]; $u.Alerts = New-Object System.Collections.Generic.List[string]
    $Script:UiCls = ${function:Clear-Host}
    Start-Ui
    if (-not $u.Live) { return }
    $u.Progress = $global:ProgressPreference; $global:ProgressPreference = 'SilentlyContinue'   # la barra azul de PowerShell taparia la interfaz
    ${function:script:Write-Host} = $Script:UiWriteHost
    ${function:script:Read-Host} = $Script:UiReadHost
    ${function:script:Clear-Host} = { }
    ${function:script:Start-Transcript} = { throw 'Con la interfaz el transcript seria la pantalla repintada; el log va completo' }
}
function Stop-Ui {
    # Para el logo y devuelve la consola; lo ya pintado se queda
    if (-not $Script:Ui.Live) { return }
    Stop-Logo; $Script:Ui.Live = $false; $global:ProgressPreference = $Script:Ui.Progress
    Microsoft.PowerShell.Utility\Write-Host "$($Script:UiEsc)[?25h" -NoNewline
}
function Close-Ui {
    # Va en el finally del script: cubre fin normal, return, exit, error y Ctrl+C
    Stop-Ui; $Script:Ui.Fin = $false
    foreach ($f in 'Write-Host', 'Read-Host', 'Clear-Host', 'Start-Transcript') { if (Test-Path "function:script:$f") { Remove-Item "function:script:$f" -Force -WhatIf:$false -Confirm:$false } }
}
function Enter-UiStep([string]$Name) {
    # Pasa de paso; el anterior se pliega con su recuento. Sin interfaz no hace nada
    $u = $Script:Ui; if (-not $u.Live) { return }
    if ($u.At -ge 0) {
        $s = $u.Steps[$u.At]; if ($s -eq $Name) { return }
        if (-not $u.Sum[$s]) {
            $n = @(); if ($u.Errs) { $n += "$($u.Errs) error$(if ($u.Errs -gt 1) { 'es' })" }; if ($u.Warns) { $n += "$($u.Warns) aviso$(if ($u.Warns -gt 1) { 's' })" }
            Set-UiSummary $s $(if ($n) { "hecho, $($n -join ' y ')" } else { 'hecho' })
        }
    }
    $to = [Array]::IndexOf($u.Steps, $Name)
    for ($i = $u.At + 1; $i -lt $to; $i++) { if (-not $u.Sum[$u.Steps[$i]]) { Set-UiSummary $u.Steps[$i] 'omitido' } }
    $u.Prev = @(); $u.Fresh = $true; $u.Last = ''; $u.Buf = ''
    Set-UiStep $Name
}
function Enter-UiEnd([string]$Name = 'resumen') {
    # Ultimo paso: se cierra la interfaz y el resumen sale debajo, en texto entero y sin horas
    if (-not $Script:Ui.Live) { return }
    Enter-UiStep $Name; Stop-Ui; $Script:Ui.Fin = $true; $Script:Ui.Fresh = $true
}
function ConvertFrom-UiLine([string]$Text, [string]$Color) {
    # Quita hora, nivel y marcos del texto de siempre. Devuelve nivel, texto y si era un titulo
    $t = $Text.TrimEnd(); $lv = ''
    $t = $t -replace '^\s*\[?\d{4}-\d\d-\d\d \d\d:\d\d:\d\d(\.\d+)?\]?\s*', '' -replace '^\s*\[?\d\d:\d\d:\d\d\]?\s*', ''
    if ($t -match '^\[(INFO|OK|WARN|ERROR|ERR|STEP|DRY|DRYRUN|HEAD|SKIP|SUCCESS)\s*\]\s?(.*)$') { $lv = $Matches[1]; $t = $Matches[2]; $t = $t -creplace '^\[(?!SIMULACION)[A-Z0-9_]+\s*\]\s', '' }
    $title = $lv -eq 'STEP' -or $t -match '^\s*(-{2,}|={3,})\s.*\s(-{2,}|={3,})\s*$'
    $t = $t -replace '^\s*(-{2,}|={3,}|#+)(\s+|$)', '' -replace '\s+(-{2,}|={3,})\s*$', '' -replace '^\s*\|\s*(.*?)\s*\|\s*$', '$1'
    if ($t -match '^\s*[-=#+|\s]*$') { $t = '' }
    if ($title) { $t = $t -replace '^\s*(FASE \d+\w* - |\d+[a-z]?\. |[A-Z]\. )', '' }
    $k = switch ($lv) {
        { $_ -in 'OK', 'SUCCESS' } { 'OK' } 'WARN' { 'WARN' } { $_ -in 'ERROR', 'ERR' } { 'ERROR' } 'SKIP' { 'NONE' } { $_ -in 'INFO', 'STEP', 'DRY', 'DRYRUN', 'HEAD' } { 'INFO' }
        default { switch ($Color) { 'Green' { 'OK' } 'Yellow' { 'NOTE' } 'Red' { 'BAD' } 'DarkGray' { 'NONE' } default { 'INFO' } } }
    }
    return @{ Level = $k; Text = $t; Title = $title }
}
function Add-UiMsg([string]$Level, [string]$Text) {
    $t = $Text.Trim(); if (-not $t) { return }
    $mark, $c, $tc = switch ($Level) {
        'OK'    { 'f', "$($Script:Sq) ", 'f' }
        'WARN'  { $Script:Ui.Warns++; 'y', '! ', 'f' }
        'ERROR' { $Script:Ui.Errs++; 'h', 'x ', 'h' }
        'BAD'   { 'h', 'x ', 'h' }      # rojo sin etiqueta: un hallazgo, no un error del script
        'NOTE'  { 'y', "$($Script:Sqo) ", 'f' }
        'NONE'  { 'd', "$($Script:Sqo) ", 'm' }
        default { 'm', '  ', 'm' }
    }
    $u = $Script:Ui; $w = (Get-UiWidth) - 8; $first = $true
    if ($t.Length -gt $w -and $t.Contains('\') -and $Level -notin 'WARN', 'ERROR') { $k = [int]($w * 0.45); $t = $t.Substring(0, $w - $k - 3) + '...' + $t.Substring($t.Length - $k) }   # ruta larga: se corta por el medio
    $rows = @(Split-UiText $t $w)
    foreach ($r in $rows) { $u.Body.Add(@($mark, $(if ($first) { $c } else { '  ' }), $tc, $r)); $first = $false }
    Update-Ui
}
$Script:UiWriteHost = {
    param([Parameter(Position = 0, ValueFromPipeline = $true, ValueFromRemainingArguments = $true)][object]$Object, [switch]$NoNewline, [object]$Separator = ' ', [string]$ForegroundColor, [string]$BackgroundColor)
    process {
        $u = $Script:Ui; $t = @($Object | ForEach-Object { "$_" }) -join $Separator
        try {
        if ($u.Live -and $t.StartsWith("`r")) {
            # Lineas que el script reescribe: progreso con barra, o texto al pie
            $t = ($t.Trim() -replace '^\[[|/\\-]\]\s*', '').Trim()
            if ($t -match '^\[([>-]+)\]\s*(\d+)%\s*(.*)$') {
                $r = $Matches[3].Trim(); $f = [double]$Matches[2] / 100; $w = [Math]::Max(10, (Get-UiWidth) - 16 - $r.Length)
                Set-UiDyn @(, ((Get-UiBar $f $w) + @('f', ("  {0,3}%  " -f [int]($f * 100)), 'm', $r)))
            } else { if ($u.Dyn.Count) { Set-UiDyn }; $u.Foot = Get-UiCut $t 6; Update-Ui }
            return
        }
        if ($NoNewline) { $u.Buf += $t; return }
        $t = $u.Buf + $t; $u.Buf = ''
        $m = ConvertFrom-UiLine $t $ForegroundColor
        if (-not $u.Live) {
            $a = @{}; if ($ForegroundColor) { $a.ForegroundColor = $ForegroundColor }
            if ($u.Fresh) { if (-not $m.Text) { return }; $u.Fresh = $false; if ($m.Title) { return } }      # el titulo repite el nombre del paso
            Microsoft.PowerShell.Utility\Write-Host $(if ($m.Text) { "  $($m.Text.TrimStart())" } else { '' }) @a; return
        }
        if (-not $m.Text) { return }
        $old = $u.Fresh; $u.Fresh = $false
        if ($m.Title -and $old) { return }      # repite el nombre del paso
        if ($u.Last -ceq $m.Text.Trim()) { return }; $u.Last = $m.Text.Trim()      # el script lo dice dos veces (log y pantalla)
        if ($m.Text -match '^\s*Presiona Enter para cerrar') { return }     # ya lo dice la pregunta
        Add-UiMsg $m.Level $m.Text
        } catch { if ($u.Live) { Disable-Ui }; Microsoft.PowerShell.Utility\Write-Host "  $t" }
    }
}
$Script:UiReadHost = {
    param([Parameter(Position = 0)][object]$Prompt, [switch]$AsSecureString)
    if (-not $Script:Ui.Live) { if ($Prompt) { return (Microsoft.PowerShell.Utility\Read-Host "  $("$Prompt".Trim())") }; return (Microsoft.PowerShell.Utility\Read-Host) }
    $u = $Script:Ui; $q = "$Prompt".Trim(); if (-not $q) { $q = 'Enter para cerrar' }
    $u.Foot = ''; $u.Dyn = @(, @('f', '')) + @(Split-UiText $q ((Get-UiWidth) - 6) | ForEach-Object { , @('m', $_) }) + , @('a', "$($Script:UiPrompt) ")
    $u.Prompt = $true; Update-Ui
    try { return "$(Microsoft.PowerShell.Utility\Read-Host)".Trim() }
    finally { $u.Prompt = $false; $u.Dyn = @(); $u.Prev = @(); if ($u.Shown -lt 0) { Clear-Ui }; Update-Ui }
}
#endregion Interfaz de consola

if ($Modo -ne 'Diagnostico') { Open-Ui 'Instalar ESET' @('revisar', 'instalar', 'verificar', 'resultado') }
try {
Enter-UiStep 'revisar'
Write-Host ""
Write-Host "  +====================================================+" -ForegroundColor Magenta
Write-Host "  |        ESET ENDPOINT - DEPLOY & DIAGNOSTIC        |" -ForegroundColor Magenta
Write-Host "  |            Modo: $Modo" -ForegroundColor Magenta -NoNewline
Write-Host (' ' * (30 - $Modo.Length)) -NoNewline
Write-Host "|" -ForegroundColor Magenta
Write-Host "  +====================================================+" -ForegroundColor Magenta
Write-Host ""
Write-Log "ESET Deploy iniciado - Modo: $Modo"
Write-Log "Log: $LogFile"

# -- Pre-check --
$preCheck = Get-ESETStatus -Label "PRE-INSTALACION"

if ($Modo -eq 'Diagnostico') {
    Write-Log "  Modo diagnostico - fin"
    Write-Host ""
    Write-Host "  Log: $LogFile" -ForegroundColor DarkGray
    Write-Host "  Presiona Enter para cerrar..." -ForegroundColor Cyan
    Read-Host
    exit 0
}

# -- Verificar si ya esta instalado --
if ($preCheck.EndpointInstalled -and $preCheck.ServiceRunning) {
    Write-Host ""
    Write-Host "  ESET Endpoint ya esta instalado y activo. No se requiere accion." -ForegroundColor Green
    Write-Log "  ESET Endpoint ya instalado y activo - saltando"
    Write-Host ""
    Write-Host "  Log: $LogFile" -ForegroundColor DarkGray
    Write-Host "  Presiona Enter para cerrar..." -ForegroundColor Cyan
    Read-Host
    exit 0
}

# -- Localizar instalador --
Enter-UiStep 'instalar'
$esetExe = "$Source\epi_win_live_installer.exe"
if (-not (Test-Path $esetExe)) {
    Write-Log "  Archivo no encontrado: $esetExe" 'ERROR'
    Write-Host "  Presiona Enter para cerrar..." -ForegroundColor Cyan
    Read-Host
    exit 1
}

# -- Instalar --
Write-Host ""
Write-Host "  -- INSTALACION --" -ForegroundColor Magenta

switch ($Modo) {
    'Silent' {
        Write-Log "  Intentando instalacion silenciosa: --silent --accepteula"
        Write-Host "  Lanzando: --silent --accepteula (timeout 600s)" -ForegroundColor DarkGray

        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName               = $esetExe
        $psi.Arguments              = '--silent --accepteula'
        $psi.UseShellExecute        = $false
        $psi.CreateNoWindow         = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError  = $true

        $proc = New-Object System.Diagnostics.Process
        $proc.StartInfo = $psi

        try { [void]$proc.Start() } catch {
            Write-Log "  Error al lanzar: $_" 'ERROR'
            Write-Host "  Presiona Enter para cerrar..." -ForegroundColor Cyan
            Read-Host
            exit 1
        }

        Write-Log "  PID: $($proc.Id)"
        $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
        $stderrTask = $proc.StandardError.ReadToEndAsync()

        # Esperar con spinner
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $spinChars = @('/', '-', '\', '|')
        $spinIdx = 0

        while (-not $proc.HasExited -and $sw.Elapsed.TotalSeconds -lt 600) {
            $spin = $spinChars[$spinIdx % 4]
            $spinIdx++
            $elapsed = [int]$sw.Elapsed.TotalSeconds
            Write-Host "`r  [$spin] Instalando... ${elapsed}s" -ForegroundColor DarkGray -NoNewline
            Start-Sleep -Seconds 2
        }
        Write-Host "`r  " + (' ' * 50)

        if (-not $proc.HasExited) {
            Write-Log "  TIMEOUT 600s" 'WARN'
            try { $proc.Kill() } catch {}
        }
        $proc.WaitForExit()
        $code = $proc.ExitCode
        Write-Log "  Exit code: $code"

        try {
            $stderr = $stderrTask.Result
            if ($stderr -and $stderr.Trim()) {
                Write-Log "  STDERR: $($stderr.Trim().Substring(0, [Math]::Min(500, $stderr.Trim().Length)))" 'WARN'
            }
            $stdout = $stdoutTask.Result
            if ($stdout -and $stdout.Trim()) {
                Write-Log "  STDOUT: $($stdout.Trim().Substring(0, [Math]::Min(500, $stdout.Trim().Length)))"
            }
        } catch {}

        $proc.Dispose()
    }

    'Instalar' {
        Write-Host ""
        Write-Host "  +====================================================+" -ForegroundColor Yellow
        Write-Host "  |  MODO RECORDING (Instalacion Manual)              |" -ForegroundColor Yellow
        Write-Host "  |                                                    |" -ForegroundColor Yellow
        Write-Host "  |  Se abrira el instalador de ESET.                 |" -ForegroundColor Yellow
        Write-Host "  |  Completa la instalacion manualmente siguiendo    |" -ForegroundColor Yellow
        Write-Host "  |  el wizard.                                       |" -ForegroundColor Yellow
        Write-Host "  |                                                    |" -ForegroundColor Yellow
        Write-Host "  |  El script esperara a que termines y verificara   |" -ForegroundColor Yellow
        Write-Host "  |  que ESET Endpoint quede instalado correctamente. |" -ForegroundColor Yellow
        Write-Host "  +====================================================+" -ForegroundColor Yellow
        Write-Host ""

        Write-Log "  Modo Recording: instalacion manual"

        $proc = Start-Process -FilePath $esetExe -PassThru
        Write-Log "  Installer lanzado PID=$($proc.Id)"

        # Esperar a que el proceso termine (el usuario interactua)
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $spinChars = @('/', '-', '\', '|')
        $spinIdx = 0

        while (-not $proc.HasExited) {
            $spin = $spinChars[$spinIdx % 4]
            $spinIdx++
            $elapsed = [int]$sw.Elapsed.TotalSeconds
            $min = [int]($elapsed / 60)
            $sec = $elapsed % 60
            Write-Host "`r  [$spin] Esperando instalacion manual... ${min}m ${sec}s" -ForegroundColor Yellow -NoNewline
            Start-Sleep -Seconds 1
        }
        Write-Host "`r  Instalador cerrado. (code=$($proc.ExitCode))                    "
        Write-Log "  Instalador cerrado (code=$($proc.ExitCode), ${elapsed}s)"

        # Esperar a procesos hijos de ESET
        Write-Host "  Esperando servicios ESET..." -ForegroundColor DarkGray
        Start-Sleep -Seconds 10

        # ESET a veces lanza procesos en background despues del installer
        $swPost = [Diagnostics.Stopwatch]::StartNew()
        while ($swPost.Elapsed.TotalSeconds -lt 60) {
            $esetProcs = Get-Process | Where-Object { $_.Name -match 'epi_win|eset.*install' }
            if (-not $esetProcs) { break }
            Start-Sleep -Seconds 3
        }
    }
}

# -- Post-check --
Enter-UiStep 'verificar'
Write-Host ""
Write-Host "  Esperando 15s para que el registro se actualice..." -ForegroundColor DarkGray
Start-Sleep -Seconds 15

$postCheck = Get-ESETStatus -Label "POST-INSTALACION"

# -- Resultado final --
Enter-UiStep 'resultado'
Write-Host ""
Write-Host "  +====================================================+" -ForegroundColor Cyan
Write-Host "  |  RESULTADO FINAL                                  |" -ForegroundColor Cyan
Write-Host "  +====================================================+" -ForegroundColor Cyan

if ($postCheck.EndpointInstalled) {
    $ver = ($postCheck.EndpointEntries | Select-Object -First 1).DisplayVersion
    Write-Host "  ESET Endpoint Security $ver -> INSTALADO" -ForegroundColor Green
    Write-Log "  RESULTADO FINAL: ESET Endpoint INSTALADO (v$ver)" 'OK'

    if ($postCheck.ServiceRunning) {
        Write-Host "  Servicio ekrn -> ACTIVO" -ForegroundColor Green
    } else {
        Write-Host "  Servicio ekrn -> PENDIENTE (puede requerir reinicio)" -ForegroundColor Yellow
    }
} elseif (-not $preCheck.EndpointInstalled -and $postCheck.AnyEset) {
    Write-Host "  Hay productos ESET pero Endpoint NO detectado aun" -ForegroundColor Yellow
    Write-Host "  Puede requerir reinicio o esperar a que termine la configuracion" -ForegroundColor Yellow
    Write-Log "  RESULTADO FINAL: ESET presente pero Endpoint no confirmado" 'WARN'
} else {
    Write-Host "  ESET Endpoint NO INSTALADO" -ForegroundColor Red
    Write-Log "  RESULTADO FINAL: ESET Endpoint NO INSTALADO" 'ERROR'
}

Write-Host ""
Write-Host "  Log: $LogFile" -ForegroundColor DarkGray
Write-Host "  Presiona Enter para cerrar..." -ForegroundColor Cyan
Read-Host
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
