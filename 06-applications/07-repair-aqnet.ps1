<#
.SYNOPSIS
    [ES] Cierra AqNet.exe, borra %LOCALAPPDATA%\Aquilum System, relanza desde Program Files (x86), aplica el paquete oficial con Aquilum.Upd.exe y vigila hasta el login.
    [EN] Stops AqNet.exe, wipes %LOCALAPPDATA%\Aquilum System, relaunches from Program Files (x86), applies the official package with Aquilum.Upd.exe and watches until login.

.DESCRIPTION
    [ES]
    Para el caso tipico de "AqNet no abre", "se queda actualizando" o "se cuelga al
    arrancar". Como funciona AqNet (comprobado en los binarios 4.7.2.441):

      - El MSI instala en "Program Files (x86)\Aquilum System\AqNet". Al arrancar, ese
        AqNet.exe se copia entero (app.cfg incluido) a
        %LOCALAPPDATA%\Aquilum System\AqNet si alli falta AqNet.exe o es de una version
        anterior, relanza la copia local sin argumentos y se cierra.
      - La copia local lee https://update.aquilum.com/.../latest.txt. Si hay version nueva,
        muestra "AqNet: Actualizacion disponible" (botones "Actualizar ahora" / "Mas tarde"),
        baja package.zip a Updates\<version>, lo extrae en package_extract y lanza
        Aquilum.Upd.exe, que espera hasta 30 s a que AqNet se cierre, hace copia en
        Backup\<version>, copia la nueva, deja update.ok o update.fail, escribe
        Aquilum.Updater_<fecha>.log y relanza AqNet.
      - El parametro -u de AqNet no sirve aqui: el bootstrap relanza sin argumentos. La via
        oficial es pulsar "Actualizar ahora". Si es un boton estandar (4.7.2.399) el script lo
        pulsa por UI Automation, sin mover el foco ni el raton. Si no se puede pulsar (en
        4.7.2.441 es un control dibujado a mano), hace lo mismo que ese boton: baja
        package.zip y package.sha256 del servidor que AqNet escribe en trace.log, comprueba el
        SHA-256, extrae en Updates\<version>\package_extract y lanza el Aquilum.Upd.exe oficial
        del paquete. Al terminar, AqNet muestra el aviso "AqNet: Actualizacion" (completada o
        con error), que bloquea el arranque: el script registra su texto y lo cierra.
      - Desde la consola de SYSTEM de la herramienta remota (sesion 0) las ventanas del
        usuario no se ven: el script lanza en su sesion un agente oculto que las lee y pulsa,
        y le pasa el estado por un fichero JSON.

    Pasos: detecta el usuario con sesion (aunque el script corra con otra cuenta de
    administrador), cierra AqNet y el actualizador de ese usuario, guarda app.cfg y los
    logs, borra %LOCALAPPDATA%\Aquilum System, informa del Control inteligente de
    aplicaciones (Smart App Control; no existe en Windows 10 y nunca se modifica), localiza
    AqNet.exe y lo lanza en la sesion del usuario. Despues vigila cada pocos segundos:
    acepta la actualizacion, mide el avance (trace.log, Updates, log del actualizador,
    barra de progreso) y si en -StallMinutes no avanza nada, o la ventana no responde, o
    sale el dialogo de error "Centro de soporte", cierra y relanza. Si aparece la ventana
    "AqNet: Base de datos" repone el app.cfg guardado y relanza. Termina cuando ve la
    ventana principal o el login de AqNet estable, o al agotar -MaxAttempts / -TimeoutMinutes.

    [EN]
    For "AqNet won't open", "stuck updating" or "hangs at startup". The MSI installs to
    Program Files (x86); on start AqNet copies itself (app.cfg included) to
    %LOCALAPPDATA%\Aquilum System\AqNet and relaunches from there. Updates are offered by
    the "AqNet: Actualizacion disponible" window and applied by Aquilum.Upd.exe. AqNet's -u
    switch is lost in the relaunch, so the script presses "Actualizar ahora" through UI
    Automation; when that control is not a standard button (4.7.2.441) it does what the
    button does: downloads the official package, checks its SHA-256 and runs the packaged
    Aquilum.Upd.exe. It closes the blocking "AqNet: Actualizacion" result notice, and from a
    SYSTEM console it reads the user's windows through a hidden agent in the user's session.
    It detects the signed-in user even when run under another admin account,
    closes AqNet, backs up app.cfg and logs, wipes the local folder, reports Smart App
    Control (absent on Windows 10, never changed), launches AqNet in the user's session and
    monitors it: no progress for -StallMinutes, a hung window or the "Centro de soporte"
    error dialog trigger a controlled relaunch; the "AqNet: Base de datos" window restores
    the saved app.cfg. Ends when the main or login window is up and stable, or when
    -MaxAttempts / -TimeoutMinutes run out.

.PARAMETER DryRun
    Simula: diagnostico y plan, sin cerrar, borrar ni lanzar nada.

.PARAMETER UserName
    Usuario afectado (DOMINIO\usuario o usuario). Si se omite, se detecta el de la sesion activa.

.PARAMETER KeepFolder
    No borra %LOCALAPPDATA%\Aquilum System: solo cierra, relanza y vigila.

.PARAMETER RestoreConfig
    Tras borrar, repone siempre el app.cfg anterior en vez de esperar a que AqNet lo pida.

.PARAMETER NoLaunch
    Limpia y diagnostica pero no lanza AqNet ni vigila.

.PARAMETER StallMinutes
    Minutos sin ningun avance antes de cerrar y relanzar. Por defecto 6.

.PARAMETER MaxAttempts
    Lanzamientos como maximo, contando el primero. Por defecto 3.

.PARAMETER TimeoutMinutes
    Tiempo total maximo de vigilancia. Por defecto 40.

.PARAMETER PollSeconds
    Intervalo de vigilancia. Por defecto 5.

.PARAMETER UpdateBaseUrl
    Carpeta del servidor de actualizaciones de AqNet (la que contiene latest.txt). Solo hace falta
    si AqNet nunca ha arrancado en ese perfil: si no, se saca de su trace.log.

.PARAMETER LogPath
    Carpeta de log y copias. Por defecto %TEMP%\AqNetFix_<fecha>.

.EXAMPLE
    .\07-repair-aqnet.ps1 -DryRun
    Diagnostico y plan sin tocar nada.

.EXAMPLE
    .\07-repair-aqnet.ps1
    Reparacion completa en la sesion del propio usuario.

.EXAMPLE
    .\07-repair-aqnet.ps1 -UserName DOMINIO\usuario
    Desde una consola de administrador con otra cuenta, contra el usuario indicado.

.EXAMPLE
    .\07-repair-aqnet.ps1 -KeepFolder -StallMinutes 10
    Sin borrar la copia local, con mas paciencia para una actualizacion lenta.

.NOTES
    Contexto: admin
    PowerShell 5.1 y 7, Windows 10 y 11. Sin modulos externos.
    Solo elevado: PowerShell como administrador o la consola SYSTEM de la herramienta remota.
    Sin admin se para al empezar. AqNet se lanza siempre en la sesion del usuario y sin
    elevar, con una tarea programada de un solo uso que se borra al momento.
    Codigos de salida: 0 AqNet operativo, 1 no arranco tras los reintentos, 2 falta algo
    (AqNet no instalado, sin usuario, sin permisos), 3 necesita al usuario (conexion a BD).
#>
[CmdletBinding()]
param(
    [switch]$DryRun,
    [string]$UserName,
    [switch]$KeepFolder,
    [switch]$RestoreConfig,
    [switch]$NoLaunch,
    [ValidateRange(1, 60)][int]$StallMinutes = 6,
    [ValidateRange(1, 10)][int]$MaxAttempts = 3,
    [ValidateRange(5, 240)][int]$TimeoutMinutes = 40,
    [ValidateRange(2, 60)][int]$PollSeconds = 5,
    [string]$UpdateBaseUrl,
    [string]$LogPath
)

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'
$script:DryRun   = [bool]$DryRun
$script:Stats    = @{ Warnings = 0; Errors = 0 }
$script:Findings = New-Object System.Collections.ArrayList

# Nombres comprobados en los binarios de AqNet 4.7.2.441 (Aquilum.dll, Aquilum.Upd.exe, AqNet.exe).
$script:AppProc      = 'AqNet'
$script:UpdProc      = 'Aquilum.Upd'
$script:LocalRel     = 'AppData\Local\Aquilum System'
$script:AppRel       = 'AppData\Local\Aquilum System\AqNet'
$script:MsiProductId = '{9BA61AB5-8F8C-4B6A-86B3-8E113D914626}'
$script:BackupFiles  = @('app.cfg', 'trace.log', 'update.fail', 'update.ok', 'Version.txt')
$script:UpdateButtons = @('Actualizar ahora', 'Cerrar y actualizar ahora')
$script:RxUpdate   = 'Actualizaci.n (disponible|obligatoria)'
$script:RxResult   = '^AqNet: Actualizaci.n$'
$script:RxChecking = ': Comprobando actualizaciones'
$script:RxCritical = ': Actualizaci.n cr.tica'
$script:RxDbConfig = '^AqNet: Base de datos'
$script:RxLogin    = '^AqNet: (Autentificaci.n de usuario|Cambio de usuario)'
$script:RxMain     = '^AqNet - '
$script:RxSupport  = '^Centro de soporte'
$script:StableSeconds = 15
$script:HungSeconds   = 90
$script:GoneSeconds   = 60

try { $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss') } catch { $stamp = 'run' }
if ($LogPath) { $LogPath = $LogPath.Trim() }
if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $base = $env:TEMP
    if ([string]::IsNullOrWhiteSpace($base)) { $base = 'C:\Windows\Temp' }
    $script:WorkDir = Join-Path $base ('AqNetFix_' + $stamp)
} else { $script:WorkDir = $LogPath }
try {
    if (-not (Test-Path -LiteralPath $script:WorkDir)) {
        New-Item -ItemType Directory -Path $script:WorkDir -Force -ErrorAction Stop | Out-Null
    }
} catch { $script:WorkDir = 'C:\Windows\Temp' }
$script:LogFile = Join-Path $script:WorkDir 'Repair-AqNet.log'

# ---------------------------------------------------------------- utilidades

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','OK','WARN','ERROR','STEP','DRYRUN','HEAD')][string]$Level = 'INFO'
    )
    $ts = ''
    try { $ts = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') } catch { $ts = '----' }
    $line = "[$ts] [$Level] $Message"
    switch ($Level) {
        'OK'     { $color = 'Green' }
        'WARN'   { $color = 'Yellow' }
        'ERROR'  { $color = 'Red' }
        'STEP'   { $color = 'Cyan' }
        'DRYRUN' { $color = 'Magenta' }
        'HEAD'   { $color = 'White' }
        default  { $color = 'Gray' }
    }
    if ($Level -eq 'WARN')  { $script:Stats.Warnings++ }
    if ($Level -eq 'ERROR') { $script:Stats.Errors++ }
    try { Write-Host $line -ForegroundColor $color } catch { try { Write-Host $line } catch {} }
    try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue } catch {}
}

function Write-Section {
    param([string]$Title)
    Write-Log ('-' * 70) 'HEAD'
    Write-Log $Title 'STEP'
    Write-Log ('-' * 70) 'HEAD'
}

function Add-Finding { param([string]$Text) try { [void]$script:Findings.Add($Text) } catch {} }

function Test-PathSafe {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    try { return (Test-Path -LiteralPath $Path) } catch { return $false }
}

function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

# ------------------------------------------------------------- usuario objetivo

function Get-ProcessOwnerName {
    param($CimProcess)
    try {
        $o = Invoke-CimMethod -InputObject $CimProcess -MethodName GetOwner -ErrorAction Stop
        if ($o.ReturnValue -eq 0 -and $o.User) {
            if ($o.Domain) { return "$($o.Domain)\$($o.User)" }
            return $o.User
        }
    } catch {}
    return $null
}

function Resolve-TargetUser {
    param([string]$Requested)
    $me       = [Security.Principal.WindowsIdentity]::GetCurrent()
    $mySid    = $me.User.Value
    $mySess   = (Get-Process -Id $PID).SessionId
    $account  = $null
    $session  = $null

    if (-not [string]::IsNullOrWhiteSpace($Requested)) {
        $account = $Requested
    } else {
        # 1) explorer.exe de la misma sesion de escritorio que este script; 2) usuario de consola.
        $explorers = @()
        try { $explorers = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction Stop) } catch {}
        $same = @($explorers | Where-Object { $_.SessionId -eq $mySess })
        foreach ($cand in @($same + $explorers)) {
            $n = Get-ProcessOwnerName $cand
            if ($n) { $account = $n; $session = [int]$cand.SessionId; break }
        }
        if (-not $account) {
            try { $account = (Get-CimInstance Win32_ComputerSystem -ErrorAction Stop).UserName } catch {}
        }
    }
    if ([string]::IsNullOrWhiteSpace($account)) { return $null }

    $sid = $null
    try { $sid = (New-Object Security.Principal.NTAccount($account)).Translate([Security.Principal.SecurityIdentifier]).Value } catch {}
    if (-not $sid -and $account -notmatch '\\') {
        try { $sid = (New-Object Security.Principal.NTAccount($env:USERDOMAIN, $account)).Translate([Security.Principal.SecurityIdentifier]).Value } catch {}
    }
    $profilePath = $null
    if ($sid) {
        try { $profilePath = (Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" -ErrorAction Stop).ProfileImagePath } catch {}
    }
    $isMe = ($sid -and $sid -eq $mySid)
    if ($isMe) { $profilePath = $env:USERPROFILE }
    if ($null -eq $session) {
        try {
            $ex = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction Stop)
            foreach ($e in $ex) { if ((Get-ProcessOwnerName $e) -eq $account) { $session = [int]$e.SessionId; break } }
        } catch {}
    }
    $localApp = $null
    if ($isMe -and $env:LOCALAPPDATA) { $localApp = Join-Path $env:LOCALAPPDATA 'Aquilum System' }
    elseif ($profilePath)            { $localApp = Join-Path $profilePath $script:LocalRel }

    [pscustomobject]@{
        Account     = $account
        Sid         = $sid
        ProfilePath = $profilePath
        Session     = $session
        IsMe        = [bool]$isMe
        RootDir     = $localApp
        AppDir      = $(if ($localApp) { Join-Path $localApp 'AqNet' } else { $null })
    }
}

# ------------------------------------------------------------------ procesos

function Get-TargetProcesses {
    param([string]$Name)
    $list = @()
    try { $list = @(Get-Process -Name $Name -ErrorAction SilentlyContinue) } catch {}
    if ($null -ne $script:User.Session) { return @($list | Where-Object { $_.SessionId -eq $script:User.Session }) }
    # Sin sesion conocida (p. ej. terminal server): solo los que corren desde la copia local de ese perfil.
    $root = $script:User.RootDir
    return @($list | Where-Object { $p = $null; try { $p = $_.Path } catch {}; $p -and $root -and $p.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) })
}

function Stop-AqNet {
    param([string]$Reason)
    foreach ($name in @($script:AppProc, $script:UpdProc)) {
        foreach ($p in (Get-TargetProcesses $name)) {
            if ($script:DryRun) { Write-Log "[SIMULACION] Se cerraria $name (PID $($p.Id))" 'DRYRUN'; continue }
            $closed = $false
            if ($name -eq $script:AppProc) {
                try {
                    if ($p.MainWindowHandle -ne [IntPtr]::Zero -and $p.Responding) {
                        [void]$p.CloseMainWindow()
                        $closed = $p.WaitForExit(8000)
                    }
                } catch {}
            }
            if (-not $closed) {
                try { Stop-Process -Id $p.Id -Force -ErrorAction Stop; $closed = $true } catch {
                    Write-Log "No se pudo cerrar $name (PID $($p.Id)): $($_.Exception.Message)" 'WARN'
                }
            }
            if ($closed) { Write-Log "Cerrado $name (PID $($p.Id)) - $Reason" 'OK' }
        }
    }
    if (-not $script:DryRun) {
        $deadline = (Get-Date).AddSeconds(15)
        while ((Get-Date) -lt $deadline -and @(Get-TargetProcesses $script:AppProc).Count -gt 0) { Start-Sleep -Milliseconds 500 }
    }
}

# ------------------------------------------------------------- copia local

function Backup-LocalState {
    if (-not (Test-PathSafe $script:User.AppDir)) { return }
    $dest = Join-Path $script:WorkDir 'backup'
    if ($script:DryRun) { Write-Log "[SIMULACION] Se guardarian app.cfg y logs en $dest" 'DRYRUN'; return }
    try { New-Item -ItemType Directory -Path $dest -Force -ErrorAction Stop | Out-Null } catch { Write-Log "Sin carpeta de copia: $($_.Exception.Message)" 'WARN'; return }
    $names = @($script:BackupFiles)
    try { $names += @(Get-ChildItem -LiteralPath $script:User.AppDir -Filter 'Aquilum.Updater_*.log' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 3 | ForEach-Object { $_.Name }) } catch {}
    foreach ($n in $names) {
        $src = Join-Path $script:User.AppDir $n
        if (-not (Test-PathSafe $src)) { continue }
        try { Copy-Item -LiteralPath $src -Destination (Join-Path $dest $n) -Force -ErrorAction Stop } catch { Write-Log "No se pudo copiar $n : $($_.Exception.Message)" 'WARN' }
    }
    $script:SavedCfg = Join-Path $dest 'app.cfg'
    if (Test-PathSafe $script:SavedCfg) { Write-Log "app.cfg y logs guardados en $dest" 'OK' } else { $script:SavedCfg = $null }
}

function Remove-LocalCopy {
    $root = $script:User.RootDir
    if (-not (Test-PathSafe $root)) { Write-Log "No existe $root (nada que borrar)." 'INFO'; return $true }
    $mb = 0
    try { $mb = [math]::Round(((Get-ChildItem -LiteralPath $root -Recurse -Force -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum) / 1MB, 1) } catch {}
    if ($script:DryRun) { Write-Log "[SIMULACION] Se borraria $root ($mb MB)" 'DRYRUN'; return $true }
    for ($i = 1; $i -le 3; $i++) {
        try { Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction Stop } catch {}
        if (-not (Test-PathSafe $root)) { Write-Log "Borrado $root ($mb MB)" 'OK'; return $true }
        Stop-AqNet -Reason 'ficheros en uso al borrar'
        Start-Sleep -Seconds 2
    }
    Write-Log "No se pudo borrar por completo $root (ficheros en uso)." 'ERROR'
    return $false
}

function Restore-SavedConfig {
    if (-not $script:SavedCfg -or -not (Test-PathSafe $script:SavedCfg)) { return $false }
    if (-not (Test-PathSafe $script:User.AppDir)) { return $false }
    if ($script:DryRun) { Write-Log '[SIMULACION] Se repondria el app.cfg guardado' 'DRYRUN'; return $true }
    try {
        Copy-Item -LiteralPath $script:SavedCfg -Destination (Join-Path $script:User.AppDir 'app.cfg') -Force -ErrorAction Stop
        Write-Log 'app.cfg anterior repuesto en la copia local.' 'OK'
        return $true
    } catch { Write-Log "No se pudo reponer app.cfg: $($_.Exception.Message)" 'WARN'; return $false }
}

# ------------------------------------------------------- Smart App Control

function Get-SmartAppControlState {
    $build = 0
    try { $build = [int](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop).CurrentBuild } catch {}
    if ($build -gt 0 -and $build -lt 22000) {
        Write-Log "Windows 10 (build $build): Control inteligente de aplicaciones no existe en esta version." 'INFO'
        return
    }
    $val = $null
    try { $val = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -Name VerifiedAndReputablePolicyState -ErrorAction Stop).VerifiedAndReputablePolicyState } catch {}
    switch ("$val") {
        '0' { Write-Log "Control inteligente de aplicaciones: DESACTIVADO (build $build)." 'OK' }
        '1' {
            $script:SacEnforced = $true
            Write-Log "Control inteligente de aplicaciones: ACTIVO (modo bloqueo, build $build)." 'WARN'
            Add-Finding 'Control inteligente de aplicaciones activo: puede bloquear AqNet o sus DLL. No se ha cambiado; revisalo con seguridad si AqNet no arranca.'
        }
        '2' { Write-Log "Control inteligente de aplicaciones: EVALUACION (no bloquea, build $build)." 'INFO' }
        default { Write-Log "Control inteligente de aplicaciones: sin dato en el registro (build $build)." 'INFO' }
    }
    # Bloqueos reales de las ultimas 24 h (3077 = bloqueado por directiva, 3033 = firma no valida).
    try {
        $since = (Get-Date).AddHours(-24)
        $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-CodeIntegrity/Operational'; Id = 3077, 3033; StartTime = $since } -MaxEvents 300 -ErrorAction Stop |
                Where-Object { $_.Message -match 'Aquilum|AqNet' })
        if ($ev.Count -gt 0) {
            Write-Log "CodeIntegrity: $($ev.Count) bloqueo(s) de ficheros de AqNet en 24 h. Ultimo: $($ev[0].TimeCreated)" 'WARN'
            Add-Finding "Windows ha bloqueado ficheros de AqNet ($($ev.Count) eventos 3077/3033 en CodeIntegrity/Operational)."
        }
    } catch {}
}

# --------------------------------------------------------- localizar AqNet

function Find-AqNetExe {
    $cands = New-Object System.Collections.ArrayList
    foreach ($pf in @(${env:ProgramFiles(x86)}, $env:ProgramFiles)) {
        if ($pf) { [void]$cands.Add((Join-Path $pf 'Aquilum System\AqNet\AqNet.exe')) }
    }
    foreach ($k in @('HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
                     'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*')) {
        try {
            Get-ItemProperty $k -ErrorAction SilentlyContinue |
                Where-Object { $_.DisplayName -eq 'AqNet' -or $_.Publisher -eq 'Aquilum System' } |
                ForEach-Object {
                    if ($_.InstallLocation) { [void]$cands.Add((Join-Path $_.InstallLocation 'AqNet.exe')) }
                    if ($_.PSChildName) { $script:InstalledProduct = "$($_.DisplayName) $($_.DisplayVersion) $($_.PSChildName)" }
                }
        } catch {}
    }
    try {
        $sh = New-Object -ComObject WScript.Shell
        $lnkDirs = @((Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs'))
        if ($script:User.ProfilePath) {
            $lnkDirs += (Join-Path $script:User.ProfilePath 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs')
            $lnkDirs += (Join-Path $script:User.ProfilePath 'Desktop')
        }
        foreach ($d in $lnkDirs) {
            if (-not (Test-PathSafe $d)) { continue }
            Get-ChildItem -LiteralPath $d -Filter 'AqNet*.lnk' -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
                $l = $sh.CreateShortcut($_.FullName)
                if ($l.TargetPath -match 'AqNet\.exe$') { [void]$cands.Add($l.TargetPath) }
                if ($l.WorkingDirectory) { [void]$cands.Add((Join-Path $l.WorkingDirectory 'AqNet.exe')) }
            }
        }
    } catch {}
    foreach ($c in $cands) { if (Test-PathSafe $c) { return (Resolve-Path -LiteralPath $c).ProviderPath } }
    $local = $null
    if ($script:User.AppDir) { $local = Join-Path $script:User.AppDir 'AqNet.exe' }
    if (Test-PathSafe $local) { return $local }
    return $null
}

# ------------------------------------------------------------- lanzar AqNet

function Start-UserTask {
    # Tarea de un solo uso, interactiva y sin elevar, en la sesion del usuario (sirve desde SYSTEM
    # o desde otra cuenta de administrador). Se borra en cuanto arranca.
    param([string]$Exe, [string]$Arguments, [string]$WorkDir, [string]$Label)
    $task = 'AqNetFix_' + ([guid]::NewGuid().ToString('N').Substring(0, 8))
    try {
        if ($Arguments) { $action = New-ScheduledTaskAction -Execute $Exe -Argument $Arguments -WorkingDirectory $WorkDir }
        else            { $action = New-ScheduledTaskAction -Execute $Exe -WorkingDirectory $WorkDir }
        $principal = New-ScheduledTaskPrincipal -UserId $script:User.Account -LogonType Interactive -RunLevel Limited
        $settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Seconds 0)
        Register-ScheduledTask -TaskName $task -Action $action -Principal $principal -Settings $settings -Force -ErrorAction Stop | Out-Null
        Start-ScheduledTask -TaskName $task -ErrorAction Stop
        Start-Sleep -Seconds 3
        Write-Log "Lanzado $Label como $($script:User.Account) (tarea $task)" 'OK'
        return $true
    } catch {
        Write-Log "No se pudo lanzar $Label en la sesion del usuario: $($_.Exception.Message)" 'ERROR'
        return $false
    } finally {
        try { Unregister-ScheduledTask -TaskName $task -Confirm:$false -ErrorAction SilentlyContinue } catch {}
    }
}

function Start-AqNetForUser {
    param([string]$Exe)
    $wd = Split-Path $Exe -Parent
    if ($script:DryRun) { Write-Log "[SIMULACION] Se lanzaria $Exe en la sesion de $($script:User.Account)" 'DRYRUN'; return $true }
    $script:LaunchTime = Get-Date
    return (Start-UserTask -Exe $Exe -WorkDir $wd -Label $Exe)
}

# ------------------------------------------------------------- UI Automation
# Un solo bloque de codigo para leer las ventanas de AqNet y pulsar "Actualizar ahora". Se usa aqui
# mismo si el script comparte escritorio con el usuario, o dentro de un agente oculto lanzado en la
# sesion del usuario cuando no (consola de SYSTEM de la herramienta remota, sesion 0).

$script:UiCore = @'
$UiClicked = @{}
$UiOk = $false
try { Add-Type -AssemblyName UIAutomationClient -ErrorAction Stop; Add-Type -AssemblyName UIAutomationTypes -ErrorAction Stop; $UiOk = $true } catch {}

function Get-UiSnapshot {
    param([int[]]$Ids, [string]$RxUpdate, [string[]]$Buttons, [string]$RxResult)
    $res = @{ Ok = $UiOk; Windows = @(); Progress = ''; NotResponding = $false; Events = @() }
    foreach ($id in $Ids) {
        try { $p = Get-Process -Id $id -ErrorAction Stop; if ($p.MainWindowHandle -ne [IntPtr]::Zero -and -not $p.Responding) { $res.NotResponding = $true } } catch {}
    }
    if (-not $UiOk -or $Ids.Count -eq 0) { return $res }
    $A = [System.Windows.Automation.AutomationElement]
    try { $wins = $A::RootElement.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) } catch { return $res }
    foreach ($w in $wins) {
        try {
            $wpid = $w.Current.ProcessId
            if ($Ids -notcontains $wpid) { continue }
            $title = [string]$w.Current.Name
            $res.Windows += @{ Title = $title; Pid = $wpid }
            # Aviso modal de resultado tras actualizar ("AqNet: Actualizacion"): bloquea el arranque
            # hasta cerrarlo. Su "Cerrar" no es un boton estandar, se cierra como ventana.
            if ($RxResult -and $title -match $RxResult) {
                $key = "res|$wpid|$title"
                if (-not $UiClicked.ContainsKey($key)) {
                    $txt = ''
                    try {
                        $names = @($w.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition) |
                                   ForEach-Object { $_.Current.Name } | Where-Object { $_ -and $_ -notmatch '^(Copiar|Cerrar|AqNet)$' } | Select-Object -Unique)
                        $txt = ($names -join ' | ')
                        if ($txt.Length -gt 220) { $txt = $txt.Substring(0, 220) }
                    } catch {}
                    $lvl = 'OK'; if ($txt -notmatch 'correctamente|completada') { $lvl = 'WARN' }
                    try {
                        $w.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close()
                        $res.Events += "$lvl|Aviso '$title' cerrado: $txt"
                    } catch { $res.Events += "WARN|Aviso '$title' sin poder cerrarlo: $txt" }
                    $UiClicked[$key] = 1
                }
                continue
            }
            if ($title -notmatch $RxUpdate) { continue }
            try {
                $pc = New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, [System.Windows.Automation.ControlType]::ProgressBar)
                $pb = $w.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $pc)
                if ($pb) { $res.Progress = [string]$pb.GetCurrentPattern([System.Windows.Automation.RangeValuePattern]::Pattern).Current.Value }
            } catch {}
            $key = "$wpid|$title"
            if ($UiClicked.ContainsKey($key)) { continue }
            $done = $false
            foreach ($label in $Buttons) {
                try {
                    $c = New-Object System.Windows.Automation.AndCondition(
                        (New-Object System.Windows.Automation.PropertyCondition($A::NameProperty, $label)),
                        (New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)))
                    $b = $w.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $c)
                    if ($b -and $b.Current.IsEnabled) {
                        $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
                        $res.Events += "OK|Pulsado '$label' en '$title'"
                        $done = $true
                        break
                    }
                } catch {}
            }
            if ($done) { $UiClicked[$key] = 1 }
            else {
                # El boton tarda en habilitarse: solo se avisa si tras 3 lecturas sigue sin estar.
                $mk = "miss|$key"
                if (-not $UiClicked.ContainsKey($mk)) { $UiClicked[$mk] = 0 }
                $UiClicked[$mk]++
                if ($UiClicked[$mk] -eq 3) { $res.Events += "WARN|Ventana '$title' sin boton de actualizar disponible" }
            }
        } catch {}
    }
    return $res
}
'@
. ([scriptblock]::Create($script:UiCore))
$script:UiaReady = $UiOk
$script:AgentState = $null

function Start-UiAgent {
    # Agente oculto en la sesion del usuario: escribe el estado de las ventanas en un JSON que lee este script.
    $dir = $null
    if ($script:User.ProfilePath) { $dir = Join-Path $script:User.ProfilePath ('AppData\Local\Temp\AqNetFix_' + $stamp) }
    if (-not $dir) { return $false }
    try { New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null } catch { Write-Log "Sin carpeta para el agente: $($_.Exception.Message)" 'WARN'; return $false }
    $state = Join-Path $dir 'ui-state.json'
    $agent = Join-Path $dir 'ui-agent.ps1'
    $minutes = $TimeoutMinutes + 10
    $btns = ($script:UpdateButtons | ForEach-Object { "'" + $_ + "'" }) -join ','
    $body = $script:UiCore + @"

`$State = '$state'
`$Stop = '$state.stop'
`$End = (Get-Date).AddMinutes($minutes)
`$All = New-Object System.Collections.ArrayList
`$Me = (Get-Process -Id `$PID).SessionId
while ((Get-Date) -lt `$End -and -not (Test-Path -LiteralPath `$Stop)) {
    `$ids = @(Get-Process -Name '$($script:AppProc)' -ErrorAction SilentlyContinue | Where-Object { `$_.SessionId -eq `$Me } | ForEach-Object { `$_.Id })
    `$s = Get-UiSnapshot -Ids `$ids -RxUpdate '$($script:RxUpdate)' -Buttons @($btns) -RxResult '$($script:RxResult)'
    foreach (`$e in `$s.Events) { [void]`$All.Add(`$e) }
    `$o = @{ Time = (Get-Date).ToString('o'); Ok = `$s.Ok; Windows = `$s.Windows; Progress = `$s.Progress; NotResponding = `$s.NotResponding; Events = @(`$All) }
    try { (`$o | ConvertTo-Json -Depth 4 -Compress) | Set-Content -LiteralPath (`$State + '.tmp') -Encoding UTF8; Move-Item -LiteralPath (`$State + '.tmp') -Destination `$State -Force } catch {}
    Start-Sleep -Seconds $PollSeconds
}
"@
    try { Set-Content -LiteralPath $agent -Value $body -Encoding UTF8 -ErrorAction Stop } catch { Write-Log "No se pudo escribir el agente: $($_.Exception.Message)" 'WARN'; return $false }
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $ok = Start-UserTask -Exe $ps -Arguments "-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$agent`"" -WorkDir $dir -Label 'agente de ventanas (oculto)'
    if ($ok) { $script:AgentState = $state; $script:AgentSeen = 0 }
    return $ok
}

function Stop-UiAgent {
    if (-not $script:AgentState) { return }
    try { Set-Content -LiteralPath ($script:AgentState + '.stop') -Value 'stop' -ErrorAction SilentlyContinue } catch {}
}

function Get-UiView {
    # Ventanas, progreso y cuelgue: del agente si lo hay, si no de este mismo proceso.
    $ids = @(Get-TargetProcesses $script:AppProc | ForEach-Object { $_.Id })
    $view = @{ Windows = @(); Progress = ''; NotResponding = $false; Events = @(); Source = 'local' }
    if ($script:AgentState) {
        $view.Source = 'agente'
        try {
            $j = Get-Content -LiteralPath $script:AgentState -Raw -ErrorAction Stop | ConvertFrom-Json
            $age = ((Get-Date) - [datetime]$j.Time).TotalSeconds
            if ($age -le ($PollSeconds * 4)) {
                $view.Windows = @($j.Windows | ForEach-Object { [pscustomobject]@{ Title = [string]$_.Title; Pid = [int]$_.Pid } } | Where-Object { $ids -contains $_.Pid })
                $view.Progress = [string]$j.Progress
                $view.NotResponding = [bool]$j.NotResponding
            }
            $ev = @($j.Events)
            if ($ev.Count -gt $script:AgentSeen) { $view.Events = $ev[$script:AgentSeen..($ev.Count - 1)]; $script:AgentSeen = $ev.Count }
        } catch {}
        return $view
    }
    $s = Get-UiSnapshot -Ids $ids -RxUpdate $script:RxUpdate -Buttons $script:UpdateButtons -RxResult $script:RxResult
    $view.Windows = @($s.Windows | ForEach-Object { [pscustomobject]@{ Title = [string]$_.Title; Pid = [int]$_.Pid } })
    $view.Progress = $s.Progress; $view.NotResponding = $s.NotResponding; $view.Events = $s.Events
    if ($view.Windows.Count -eq 0) {
        foreach ($id in $ids) {
            try { $p = Get-Process -Id $id -ErrorAction Stop; if ($p.MainWindowTitle) { $view.Windows += [pscustomobject]@{ Title = $p.MainWindowTitle; Pid = $id } } } catch {}
        }
    }
    return $view
}

# ------------------------------------------------------------- avance / estado

function Get-ProgressFingerprint {
    param([string]$Extra)
    $d = $script:User.AppDir
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add($Extra)
    if (Test-PathSafe $d) {
        foreach ($f in @('trace.log', 'AqNet.exe', 'update.ok', 'update.fail')) {
            try { $i = Get-Item -LiteralPath (Join-Path $d $f) -ErrorAction Stop; [void]$parts.Add("$f=$($i.Length)/$($i.LastWriteTimeUtc.Ticks)") } catch {}
        }
        try {
            $u = @(Get-ChildItem -LiteralPath (Join-Path $d 'Updates') -Recurse -File -Force -ErrorAction SilentlyContinue)
            $s = ($u | Measure-Object Length -Sum).Sum
            [void]$parts.Add("upd=$($u.Count)/$s")
        } catch {}
        try {
            $l = Get-ChildItem -LiteralPath $d -Filter 'Aquilum.Updater_*.log' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($l) { [void]$parts.Add("ulog=$($l.Name)/$($l.Length)") }
        } catch {}
    } else { [void]$parts.Add('sin-carpeta') }
    [void]$parts.Add("upd-proc=$(@(Get-TargetProcesses $script:UpdProc).Count)")
    return ($parts -join '|')
}

function Get-NewTraceLines {
    # Lee solo lo nuevo de trace.log desde la ultima vez (sin cargar el fichero entero).
    $f = Join-Path $script:User.AppDir 'trace.log'
    if (-not (Test-PathSafe $f)) { return @() }
    try {
        $fs = [IO.File]::Open($f, 'Open', 'Read', 'ReadWrite')
        try {
            if ($fs.Length -lt $script:TraceOffset) { $script:TraceOffset = 0 }
            [void]$fs.Seek($script:TraceOffset, 'Begin')
            $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
            $txt = $sr.ReadToEnd()
            $script:TraceOffset = $fs.Length
        } finally { $fs.Dispose() }
        return @($txt -split "`r?`n" | Where-Object { $_ -match '\[(ERROR|WARN)\]|Lanzando actualizaci|Ya existe un proceso|AQUILUM CORE INICIADO|Arrancando formulario de configuraci' })
    } catch { return @() }
}

# ------------------------------------------- actualizacion con el paquete oficial
# Plan B cuando la ventana "Actualizacion disponible" no tiene un boton pulsable por UI Automation
# (en 4.7.2.441 es un control dibujado a mano) o el script no ve el escritorio del usuario. Hace lo
# mismo que AqNet al pulsar "Actualizar ahora": baja package.zip y package.sha256 del servidor de
# Aquilum que el propio AqNet escribe en trace.log, comprueba el SHA-256, extrae en
# Updates\<version>\package_extract y lanza el Aquilum.Upd.exe oficial del paquete con los mismos
# tres argumentos (exe, carpeta extraida, carpeta Backup). El actualizador instala y relanza AqNet.

function Get-UpdateBaseUrl {
    # La URL del servidor de actualizaciones va cifrada en app.cfg; AqNet la escribe en trace.log
    # ("Leyendo latest.txt en: ..."). trace.log va con bufer y puede no tenerla aun, asi que tambien
    # se mira en la copia guardada antes de borrar y en los trace rotados (yyMMdd_trace.log).
    if ($UpdateBaseUrl) { return $UpdateBaseUrl.Trim().TrimEnd('/') }
    if ($script:UpdateBase) { return $script:UpdateBase }
    $files = New-Object System.Collections.ArrayList
    foreach ($d in @($script:User.AppDir, (Join-Path $script:WorkDir 'backup'))) {
        if (-not (Test-PathSafe $d)) { continue }
        foreach ($f in @(Get-ChildItem -LiteralPath $d -Filter '*trace.log' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)) { [void]$files.Add($f.FullName) }
    }
    foreach ($f in $files) {
        try {
            $fs = [IO.File]::Open($f, 'Open', 'Read', 'ReadWrite')
            try {
                $len = $fs.Length; $take = [Math]::Min($len, 1048576)
                [void]$fs.Seek($len - $take, 'Begin')
                $txt = (New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)).ReadToEnd()
            } finally { $fs.Dispose() }
            $u = [regex]::Matches($txt, 'Leyendo latest\.txt en: (https?://\S+?)/latest\.txt')
            if ($u.Count -gt 0) { return $u[$u.Count - 1].Groups[1].Value }
        } catch {}
    }
    return $null
}

function Get-UpdateOffer {
    $base = Get-UpdateBaseUrl
    if (-not $base) { return $null }
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch {}
        $wc = New-Object Net.WebClient
        try { $wc.Proxy = [Net.WebRequest]::GetSystemWebProxy(); $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultCredentials } catch {}
        $m = [regex]::Match($wc.DownloadString("$base/latest.txt"), '\d+(?:\.\d+){1,3}')
        if ($m.Success) { return [pscustomobject]@{ Base = $base; Version = $m.Value } }
    } catch { Write-Log "No se pudo leer $base/latest.txt: $($_.Exception.Message)" 'WARN' }
    return $null
}

function Install-OfficialPackage {
    $offer = Get-UpdateOffer
    if (-not $offer) { Write-Log 'Sin URL del servidor de actualizaciones (ni en trace.log ni en -UpdateBaseUrl): no se puede instalar el paquete.' 'WARN'; return $false }
    $exeLocal = Join-Path $script:User.AppDir 'AqNet.exe'
    $cur = ''
    try { $cur = (Get-Item -LiteralPath $exeLocal).VersionInfo.FileVersion } catch {}
    try { if ($cur -and ([version]$cur -ge [version]$offer.Version)) { Write-Log "La copia local ya es ${cur}: no hace falta el paquete." 'INFO'; return $false } } catch {}
    Write-Log "Instalacion con el paquete oficial $($offer.Version) (local $cur) desde $($offer.Base)" 'STEP'
    if ($script:DryRun) { Write-Log '[SIMULACION] Se bajaria, verificaria e instalaria el paquete' 'DRYRUN'; return $true }

    $dir     = Join-Path $script:User.AppDir ('Updates\' + $offer.Version)
    $zip     = Join-Path $dir 'package.zip'
    $extract = Join-Path $dir 'package_extract'
    $backup  = Join-Path $script:User.AppDir 'Backup'
    $url     = "$($offer.Base)/$($offer.Version)"
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch {}
        New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
        $wc = New-Object Net.WebClient
        try { $wc.Proxy = [Net.WebRequest]::GetSystemWebProxy(); $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultCredentials } catch {}
        $shaTxt = $wc.DownloadString("$url/package.sha256")
        $m = [regex]::Match($shaTxt, '[0-9A-Fa-f]{64}')
        if (-not $m.Success) { throw 'package.sha256 sin hash valido' }
        $expected = $m.Value.ToUpperInvariant()
        $t0 = Get-Date
        $wc.DownloadFile("$url/package.zip", "$zip.tmp")
        $mb = [math]::Round((Get-Item -LiteralPath "$zip.tmp").Length / 1MB, 1)
        $hash = (Get-FileHash -LiteralPath "$zip.tmp" -Algorithm SHA256).Hash.ToUpperInvariant()
        if ($hash -ne $expected) { Remove-Item -LiteralPath "$zip.tmp" -Force -ErrorAction SilentlyContinue; throw "SHA-256 no coincide ($hash, esperado $expected)" }
        Move-Item -LiteralPath "$zip.tmp" -Destination $zip -Force
        Write-Log ("Paquete descargado y verificado: {0} MB en {1} s, SHA-256 OK" -f $mb, [int]((Get-Date) - $t0).TotalSeconds) 'OK'
        if (Test-PathSafe $extract) { Remove-Item -LiteralPath $extract -Recurse -Force -ErrorAction SilentlyContinue }
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
        [IO.Compression.ZipFile]::ExtractToDirectory($zip, $extract)
    } catch {
        Write-Log "No se pudo preparar el paquete: $($_.Exception.Message)" 'ERROR'
        return $false
    }
    $upd = Join-Path $extract 'Aquilum.Upd.exe'
    if (-not (Test-PathSafe $upd)) { Write-Log 'El paquete no trae Aquilum.Upd.exe.' 'ERROR'; return $false }
    # El actualizador espera hasta 30 s a que AqNet se cierre: se cierra antes para no gastar esa espera.
    Stop-AqNet -Reason 'instalar el paquete oficial'
    $updArgs = "`"$exeLocal`" `"$extract`" `"$backup`""
    return (Start-UserTask -Exe $upd -Arguments $updArgs -WorkDir $extract -Label 'Aquilum.Upd.exe')
}

# --------------------------------------------------------------- vigilancia

function Watch-AqNet {
    param([string]$Exe)
    $deadline   = (Get-Date).AddMinutes($TimeoutMinutes)
    $attempt    = 1
    $cfgTried   = $false
    $clicked    = @{}
    $lastFp     = ''
    $lastChange = Get-Date
    $hungSince  = $null
    $goneSince  = $null
    $readySince = $null
    $pkgTried   = $false
    $clickedOk  = $false
    $script:TraceOffset = 0
    try { $t = Join-Path $script:User.AppDir 'trace.log'; if (Test-PathSafe $t) { $script:TraceOffset = (Get-Item -LiteralPath $t).Length } } catch {}

    while ($true) {
        Start-Sleep -Seconds $PollSeconds
        $now   = Get-Date
        $view  = Get-UiView
        $wins  = @($view.Windows)
        $procs = @(Get-TargetProcesses $script:AppProc)
        $upd   = @(Get-TargetProcesses $script:UpdProc)

        foreach ($l in (Get-NewTraceLines)) { Write-Log "trace.log: $($l.Trim())" 'INFO' }
        # Lo que ha hecho la parte de UI (aqui o en el agente): botones pulsados, avisos cerrados.
        foreach ($e in @($view.Events)) {
            $parts = ([string]$e) -split '\|', 2
            if ($parts.Count -eq 2) {
                if ($parts[1] -match '^Pulsado') { $clickedOk = $true }
                Write-Log $parts[1] $(if ($parts[0] -eq 'OK') { 'OK' } else { 'WARN' }) }
        }

        $wUpdate  = $wins | Where-Object { $_.Title -match $script:RxUpdate } | Select-Object -First 1
        $wCrit    = $wins | Where-Object { $_.Title -match $script:RxCritical } | Select-Object -First 1
        $wDb      = $wins | Where-Object { $_.Title -match $script:RxDbConfig } | Select-Object -First 1
        $wSupport = $wins | Where-Object { $_.Title -match $script:RxSupport } | Select-Object -First 1
        $wReady   = $wins | Where-Object { $_.Title -match $script:RxMain -or $_.Title -match $script:RxLogin } | Select-Object -First 1

        # Titulos nuevos al log (una vez cada uno): asi se ve por donde va AqNet.
        foreach ($w in $wins) {
            $k = "$($w.Pid)|$($w.Title)"
            if ($w.Title -and -not $clicked.ContainsKey("seen|$k")) { $clicked["seen|$k"] = 1; Write-Log "Ventana de AqNet: '$($w.Title)' (PID $($w.Pid))" 'INFO' }
        }
        # Nadie ha podido pulsar "Actualizar ahora" en 20 s: plan B con el paquete oficial.
        if ($wUpdate) {
            $uk = "upd|$($wUpdate.Pid)"
            if (-not $clicked.ContainsKey($uk)) { $clicked[$uk] = $now }
            elseif (-not $pkgTried -and -not $clickedOk -and $upd.Count -eq 0 -and ($now - $clicked[$uk]).TotalSeconds -ge 20) {
                $pkgTried = $true
                Write-Log "La ventana '$($wUpdate.Title)' no tiene un boton pulsable desde aqui: se instala el paquete oficial." 'WARN'
                if (Install-OfficialPackage) { $lastChange = Get-Date; $goneSince = $null }
            }
        }
        if ($wCrit -and -not $clicked.ContainsKey("crit|$($wCrit.Pid)")) {
            $clicked["crit|$($wCrit.Pid)"] = $now
            Write-Log "Actualizacion critica ofrecida: '$($wCrit.Title)'. Se deja al usuario." 'WARN'
            Add-Finding 'AqNet ofrece una actualizacion critica: requiere que el usuario la acepte o un administrador.'
        }
        if ($wUpdate -and -not $script:UiaReady -and -not $script:AgentState -and -not $clicked.ContainsKey("nouia|$($wUpdate.Pid)")) {
            $clicked["nouia|$($wUpdate.Pid)"] = 1
            Write-Log "Ventana '$($wUpdate.Title)' sin UI Automation: el usuario tiene que pulsar 'Actualizar ahora'." 'WARN'
        }

        # Avance: ficheros + barra de progreso + ventanas visibles.
        $fp = Get-ProgressFingerprint -Extra ("pb=$($view.Progress)|w=" + (($wins | ForEach-Object { $_.Title }) -join ';'))
        if ($fp -ne $lastFp) { $lastFp = $fp; $lastChange = $now }

        # Ventana colgada.
        $notResp = [bool]$view.NotResponding
        if ($notResp) { if (-not $hungSince) { $hungSince = $now; Write-Log 'AqNet no responde...' 'WARN' } } else { $hungSince = $null }

        # Sin proceso (ni AqNet ni actualizador): tras el bootstrap o el actualizador hay huecos de segundos.
        if ($procs.Count -eq 0 -and $upd.Count -eq 0) { if (-not $goneSince) { $goneSince = $now } } else { $goneSince = $null }

        $reason = $null
        if ($wDb) {
            if (-not $cfgTried -and $script:SavedCfg) {
                $cfgTried = $true
                Write-Log "AqNet pide la conexion a la base de datos ('$($wDb.Title)'): se repone el app.cfg anterior." 'WARN'
                Stop-AqNet -Reason 'reponer app.cfg'
                [void](Restore-SavedConfig)
                $reason = 'app.cfg repuesto'
            } else {
                Write-Log "AqNet pide configurar la conexion a la base de datos ('$($wDb.Title)')." 'ERROR'
                Add-Finding 'AqNet pide la conexion a la base de datos y no hay app.cfg valido que reponer: configurala con soporte de Aquilum.'
                return 3
            }
        } elseif ($wSupport) {
            $reason = "dialogo de error '$($wSupport.Title)'"
        } elseif ($hungSince -and ($now - $hungSince).TotalSeconds -ge $script:HungSeconds) {
            $reason = "sin responder $($script:HungSeconds) s"
        } elseif ($goneSince -and ($now - $goneSince).TotalSeconds -ge $script:GoneSeconds) {
            $reason = "AqNet se cerro y no volvio en $($script:GoneSeconds) s"
            $fail = Join-Path $script:User.AppDir 'update.fail'
            if (Test-PathSafe $fail) {
                try { Write-Log ("update.fail: " + ((Get-Content -LiteralPath $fail -TotalCount 3 -ErrorAction Stop) -join ' ')) 'WARN' } catch {}
            }
        } elseif (-not $wReady -and ($now - $lastChange).TotalMinutes -ge $StallMinutes) {
            $reason = "sin avance en $StallMinutes min"
        }

        if ($wReady -and -not $notResp -and -not $reason) {
            if (-not $readySince) { $readySince = $now }
            elseif (($now - $readySince).TotalSeconds -ge $script:StableSeconds) {
                if ($wReady.Title -match $script:RxLogin) { Write-Log 'AqNet arrancado: espera el inicio de sesion del usuario.' 'OK' }
                else { Write-Log "AqNet operativo: '$($wReady.Title)'" 'OK' }
                return 0
            }
        } else { $readySince = $null }

        if ($reason) {
            if ($attempt -ge $MaxAttempts -and $reason -ne 'app.cfg repuesto') {
                Write-Log "Recuperacion agotada ($attempt intentos). Ultimo motivo: $reason" 'ERROR'
                Stop-AqNet -Reason 'fin de reintentos'
                return 1
            }
            if ($reason -ne 'app.cfg repuesto') { $attempt++ }
            Write-Log "Recuperacion ($attempt/$MaxAttempts): $reason. Cierro y relanzo." 'WARN'
            Stop-AqNet -Reason $reason
            Start-Sleep -Seconds 3
            if (-not (Start-AqNetForUser -Exe $Exe)) { return 1 }
            $clicked = @{}; $pkgTried = $false; $clickedOk = $false; $lastFp = ''; $lastChange = Get-Date; $hungSince = $null; $goneSince = $null; $readySince = $null
            continue
        }

        if ((Get-Date) -ge $deadline) {
            Write-Log "Tiempo maximo de vigilancia agotado ($TimeoutMinutes min)." 'ERROR'
            return 1
        }
    }
}

# ===================================================================== inicio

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

Open-Ui 'Reset y update de AqNet' @('usuario', 'estado', 'control apps', 'limpiar', 'arrancar')
try {
Enter-UiStep 'usuario'
Write-Section 'REPARACION DE AQNET'
Write-Log "Log: $script:LogFile" 'INFO'
if ($script:DryRun) { Write-Log 'MODO SIMULACION: no se cambia nada.' 'DRYRUN' }
$isAdmin = Test-IsAdmin
$me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$os = ''
try { $o = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop; $os = "$($o.Caption) $($o.Version)" } catch {}
Write-Log "Equipo: $env:COMPUTERNAME | $os | PowerShell $($PSVersionTable.PSVersion) | cuenta: $me | admin: $isAdmin" 'INFO'
if (-not $isAdmin) {
    Write-Log 'Hace falta PowerShell como administrador (o la consola SYSTEM de la herramienta remota). Abrela y vuelve a pegar el comando.' 'ERROR'
    exit 2
}

# ------------------------------------------------------------------ FASE 1
Enter-UiStep 'usuario'
Write-Section 'FASE 1 - Usuario con sesion'
$script:User = Resolve-TargetUser -Requested $UserName
if (-not $script:User -or -not $script:User.RootDir) {
    Write-Log 'No se encontro el usuario con sesion ni su perfil. Indica -UserName DOMINIO\usuario.' 'ERROR'
    exit 2
}
Write-Log ("Usuario: {0} | SID {1} | sesion {2} | perfil {3}" -f $script:User.Account, $script:User.Sid, $script:User.Session, $script:User.ProfilePath) 'INFO'
if (-not $script:User.IsMe) { Write-Log "El script corre como $me, distinto del usuario afectado." 'INFO' }
if ($null -eq $script:User.Session -and -not $NoLaunch) {
    Write-Log 'El usuario no tiene sesion de escritorio abierta: se limpia pero no se puede lanzar AqNet.' 'WARN'
    $NoLaunch = $true
}
$pidSelf = (Get-Process -Id $PID).SessionId
$script:UseAgent = $false
if (-not $NoLaunch -and $script:User.Session -ne $pidSelf) {
    # Consola de SYSTEM (sesion 0) o de otra sesion: las ventanas del usuario no se ven desde aqui.
    Write-Log "Este script corre en la sesion $pidSelf y el usuario en la $($script:User.Session): las ventanas se leen con un agente oculto en su sesion." 'INFO'
    $script:UseAgent = $true
} elseif (-not $script:UiaReady -and -not $NoLaunch) {
    Add-Finding 'Sin UI Automation: si aparece la ventana de actualizacion, el usuario tiene que pulsar "Actualizar ahora".'
}

# ------------------------------------------------------------------ FASE 2
Enter-UiStep 'estado'
Write-Section 'FASE 2 - Estado actual'
$exe = Find-AqNetExe
if ($script:InstalledProduct) { Write-Log "Instalado: $script:InstalledProduct" 'INFO' }
foreach ($p in @(Get-TargetProcesses $script:AppProc) + @(Get-TargetProcesses $script:UpdProc)) {
    $resp = ''
    try { $resp = if ($p.Responding) { 'responde' } else { 'NO responde' } } catch {}
    Write-Log "En ejecucion: $($p.ProcessName) PID $($p.Id) $resp '$($p.MainWindowTitle)'" 'INFO'
}
$localExe = Join-Path $script:User.AppDir 'AqNet.exe'
if (Test-PathSafe $localExe) {
    try { Write-Log ("Copia local: {0} (version {1})" -f $script:User.AppDir, (Get-Item -LiteralPath $localExe).VersionInfo.FileVersion) 'INFO' } catch {}
} else { Write-Log "Sin copia local en $($script:User.AppDir)" 'INFO' }
if ($exe) {
    $sig = $null
    try { $sig = Get-AuthenticodeSignature -FilePath $exe -ErrorAction Stop } catch {}
    $ver = ''
    try { $ver = (Get-Item -LiteralPath $exe).VersionInfo.FileVersion } catch {}
    Write-Log ("Ejecutable: {0} (version {1}, firma {2})" -f $exe, $ver, $(if ($sig) { $sig.Status } else { 'no comprobada' })) 'INFO'
} else {
    Write-Log 'AqNet.exe no encontrado (ni Program Files, ni desinstalador, ni accesos directos).' 'ERROR'
    Add-Finding "AqNet no esta instalado: instala el MSI (ProductCode $script:MsiProductId) y repite."
}
# La URL del servidor de actualizaciones se lee ahora, antes de borrar la copia local y su trace.log.
$script:UpdateBase = Get-UpdateBaseUrl
if ($script:UpdateBase) { Write-Log "Servidor de actualizaciones: $script:UpdateBase" 'INFO' }
else { Write-Log 'trace.log no tiene la URL del servidor de actualizaciones (se usara la ventana de AqNet o -UpdateBaseUrl).' 'INFO' }
if (Test-PathSafe (Join-Path $script:User.AppDir 'HabilitarMultiplesInstancias.aq')) {
    Write-Log 'HabilitarMultiplesInstancias.aq presente: AqNet admite varias instancias.' 'INFO'
}

# ------------------------------------------------------------------ FASE 3
Enter-UiStep 'control apps'
Write-Section 'FASE 3 - Control inteligente de aplicaciones'
Get-SmartAppControlState
if ($script:SacEnforced -and $sig -and $sig.Status -ne 'Valid') {
    Add-Finding "El AqNet.exe instalado no tiene firma valida ($($sig.Status)) y el Control inteligente de aplicaciones esta activo: es probable que lo bloquee."
}

# ------------------------------------------------------------------ FASE 4
Enter-UiStep 'limpiar'
Write-Section 'FASE 4 - Cierre y limpieza'
$removeOk = $true
Stop-AqNet -Reason 'antes de limpiar'
if (-not $script:UpdateBase) {
    # AqNet vacia el bufer de trace.log al cerrarse: segunda lectura antes de borrar.
    $script:UpdateBase = Get-UpdateBaseUrl
    if ($script:UpdateBase) { Write-Log "Servidor de actualizaciones: $script:UpdateBase" 'INFO' }
}
if ($KeepFolder) {
    Write-Log 'Copia local conservada (-KeepFolder).' 'INFO'
} elseif (-not $exe) {
    Write-Log 'Sin AqNet.exe instalado no se borra la copia local: es la unica que queda.' 'WARN'
} else {
    Backup-LocalState
    $removeOk = Remove-LocalCopy
}

if (-not $exe) {
    Enter-UiEnd
    Write-Section 'RESUMEN'
    foreach ($f in $script:Findings) { Write-Log $f 'WARN' }
    exit 2
}

# ------------------------------------------------------------------ FASE 5
$result = $null
if ($NoLaunch) {
    Write-Log 'Sin lanzar AqNet (-NoLaunch o sin sesion).' 'INFO'
} else {
    Enter-UiStep 'arrancar'
    Write-Section 'FASE 5 - Arranque y vigilancia'
    if (-not $removeOk) { Add-Finding 'La copia local no se borro entera: si AqNet falla, cierra la sesion del usuario y repite.' }
    if (Start-AqNetForUser -Exe $exe) {
        if ($RestoreConfig -and -not $KeepFolder -and -not $script:DryRun) {
            $wait = (Get-Date).AddSeconds(60)
            while ((Get-Date) -lt $wait -and -not (Test-PathSafe (Join-Path $script:User.AppDir 'app.cfg'))) { Start-Sleep -Seconds 2 }
            Stop-AqNet -Reason 'reponer app.cfg (-RestoreConfig)'
            [void](Restore-SavedConfig)
            [void](Start-AqNetForUser -Exe $exe)
        }
        if ($script:DryRun) {
            Write-Log "[SIMULACION] Se vigilaria cada $PollSeconds s: actualizacion, avance (sin avance $StallMinutes min = relanzar), cuelgues, hasta $MaxAttempts intentos o $TimeoutMinutes min." 'DRYRUN'
        } else {
            if ($script:UseAgent -and -not (Start-UiAgent)) {
                Add-Finding 'No se pudo lanzar el agente de ventanas: si aparece la ventana de actualizacion, el usuario tiene que pulsar "Actualizar ahora".'
            }
            try { $result = Watch-AqNet -Exe $exe } finally { Stop-UiAgent }
        }
    } else { $result = 1 }
}

# ------------------------------------------------------------------ resumen
Enter-UiEnd
Write-Section 'RESUMEN'
$verNow = ''
try { $verNow = (Get-Item -LiteralPath $localExe -ErrorAction Stop).VersionInfo.FileVersion } catch {}
if ($verNow) { Write-Log "Version local ahora: $verNow" 'INFO' }
switch ($result) {
    0       { Write-Log 'RESULTADO: AqNet operativo.' 'OK' }
    1       { Write-Log 'RESULTADO: AqNet no arranco tras la recuperacion automatica.' 'ERROR'
              Add-Finding "Revisa $script:LogFile y trace.log; si persiste, reinstala el MSI o contacta con soporte@aquilum.com." }
    3       { Write-Log 'RESULTADO: AqNet arranca pero necesita la configuracion de la base de datos.' 'WARN' }
    default { Write-Log 'RESULTADO: sin vigilancia (simulacion o sin lanzar).' 'INFO' }
}
Write-Log ("Avisos: {0} | Errores: {1}" -f $script:Stats.Warnings, $script:Stats.Errors) 'INFO'
Write-Log "Log y copias: $script:WorkDir" 'INFO'
if ($script:Findings.Count -gt 0) {
    Write-Log 'PUNTOS DE ATENCION:' 'STEP'
    $i = 1
    foreach ($f in $script:Findings) { Write-Log ("  {0}. {1}" -f $i, $f) 'WARN'; $i++ }
}
if ($null -eq $result) { exit 0 }
exit $result
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
