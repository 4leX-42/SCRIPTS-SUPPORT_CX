<#
.SYNOPSIS
    [ES] Repara AqNet: borra la copia local del usuario, la relanza, acepta la actualizacion y vigila hasta que arranca.
    [EN] Repairs AqNet: wipes the user's local copy, relaunches it, accepts the update and watches until it is up.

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
    Contexto: mixto
    PowerShell 5.1 y 7, Windows 10 y 11. Sin modulos externos.
    Con la cuenta del propio usuario basta sin elevar. Si se ejecuta con otra cuenta tiene
    que ser elevado: borra en el perfil ajeno y lanza AqNet en la sesion del usuario con una
    tarea programada de un solo uso, que se borra al terminar.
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
    if ($script:User.IsMe -and -not (Test-IsAdmin)) {
        try { Start-Process -FilePath $Exe -WorkingDirectory $wd -ErrorAction Stop; Write-Log "Lanzado $Exe" 'OK'; return $true }
        catch { Write-Log "No se pudo lanzar: $($_.Exception.Message)" 'ERROR'; return $false }
    }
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
    if ($script:User.IsMe -and -not (Test-IsAdmin)) {
        try { Start-Process -FilePath $upd -ArgumentList $updArgs -WorkingDirectory $extract -ErrorAction Stop; Write-Log 'Lanzado Aquilum.Upd.exe' 'OK'; return $true }
        catch { Write-Log "No se pudo lanzar Aquilum.Upd.exe: $($_.Exception.Message)" 'ERROR'; return $false }
    }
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

Write-Section 'REPARACION DE AQNET'
Write-Log "Log: $script:LogFile" 'INFO'
if ($script:DryRun) { Write-Log 'MODO SIMULACION: no se cambia nada.' 'DRYRUN' }
$isAdmin = Test-IsAdmin
$me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$os = ''
try { $o = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop; $os = "$($o.Caption) $($o.Version)" } catch {}
Write-Log "Equipo: $env:COMPUTERNAME | $os | PowerShell $($PSVersionTable.PSVersion) | cuenta: $me | admin: $isAdmin" 'INFO'

# ------------------------------------------------------------------ FASE 1
Write-Section 'FASE 1 - Usuario con sesion'
$script:User = Resolve-TargetUser -Requested $UserName
if (-not $script:User -or -not $script:User.RootDir) {
    Write-Log 'No se encontro el usuario con sesion ni su perfil. Indica -UserName DOMINIO\usuario.' 'ERROR'
    exit 2
}
Write-Log ("Usuario: {0} | SID {1} | sesion {2} | perfil {3}" -f $script:User.Account, $script:User.Sid, $script:User.Session, $script:User.ProfilePath) 'INFO'
if (-not $script:User.IsMe) {
    Write-Log "El script corre como $me, distinto del usuario afectado." 'INFO'
    if (-not $isAdmin) {
        Write-Log 'Con otra cuenta hace falta una consola elevada (borrar en su perfil y lanzar en su sesion).' 'ERROR'
        exit 2
    }
}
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
Write-Section 'FASE 3 - Control inteligente de aplicaciones'
Get-SmartAppControlState
if ($script:SacEnforced -and $sig -and $sig.Status -ne 'Valid') {
    Add-Finding "El AqNet.exe instalado no tiene firma valida ($($sig.Status)) y el Control inteligente de aplicaciones esta activo: es probable que lo bloquee."
}

# ------------------------------------------------------------------ FASE 4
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
    Write-Section 'RESUMEN'
    foreach ($f in $script:Findings) { Write-Log $f 'WARN' }
    exit 2
}

# ------------------------------------------------------------------ FASE 5
$result = $null
if ($NoLaunch) {
    Write-Log 'Sin lanzar AqNet (-NoLaunch o sin sesion).' 'INFO'
} else {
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
