#requires -version 5.1

<#
.SYNOPSIS
    [ES] Desinstala iManage por completo y en silencio: Work Desktop, Drive, Drive Native, Agent Services y complementos de Office.
    [EN] Silently and fully uninstalls iManage: Work Desktop, Drive, Drive Native, Agent Services and Office add-ins.
.DESCRIPTION
    Sin ventanas ni preguntas. Cada producto se quita con su via silenciosa:
      - Agent Services, Drive Native: bundle WiX Burn, /uninstall /quiet /norestart.
      - Work Desktop: su QuietUninstallString (iManageWorkDesktopforWindows.exe /uninstall /quiet).
      - Drive: InstallShield InstallScript. No publica QuietUninstallString y su
        UninstallString pregunta Si/No; se responde con el SXSUninstall.iss del producto.
    Agent Services va primero: iManage avisa de que al reves puede fallar Work Desktop.

    Los restos solo se borran si no queda ningun producto registrado. Si algo falla, no se
    tocan sus carpetas, para que se pueda reintentar.

    Con Office o Acrobat abiertos, el desinstalador de Work Desktop se queda esperando sin
    fin. Por eso se cierran antes, de forma ordenada (preguntan si hay cambios sin guardar).
    Si alguno sigue abierto a los 20 s, el script para sin haber tocado nada.

    Codigos de salida: 0 correcto, 3010 correcto pero hay que reiniciar, 1 queda algo
    instalado, 2 Office o Acrobat siguen abiertos, 5 sin permisos de administrador.
.PARAMETER CloseOffice
    Cierra a la fuerza Office y Acrobat si no se cierran solos. Se pierde lo que no este
    guardado.
.PARAMETER TimeoutSec
    Tiempo maximo por producto. Pasado ese tiempo se corta y se sigue con el siguiente.
.EXAMPLE
    .\03-uninstall-imanage.ps1
.EXAMPLE
    .\03-uninstall-imanage.ps1 -CloseOffice
.EXAMPLE
    .\03-uninstall-imanage.ps1 -WhatIf
    Ensena lo que haria, sin cambiar nada.
.NOTES
    Contexto: admin
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [switch]$CloseOffice,
    [ValidateRange(30, 3600)][int]$TimeoutSec = 300
)

$ErrorActionPreference = 'Continue'
$ConfirmPreference     = 'None'
$ProgressPreference    = 'SilentlyContinue'

# Con -WhatIf, cargar el modulo ensuciaria la salida con sus alias.
$simular = $WhatIfPreference; $WhatIfPreference = $false
Import-Module CimCmdlets -ErrorAction SilentlyContinue
$WhatIfPreference = $simular

$Reloj    = [Diagnostics.Stopwatch]::StartNew()
$LogRoot  = 'C:\Scripts\Logs'
$LogPath  = Join-Path $LogRoot ('Remove-iManage_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
$Patron   = 'iManage|WorkSite'
$Reinicio = $false

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERR')][string]$Level = 'INFO')
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    try { [IO.File]::AppendAllText($LogPath, "$line`r`n") } catch { }
    Write-Host $line -ForegroundColor @{ INFO = 'Cyan'; OK = 'Green'; WARN = 'Yellow'; ERR = 'Red' }[$Level]
}

$yo = [Security.Principal.WindowsIdentity]::GetCurrent()
if (-not ([Security.Principal.WindowsPrincipal]$yo).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host 'Hace falta PowerShell como administrador.' -ForegroundColor Red
    exit 5
}
[void][IO.Directory]::CreateDirectory($LogRoot)

# ---------------------------------------------------------------- deteccion

# Solo HKLM: lo de HKCU lo puede escribir cualquier usuario y aqui se ejecutaria elevado.
function Get-IManageEntry {
    $roots = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
             'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    Get-ItemProperty -Path $roots -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -and ($_.DisplayName -match $Patron -or $_.Publisher -match 'iManage') }
}

function Get-IManageOrder {
    param($Entry)
    switch -Regex ($Entry.DisplayName) {
        'Agent Services' { return 1 }
        'Drive Native'   { return 2 }
        'Drive'          { return 3 }
        'Work'           { return 4 }
        default          { return 5 }
    }
}

# Un producto deja hasta dos entradas: la visible y la interna (MSI del bundle o InstallShield).
# Se prueba antes la que trae via silenciosa; la otra suele desaparecer con ella.
function Get-IManagePriority {
    param($Entry)
    if ($Entry.QuietUninstallString) { return 1 }
    if ($Entry.UninstallString -match 'InstallShield Installation Information') { return 2 }
    if ($Entry.UninstallString -match 'msiexec') { return 3 }
    return 4
}

# ---------------------------------------------------------------- procesos y servicios

function Stop-IManage {
    param([switch]$Quiet)
    # Primero los servicios: si no, vuelven a arrancar los procesos.
    foreach ($s in @(Get-CimInstance Win32_Service -ErrorAction SilentlyContinue |
            Where-Object { $_.State -ne 'Stopped' -and "$($_.Name) $($_.DisplayName) $($_.PathName)" -match "$Patron|imDrive" })) {
        if (-not $PSCmdlet.ShouldProcess($s.Name, 'Detener servicio')) { continue }
        # Sin esperar a que el servicio conteste: su proceso se cierra justo despues.
        & "$env:SystemRoot\System32\sc.exe" stop $s.Name | Out-Null
        if (-not $Quiet) { Write-Log "Servicio detenido: $($s.Name)" }
    }
    foreach ($p in @(Get-Process | Where-Object { $_.Path -match '\\iManage\\' -or $_.ProcessName -match '^(imanage|imdrive|imwork|worksite)' })) {
        if (-not $PSCmdlet.ShouldProcess($p.ProcessName, 'Detener proceso')) { continue }
        try {
            $p.Kill()
            if (-not $Quiet) { Write-Log "Proceso detenido: $($p.ProcessName)" }
        } catch { if (-not $p.HasExited) { Write-Log "No se pudo detener $($p.ProcessName): $($_.Exception.Message)" 'WARN' } }
    }
}

# Devuelve $true si no queda abierto nada que bloquee el desinstalador de Work Desktop.
function Close-Office {
    $nombres = 'OUTLOOK', 'WINWORD', 'EXCEL', 'POWERPNT', 'WINPROJ', 'ONENOTE', 'MSACCESS', 'VISIO', 'Acrobat', 'AcroRd32'
    $abiertos = @(Get-Process -Name $nombres -ErrorAction SilentlyContinue)
    if (-not $abiertos) { return $true }
    $lista = ($abiertos.ProcessName | Sort-Object -Unique) -join ', '
    if (-not $PSCmdlet.ShouldProcess($lista, 'Cerrar')) { return $true }

    Write-Log "Cerrando: $lista" 'WARN'
    foreach ($p in $abiertos) { try { [void]$p.CloseMainWindow() } catch { } }
    $t = [Diagnostics.Stopwatch]::StartNew()
    while (($abiertos = @(Get-Process -Name $nombres -ErrorAction SilentlyContinue)) -and $t.Elapsed.TotalSeconds -lt $(if ($CloseOffice) { 5 } else { 20 })) {
        Start-Sleep -Milliseconds 500
    }
    if ($abiertos -and $CloseOffice) {
        foreach ($p in $abiertos) { try { $p.Kill(); [void]$p.WaitForExit(5000) } catch { } }
        $abiertos = @(Get-Process -Name $nombres -ErrorAction SilentlyContinue)
    }
    if (-not $abiertos) { return $true }
    Write-Log "Siguen abiertos: $(($abiertos.ProcessName | Sort-Object -Unique) -join ', ')" 'ERR'
    return $false
}

# ---------------------------------------------------------------- desinstalacion

# Fichero de respuestas que contesta "Si" al dialogo de InstallShield. Se usa el del producto;
# si falta, se genera con los mismos dialogos.
function Get-ResponseFile {
    param($Entry)
    $esDrive = $Entry.DisplayName -match 'Drive'
    $dst = Join-Path $script:TmpDir ('{0}.iss' -f $(if ($esDrive) { 'drive' } else { 'work' }))
    $rutas = if ($esDrive) { "$env:ProgramFiles\iManage\Drive\*\program\support\SXSUninstall.iss" }
             else {
                 "$env:ProgramFiles\iManage\Work*\*\cleanup\SXSUninstall.iss"
                 "${env:ProgramFiles(x86)}\iManage\Work*\*\cleanup\SXSUninstall.iss"
             }
    $src = Get-Item -Path $rutas -ErrorAction SilentlyContinue |
        Sort-Object { $_.FullName -notlike "*$($Entry.DisplayVersion)*" } | Select-Object -First 1
    if ($src) { Copy-Item -LiteralPath $src.FullName -Destination $dst -Force -WhatIf:$false; return $dst }

    $id  = if ($esDrive) { '{BFA07773-2162-478B-9CAF-3F839D9C67DD}' } else { '{87B9416E-30A1-46FD-9FBA-1D4DC33D923F}' }
    $app = if ($esDrive) { 'iManage Drive' } else { 'Work' }
    $iss = '[InstallShield Silent]', 'Version=v7.00', 'File=Response File',
           '[File Transfer]', 'OverwrittenReadOnly=NoToAll',
           "[$id-DlgOrder]", "Dlg0=$id-MessageBox-0", 'Count=2', "Dlg1=$id-SdFinish-0",
           "[$id-MessageBox-0]", 'Result=6',
           '[Application]', "Name=$app", "Version=$($Entry.DisplayVersion)", 'Company=iManage', 'Lang=0409',
           "[$id-SdFinish-0]", 'Result=1', 'bOpt1=0', 'bOpt2=0'
    [IO.File]::WriteAllLines($dst, [string[]]$iss, [Text.Encoding]::ASCII)
    return $dst
}

# Ruta que solo escriben los administradores, o firma valida de iManage (Work Desktop deja su
# desinstalador en ProgramData, donde un usuario puede crear ficheros).
function Test-TrustedExe {
    param([string]$Path)
    try { $full = [IO.Path]::GetFullPath($Path) } catch { return $false }
    foreach ($r in $env:ProgramFiles, ${env:ProgramFiles(x86)}, "$env:ProgramData\Package Cache") {
        if ($r -and $full.StartsWith("$r\", [StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    $f = Get-AuthenticodeSignature -LiteralPath $full
    return ($f.Status -eq 'Valid' -and $f.SignerCertificate.Subject -match '(^|, )O="?iManage')
}

# Devuelve ejecutable y argumentos silenciosos, o $null si no se conoce via silenciosa:
# mejor avisar que lanzar algo que abra una ventana.
function Get-SilentCommand {
    param($Entry)
    $raw = if ($Entry.QuietUninstallString) { $Entry.QuietUninstallString } else { $Entry.UninstallString }
    if (-not $raw) { return $null }

    if ($raw -match 'msiexec') {
        $guid = [regex]::Match("$raw $($Entry.PSChildName)", '\{[0-9A-Fa-f\-]{36}\}').Value
        if (-not $guid) { return $null }
        return @{ File = "$env:SystemRoot\System32\msiexec.exe"; Args = "/x $guid /qn /norestart REBOOT=ReallySuppress" }
    }

    if ($raw -match '^\s*"([^"]+)"\s*(.*)$')       { $exe = $Matches[1]; $arg = $Matches[2].Trim() }
    elseif ($raw -match '^\s*(.+?\.exe)\s*(.*)$')  { $exe = $Matches[1]; $arg = $Matches[2].Trim() }
    else { return $null }
    if (-not (Test-Path -LiteralPath $exe)) { return $null }
    if (-not (Test-TrustedExe $exe)) { Write-Log "Ruta o firma no fiable, no se ejecuta: $exe" 'ERR'; return $null }

    if ($exe -match 'InstallShield Installation Information') {
        $iss = Get-ResponseFile $Entry
        $log = [IO.Path]::ChangeExtension($iss, '.log')
        return @{ File = $exe; Args = "-runfromtemp -l0x0409 -removeonly -s -f1`"$iss`" -f2`"$log`""; IssLog = $log }
    }
    if ($arg -match '/uninstall') {
        if ($arg -notmatch '/quiet') { $arg += ' /quiet' }
        if ($exe -match '\\Package Cache\\' -and $arg -notmatch '/norestart') { $arg += ' /norestart' }
        return @{ File = $exe; Args = $arg }
    }
    if ($Entry.QuietUninstallString) { return @{ File = $exe; Args = $arg } }
    return $null
}

function Start-Uninstall {
    param($Entry)
    $nombre = "$($Entry.DisplayName) $($Entry.DisplayVersion)"
    $cmd = Get-SilentCommand $Entry
    if (-not $cmd) { Write-Log "Sin via silenciosa conocida: $nombre | $($Entry.UninstallString)" 'WARN'; return }
    if (-not $PSCmdlet.ShouldProcess($nombre, "Desinstalar: $($cmd.File) $($cmd.Args)")) { return }

    $t = [Diagnostics.Stopwatch]::StartNew()
    Write-Log "Desinstalando $nombre"
    try {
        # Sin -Wait: espera tambien a los procesos hijos, aunque el desinstalador haya acabado.
        $p = Start-Process -FilePath $cmd.File -ArgumentList $cmd.Args -PassThru -WindowStyle Hidden -ErrorAction Stop
        $null = $p.Handle   # sin esto, ExitCode sale vacio en PowerShell 5.1
    } catch { Write-Log "No arranca el desinstalador de ${nombre}: $($_.Exception.Message)" 'ERR'; return }
    return @{ Entry = $Entry; Nombre = $nombre; Cmd = $cmd; Proc = $p; Reloj = $t }
}

function Wait-Uninstall {
    param($Job)
    $Entry = $Job.Entry; $nombre = $Job.Nombre; $cmd = $Job.Cmd; $p = $Job.Proc; $t = $Job.Reloj

    if (-not $p.WaitForExit([int][math]::Max(1, $TimeoutSec * 1000 - $t.ElapsedMilliseconds))) {
        & "$env:SystemRoot\System32\taskkill.exe" /PID $p.Id /T /F 2>&1 | Out-Null
        Write-Log "Cortado a los $TimeoutSec s: $nombre" 'ERR'
        return
    }
    $code = $p.ExitCode

    # Algunos desinstaladores se relanzan desde TEMP y el primero acaba antes: lo que cuenta es
    # que desaparezca la entrada del registro.
    $gracia = [Diagnostics.Stopwatch]::StartNew()
    while ((Test-Path -LiteralPath $Entry.PSPath) -and $gracia.Elapsed.TotalSeconds -lt 15 -and $t.Elapsed.TotalSeconds -lt $TimeoutSec) {
        if (Get-Process -Name 'ISBEW64', 'iuninst' -ErrorAction SilentlyContinue) { $gracia.Restart() }
        Start-Sleep -Milliseconds 300
    }

    if ($code -in 3010, 1641) { $script:Reinicio = $true }
    $seg = [math]::Round($t.Elapsed.TotalSeconds, 1)
    if (Test-Path -LiteralPath $Entry.PSPath) {
        $extra = ''
        if ($cmd.IssLog -and (Test-Path -LiteralPath $cmd.IssLog)) {
            $extra = ' | InstallShield ' + ((Select-String -LiteralPath $cmd.IssLog -Pattern '^ResultCode=.*').Line)
        }
        Write-Log "Sigue registrado: $nombre (codigo $code, $seg s)$extra" 'WARN'
    } else { Write-Log "Desinstalado: $nombre (codigo $code, $seg s)" 'OK' }
}

# ---------------------------------------------------------------- restos

function Remove-Resto {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    $esCarpeta = Test-Path -LiteralPath $Path -PathType Container
    $esDisco = $Path -match '^[A-Za-z]:\\'
    if ($esDisco) {
        # Un usuario puede cambiar su carpeta por un enlace a otra: no se sigue ninguno.
        for ($d = $Path; $d; $d = [IO.Path]::GetDirectoryName($d)) {
            if ([IO.File]::GetAttributes($d) -band [IO.FileAttributes]::ReparsePoint) {
                Write-Log "Es un enlace o pasa por uno, no se borra: $Path ($d)" 'WARN'
                return
            }
        }
    }
    if (-not $PSCmdlet.ShouldProcess($Path, 'Eliminar')) { return }
    try {
        if ($esDisco -and $esCarpeta) {
            # rd quita los enlaces de dentro sin entrar en su destino; Remove-Item de 5.1 no lo garantiza.
            $err = & "$env:SystemRoot\System32\cmd.exe" /d /c rd /s /q "$Path" 2>&1
            if (Test-Path -LiteralPath $Path) { throw "$($err | Select-Object -First 1)" }
        } else { Remove-Item -LiteralPath $Path -Recurse -Force -Confirm:$false -ErrorAction Stop }
        Write-Log "Eliminado: $Path" 'OK'
    } catch {
        # Suele ser una DLL cargada en el Explorador o en Office: se suelta al reiniciar.
        $script:Reinicio = $true
        Write-Log "En uso, queda parte: $Path | $($_.Exception.Message)" 'WARN'
    }
}

# Usuario que ejecuta y usuario con sesion abierta: si el tecnico eleva con otra cuenta,
# HKCU y APPDATA son los del tecnico y no los de la persona afectada.
function Get-TargetUser {
    $sids = @($yo.User.Value)
    foreach ($e in @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue)) {
        $sids += (Invoke-CimMethod -InputObject $e -MethodName GetOwnerSid -WhatIf:$false -ErrorAction SilentlyContinue).Sid
    }
    foreach ($sid in ($sids | Where-Object { $_ } | Select-Object -Unique)) {
        $perfil = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" -ErrorAction SilentlyContinue).ProfileImagePath
        if ($perfil) { [pscustomobject]@{ Sid = $sid; Perfil = $perfil } }
    }
}

# ================================================================ principal

Write-Log "INICIO desinstalacion de iManage | equipo $env:COMPUTERNAME | usuario $env:USERNAME"

# En Program Files: hereda permisos que solo dejan escribir a administradores.
$script:TmpDir = Join-Path $env:ProgramFiles ('rm-imanage-{0}' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
[void][IO.Directory]::CreateDirectory($script:TmpDir)

if (-not (Close-Office)) {
    Remove-Item -LiteralPath $script:TmpDir -Recurse -Force -Confirm:$false -ErrorAction SilentlyContinue
    Write-Log 'FIN sin cambios. Guarda y cierra esas aplicaciones, o lanzalo con -CloseOffice' 'ERR'
    exit 2
}

$entradas = @(Get-IManageEntry | Sort-Object { Get-IManageOrder $_ }, { Get-IManagePriority $_ })
if (-not $entradas) { Write-Log 'No hay productos de iManage registrados; se revisan restos' 'WARN' }

Stop-IManage

# 1) Agent Services y Drive Native, de uno en uno: son MSI y Windows Installer no admite dos a la vez.
# 2) Drive y Work Desktop a la vez: son InstallScript, no usan Windows Installer.
# 3) Lo que siga registrado (entradas internas o un fallo del paso 2), de uno en uno.
$porProducto = @($entradas | Group-Object { Get-IManageOrder $_ } | ForEach-Object { $_.Group[0] })
$paralelo = @($porProducto | Where-Object { (Get-IManageOrder $_) -in 3, 4 -and $_.UninstallString -notmatch 'msiexec|Package Cache' })

foreach ($e in @($porProducto | Where-Object { $_ -notin $paralelo })) {
    $job = Start-Uninstall $e
    if ($job) { Wait-Uninstall $job }
}
$jobs = @($paralelo | ForEach-Object { Start-Uninstall $_ })
foreach ($job in $jobs) { Wait-Uninstall $job }
if (-not $WhatIfPreference) {
    foreach ($e in $entradas) {
        if (Test-Path -LiteralPath $e.PSPath) {
            $job = Start-Uninstall $e
            if ($job) { Wait-Uninstall $job }
        }
    }
}

$quedan = @(Get-IManageEntry)
if ($quedan -and -not $WhatIfPreference) {
    Write-Log 'Quedan productos registrados: no se tocan sus carpetas ni claves' 'ERR'
} else {
    Stop-IManage -Quiet
    $usuarios = @(Get-TargetUser)

    foreach ($r in "$env:ProgramFiles\iManage", "${env:ProgramFiles(x86)}\iManage", "$env:ProgramData\iManage", "$env:ProgramData\WorkSite",
                   'HKLM:\SOFTWARE\iManage', 'HKLM:\SOFTWARE\WorkSite', 'HKLM:\SOFTWARE\WOW6432Node\iManage', 'HKLM:\SOFTWARE\WOW6432Node\WorkSite') {
        Remove-Resto $r
    }
    foreach ($u in $usuarios) {
        foreach ($base in "$($u.Perfil)\AppData\Local", "$($u.Perfil)\AppData\Roaming") {
            foreach ($n in 'iManage', 'WorkSite', 'iManage Work', 'iManage Drive') { Remove-Resto "$base\$n" }
        }
        foreach ($n in 'iManage', 'WorkSite', 'Classes\iManage') { Remove-Resto "Registry::HKEY_USERS\$($u.Sid)\Software\$n" }
    }

    # Complementos de Office: todas las aplicaciones, no solo Outlook, Word y Excel.
    $raices = @('HKLM:\SOFTWARE\Microsoft\Office', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office') +
              @($usuarios | ForEach-Object { "Registry::HKEY_USERS\$($_.Sid)\Software\Microsoft\Office" })
    foreach ($a in @(Get-Item -Path ($raices | ForEach-Object { "$_\*\Addins\*" }) -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -match $Patron })) { Remove-Resto ($a.PSPath -replace '^.*?Registry::', 'Registry::') }

    foreach ($s in @(Get-CimInstance Win32_Service -ErrorAction SilentlyContinue | Where-Object { $_.PathName -match '\\iManage\\' })) {
        if ($PSCmdlet.ShouldProcess($s.Name, 'Eliminar servicio')) {
            & "$env:SystemRoot\System32\sc.exe" delete $s.Name | Out-Null
            Write-Log "Servicio eliminado: $($s.Name)" 'OK'
        }
    }
    foreach ($t in @(Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object { "$($_.TaskPath)$($_.TaskName)" -match $Patron })) {
        if ($PSCmdlet.ShouldProcess($t.TaskName, 'Eliminar tarea programada')) {
            try { $t | Unregister-ScheduledTask -Confirm:$false -ErrorAction Stop; Write-Log "Tarea eliminada: $($t.TaskName)" 'OK' }
            catch { Write-Log "No se pudo eliminar la tarea $($t.TaskName): $($_.Exception.Message)" 'WARN' }
        }
    }
}

Remove-Item -LiteralPath $script:TmpDir -Recurse -Force -Confirm:$false -WhatIf:$false -ErrorAction SilentlyContinue

$dur = [math]::Round($Reloj.Elapsed.TotalSeconds)
if ($WhatIfPreference) { Write-Log "FIN simulacion ($dur s): no se ha cambiado nada" 'OK'; $salida = 0 }
elseif ($quedan) {
    foreach ($q in $quedan) { Write-Log "SIN DESINSTALAR: $($q.DisplayName) $($q.DisplayVersion)" 'ERR' }
    Write-Log "FIN con errores ($dur s). Reinicia y vuelve a lanzarlo" 'ERR'; $salida = 1
}
elseif ($Reinicio) { Write-Log "FIN correcto ($dur s). Reinicia el equipo antes de reinstalar" 'WARN'; $salida = 3010 }
else { Write-Log "FIN correcto ($dur s)" 'OK'; $salida = 0 }
Write-Log "Log: $LogPath"
exit $salida
