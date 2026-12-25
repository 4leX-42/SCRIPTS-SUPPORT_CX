#Requires -Version 5.1

<#
.SYNOPSIS
    [ES] Rehace el perfil de Outlook clasico conservando los .pst y .ost y lo recrea con la misma cuenta. Borra OneAuth del usuario objetivo.
    [EN] Rebuilds the classic Outlook profile keeping .pst and .ost files and recreates it with the same account. Deletes the target user's OneAuth cache.
.DESCRIPTION
    Elimina por completo la cache OneAuth del usuario objetivo. Se regenera al iniciar sesion.

    Pensado para reconstruir desde cero los perfiles de Outlook cuando el
    cliente deja de recibir correo en la bandeja de entrada y no se localiza
    la causa.

    Acciones que realiza:
      1. Cierra Outlook Classic (outlook.exe) si esta en ejecucion.
      2. Lee las cuentas de correo de los perfiles ANTES de borrarlos
         (accounts.txt en la carpeta de log).
      3. Hace copia de seguridad (.reg) de cada clave ANTES de borrarla.
      4. Elimina perfiles y cuentas (ubicacion moderna y heredada del registro).
      5. Borra el valor DefaultProfile.
      6. Limpia la cache de Autodiscover (registro + archivos XML en disco).
      7. Limpia credenciales de Office/Outlook/Exchange del Administrador de
         credenciales de Windows (causa habitual de fallos de autenticacion).
      8. NO toca *.pst / *.ost ni ningun archivo de datos: los inventaria y
         los deja intactos.
      9. Recrea un perfil vacio, lo deja por defecto y abre Outlook con el:
           - Si la cuenta coincide con el UPN de Windows activa ZeroConfigExchange
             SOLO mientras se crea la cuenta: Outlook la configura sola y como
             mucho pide la contrasena. Despues se retira el valor.
           - Si no coincide, Outlook abre el asistente y el correo queda en el
             portapapeles (Ctrl+V + contrasena).
     10. Registra todas las acciones en un log.

.PARAMETER FullReset
    Ademas de lo anterior, elimina la clave COMPLETA de Outlook
    (HKCU\...\Office\<ver>\Outlook), borrando TODA la configuracion del
    cliente (vistas, barras, opciones, firmas configuradas en registro...).
    Usar solo si se quiere un reinicio total del cliente.

.PARAMETER ClearAutoComplete
    Vacia tambien la cache de autocompletado / destinatarios sugeridos
    (carpeta RoamCache). Por defecto se conserva.

.PARAMETER Email
    Cuenta con la que recrear el perfil. Si se omite se usa la cuenta del
    perfil por defecto que se borra; si no hay, la identidad de Office y por
    ultimo el UPN de Windows.

.PARAMETER ProfileName
    Nombre del perfil nuevo. Por defecto 'Outlook'.

.PARAMETER NoRecreate
    Solo limpia, sin crear el perfil nuevo ni abrir Outlook (comportamiento antiguo).

.PARAMETER WaitSeconds
    Tiempo maximo esperando a que Outlook cree la cuenta antes de retirar
    ZeroConfigExchange. Por defecto 600.

.PARAMETER Force
    No pide confirmacion interactiva. Util para despliegue desatendido.

.PARAMETER WhatIf
    Simulacion: registra lo que haria pero NO borra ni crea nada.

.PARAMETER TargetUser
    Usuario de Windows para OneAuth (DOMINIO\usuario o usuario). Si se omite,
    detecta la sesion interactiva. Las demas operaciones conservan su propio contexto.

.NOTES
    Contexto: usuario
    - EJECUTAR EN LA SESION DEL USUARIO AFECTADO. Las claves estan en HKCU
      (por usuario); si se ejecuta como otro usuario/admin se limpiaria el
      perfil equivocado. No ejecutar elevado: Outlook se abriria como admin.
    - NO requiere permisos de administrador.
    - El script muestra el usuario actual y la cuenta detectada al inicio.

.EXAMPLE
    # Simulacion (no borra nada, solo registra):
    powershell -ExecutionPolicy Bypass -File .\01-reset-outlook-profile.ps1 -WhatIf

.EXAMPLE
    # Limpieza estandar + perfil nuevo con la misma cuenta:
    powershell -ExecutionPolicy Bypass -File .\01-reset-outlook-profile.ps1

.EXAMPLE
    # Forzar la cuenta del perfil nuevo:
    powershell -ExecutionPolicy Bypass -File .\01-reset-outlook-profile.ps1 -Email nombre.apellido@dominio.com

.EXAMPLE
    # Reinicio total del cliente, sin preguntar:
    powershell -ExecutionPolicy Bypass -File .\01-reset-outlook-profile.ps1 -FullReset -Force
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [switch]$FullReset,
    [switch]$ClearAutoComplete,
    [string]$Email,
    [string]$ProfileName = 'Outlook',
    [switch]$NoRecreate,
    [int]$WaitSeconds = 600,
    [switch]$Force,
    [string]$TargetUser
)

# ---------------------------------------------------------------------------
# Preparacion: carpeta de trabajo, log y backup
# ---------------------------------------------------------------------------
$logFile = $null
$mailRx    = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','WARN','ERROR','OK','SKIP')] [string]$Level = 'INFO'
    )
    $line  = '{0} [{1}] {2}' -f (Get-Date -Format 'HH:mm:ss'), $Level.PadRight(5), $Message
    $color = switch ($Level) {
        'ERROR' { 'Red' }    'WARN' { 'Yellow' } 'OK' { 'Green' }
        'SKIP'  { 'DarkGray' } default { 'Gray' }
    }
    Write-Host $line -ForegroundColor $color
    if ($logFile -and -not $WhatIfPreference) { Add-Content -Path $logFile -Value $line -Encoding UTF8 }
}

# --- BEGIN OneAuth helper v1 ---
function Get-TargetUserProfile {
    param([string]$TargetUser)

    $currentIdentity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $currentSid = $currentIdentity.User.Value
    $currentSession = (Get-Process -Id $PID -ErrorAction Stop).SessionId
    $explorers = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue)
    $candidates = @(
        foreach ($explorer in $explorers) {
            try {
                $owner = Invoke-CimMethod -InputObject $explorer -MethodName GetOwner -ErrorAction Stop
                $ownerSid = Invoke-CimMethod -InputObject $explorer -MethodName GetOwnerSid -ErrorAction Stop
                if ($owner.ReturnValue -eq 0 -and $ownerSid.ReturnValue -eq 0 -and $owner.User -and $ownerSid.Sid) {
                    [pscustomobject]@{
                        UserName  = if ($owner.Domain) { "$($owner.Domain)\$($owner.User)" } else { $owner.User }
                        Sid       = $ownerSid.Sid
                        SessionId = [int]$explorer.SessionId
                    }
                }
            } catch { }
        }
    )
    $candidates = @($candidates | Sort-Object Sid, SessionId -Unique)
    $sessions = ($candidates | ForEach-Object { "$($_.UserName) (sesion $($_.SessionId))" }) -join ', '
    if (-not $sessions) { $sessions = 'ninguna con propietario identificado' }

    $matchesInScope = $candidates
    if ($TargetUser) {
        $matchesInScope = @($candidates | Where-Object {
            $_.UserName -eq $TargetUser -or ($_.UserName -split '\\')[-1] -eq $TargetUser
        })
        if ($matchesInScope.Count -eq 0 -and $candidates.Count -gt 0) {
            throw "OneAuth: -TargetUser '$TargetUser' no tiene una sesion detectada. Sesiones: $sessions."
        }
        if (@($matchesInScope | Select-Object -ExpandProperty Sid -Unique).Count -gt 1) {
            throw "OneAuth: indica -TargetUser con DOMINIO\usuario. Sesiones: $sessions."
        }
    }

    $selected = $null
    $here = @($matchesInScope | Where-Object { $_.SessionId -eq $currentSession })
    if ($here.Count -eq 1) {
        $selected = $here[0]
    } elseif ($matchesInScope.Count -eq 1) {
        $selected = $matchesInScope[0]
    } elseif (-not $TargetUser -or $candidates.Count -eq 0) {
        try {
            $consoleName = (Get-CimInstance Win32_ComputerSystem -ErrorAction Stop).UserName
            if ($consoleName -and (-not $TargetUser -or $consoleName -eq $TargetUser -or
                    ($consoleName -split '\\')[-1] -eq $TargetUser)) {
                $consoleSid = ([Security.Principal.NTAccount]$consoleName).Translate(
                    [Security.Principal.SecurityIdentifier]).Value
                $consoleSessions = @($candidates | Where-Object { $_.Sid -eq $consoleSid })
                if ($consoleSessions.Count -eq 1) {
                    $selected = $consoleSessions[0]
                } elseif ($candidates.Count -eq 0) {
                    $selected = [pscustomobject]@{
                        UserName  = $consoleName
                        Sid       = $consoleSid
                        SessionId = if ($consoleSid -eq $currentSid) { $currentSession } else { $null }
                    }
                }
            }
        } catch { }
    }

    if (-not $selected -and $matchesInScope.Count -gt 1) {
        throw "OneAuth: no se pudo elegir una sesion. Indica -TargetUser y ejecuta desde su sesion si hay varias para la misma cuenta. Sesiones: $sessions."
    }
    if (-not $selected -and $TargetUser -and $currentIdentity.Name -ne $TargetUser -and
            ($currentIdentity.Name -split '\\')[-1] -ne $TargetUser) {
        throw "OneAuth: no se pudo resolver -TargetUser '$TargetUser'. Sesiones: $sessions."
    }

    if ($selected) {
        $key = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$($selected.Sid)"
        $profileEntry = Get-ItemProperty -LiteralPath $key -Name ProfileImagePath -ErrorAction SilentlyContinue
        if ($profileEntry -and $profileEntry.ProfileImagePath) {
            $profilePath = [Environment]::ExpandEnvironmentVariables($profileEntry.ProfileImagePath)
            return [pscustomobject]@{
                UserName      = $selected.UserName
                Sid           = $selected.Sid
                ProfilePath   = $profilePath
                LocalAppData  = Join-Path $profilePath 'AppData\Local'
                SessionId     = $selected.SessionId
                SameAsCurrent = $selected.Sid -eq $currentSid
            }
        }
        if ($selected.Sid -ne $currentSid) {
            throw "OneAuth: no se encontro ProfileImagePath para $($selected.UserName) ($($selected.Sid))."
        }
    }

    [pscustomobject]@{
        UserName      = $currentIdentity.Name
        Sid           = $currentSid
        ProfilePath   = $env:USERPROFILE
        LocalAppData  = $env:LOCALAPPDATA
        SessionId     = if ($selected) { $selected.SessionId } else { $currentSession }
        SameAsCurrent = $true
    }
}

function Remove-OneAuthCache {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]$Target,
        [switch]$DryRun,
        [switch]$SkipProcessStop,
        [switch]$KeepOutlook,
        [scriptblock]$LogMessage = { param($message, $level) Write-Host "[$level] $message" }
    )

    try {
        $cachePath = Join-Path $Target.LocalAppData 'Microsoft\OneAuth' -ErrorAction Stop
        if (-not (Test-Path -LiteralPath $cachePath -ErrorAction Stop)) {
            & $LogMessage "OneAuth not present: $cachePath" 'INFO'
            return
        }
        if ($DryRun -or $WhatIfPreference) {
            & $LogMessage "[SIMULACION] OneAuth: borraria $cachePath" 'INFO'
            return
        }
        if (-not $PSCmdlet.ShouldProcess($cachePath, 'Cerrar aplicaciones de la sesion y borrar OneAuth')) { return }

        if (-not $SkipProcessStop) {
            if ($null -eq $Target.SessionId) {
                & $LogMessage 'OneAuth: no se pudo identificar la sesion para cerrar aplicaciones.' 'WARN'
            } else {
                $processNames = @('olk', 'OUTLOOK', 'ms-teams', 'msteams', 'Teams', 'WINWORD',
                    'EXCEL', 'POWERPNT', 'ONENOTE', 'MSACCESS', 'MSPUB', 'lync', 'OneDrive')
                if ($KeepOutlook) { $processNames = @($processNames | Where-Object { $_ -notin 'OUTLOOK', 'olk' }) }
                $lockers = Get-Process -Name $processNames -ErrorAction SilentlyContinue |
                    Where-Object { $_.SessionId -eq $Target.SessionId }
                foreach ($locker in $lockers) {
                    try {
                        Stop-Process -InputObject $locker -Force -Confirm:$false -ErrorAction Stop
                    } catch {
                        & $LogMessage "OneAuth: no se pudo cerrar el proceso $($locker.Id): $($_.Exception.Message)" 'WARN'
                    }
                }
            }
        }

        for ($attempt = 1; $attempt -le 3; $attempt++) {
            $reason = 'la carpeta sigue presente'
            try {
                Remove-Item -LiteralPath $cachePath -Recurse -Force -Confirm:$false -ErrorAction Stop
            } catch {
                $reason = $_.Exception.Message
            }
            if (-not (Test-Path -LiteralPath $cachePath -ErrorAction Stop)) {
                & $LogMessage "OneAuth OK: $cachePath" 'OK'
                return
            }
            if ($attempt -lt 3) { Start-Sleep -Seconds 2 }
        }
        & $LogMessage "OneAuth FAIL: $cachePath ($reason)" 'WARN'
    } catch {
        & $LogMessage "OneAuth FAIL: $($_.Exception.Message)" 'WARN'
    }
}
# --- END OneAuth helper v1 ---

try {
    $oneAuthTarget = Get-TargetUserProfile
    if ($TargetUser) {
        $requested = Get-TargetUserProfile -TargetUser $TargetUser
        if ($requested.Sid -ne $oneAuthTarget.Sid) {
            throw 'El usuario indicado no coincide con el de la sesion interactiva.'
        }
    }
    if (-not $oneAuthTarget.SameAsCurrent) {
        throw 'El PowerShell actual pertenece a otra cuenta.'
    }
} catch {
    Write-Log "$($_.Exception.Message) Ejecuta el script en el PowerShell normal del usuario afectado, sin elevar." 'ERROR'
    exit 1
}

$stamp     = Get-Date -Format 'yyyyMMdd_HHmmss'
$logDir    = Join-Path $env:TEMP "Outlook-Cleanup_$stamp"
$backupDir = Join-Path $logDir 'registry-backup'
$logFile   = Join-Path $logDir 'cleanup.log'
if (-not $WhatIfPreference) {
    New-Item -ItemType Directory -Path $backupDir -Force -ErrorAction Stop | Out-Null
}

# ---------------------------------------------------------------------------
# Helpers de registro (con backup previo y soporte -WhatIf)
# ---------------------------------------------------------------------------
function Backup-RegKey {
    param([string]$Path)            # Ruta estilo PowerShell: HKCU:\Software\...
    if (-not (Test-Path $Path)) { return }
    $regPath = $Path.Replace(':', '')                       # -> HKCU\Software\...
    $safe    = ($Path -replace '[:\\]', '_')
    $out     = Join-Path $backupDir "$safe.reg"
    & reg.exe export "$regPath" "$out" /y *> $null
    if (Test-Path $out) { Write-Log "Backup -> $out" 'INFO' }
}

function Remove-RegKey {
    param([string]$Path, [string]$Desc)
    if (-not (Test-Path $Path)) { Write-Log "Omitido (no existe): $Desc" 'SKIP'; return }
    if ($WhatIfPreference)      { Write-Log "[SIMULACION] Eliminaria: $Desc" 'INFO'; return }
    Backup-RegKey -Path $Path
    try {
        Remove-Item -Path $Path -Recurse -Force -ErrorAction Stop
        Write-Log "Eliminado: $Desc" 'OK'
    } catch {
        Write-Log "Error al eliminar ${Desc}: $($_.Exception.Message)" 'ERROR'
    }
}

function Remove-RegValue {
    param([string]$Path, [string]$Name, [string]$Desc)
    if (-not (Test-Path $Path)) { Write-Log "Omitido (no existe ruta): $Desc" 'SKIP'; return }
    if ($null -eq (Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue)) {
        Write-Log "Omitido (no existe valor): $Desc" 'SKIP'; return
    }
    if ($WhatIfPreference) { Write-Log "[SIMULACION] Borraria valor: $Desc" 'INFO'; return }
    Backup-RegKey -Path $Path
    try {
        Remove-ItemProperty -Path $Path -Name $Name -Force -ErrorAction Stop
        Write-Log "Valor borrado: $Desc" 'OK'
    } catch {
        Write-Log "Error en valor ${Desc}: $($_.Exception.Message)" 'ERROR'
    }
}

# ---------------------------------------------------------------------------
# Helpers de cuentas
# ---------------------------------------------------------------------------
function ConvertFrom-RegText {
    param($Value)
    # MAPI guarda 'Account Name' / 'Email' como REG_BINARY UTF-16LE terminado en nulo
    if ($Value -is [byte[]]) { return [Text.Encoding]::Unicode.GetString($Value).Trim([char]0).Trim() }
    if ($null -ne $Value)    { return ([string]$Value).Trim() }
    return ''
}

function Get-OutlookAccounts {
    param([string[]]$Roots)
    $list = @(); $i = 0
    foreach ($root in $Roots) {
        $def = (Get-ItemProperty -Path $root -Name 'DefaultProfile' -ErrorAction SilentlyContinue).DefaultProfile
        foreach ($p in (Get-ChildItem -Path "$root\Profiles" -ErrorAction SilentlyContinue)) {
            $accRoot = Join-Path $p.PSPath '9375CFF0413111d3B88A00104B2A6676'
            foreach ($a in (Get-ChildItem -Path $accRoot -ErrorAction SilentlyContinue)) {
                $props = Get-ItemProperty -Path $a.PSPath -ErrorAction SilentlyContinue
                if (-not $props) { continue }
                foreach ($n in @('Account Name', 'Email')) {
                    $mail = ConvertFrom-RegText $props.$n
                    if ($mail -notmatch $mailRx) { continue }
                    $i++
                    $list += New-Object psobject -Property @{
                        Email    = $mail.ToLower()
                        Profile  = $p.PSChildName
                        Default  = ($p.PSChildName -eq $def)
                        Exchange = ((ConvertFrom-RegText $props.clsid) -eq '{ED475418-B0D6-11D2-8C3B-00104B2A6676}')
                        Order    = $i
                    }
                    break
                }
            }
        }
    }
    $seen = @{}
    $list | Sort-Object @{ Expression = { -not $_.Default } }, @{ Expression = { -not $_.Exchange } }, Order |
        Where-Object { if ($seen.ContainsKey($_.Email)) { $false } else { $seen[$_.Email] = 1; $true } }
}

# ---------------------------------------------------------------------------
# Deteccion previa: versiones de Office y cuentas (solo lectura)
# ---------------------------------------------------------------------------
$officeRoots = @()
$officeBase  = 'HKCU:\Software\Microsoft\Office'
if (Test-Path $officeBase) {
    $officeRoots = @(Get-ChildItem $officeBase -ErrorAction SilentlyContinue |
        Where-Object { $_.PSChildName -match '^\d+\.\d+$' -and (Test-Path "$officeBase\$($_.PSChildName)\Outlook") } |
        Sort-Object { [version]$_.PSChildName } -Descending |
        ForEach-Object { "$officeBase\$($_.PSChildName)\Outlook" })
}
$mainVer  = if ($officeRoots) { Split-Path (Split-Path $officeRoots[0] -Parent) -Leaf } else { '16.0' }
$accounts = @(Get-OutlookAccounts -Roots $officeRoots)

$upn = ''
try { $upn = ([string](& whoami.exe /upn 2>$null)).Trim().ToLower() } catch { }
if ($upn -notmatch $mailRx) { $upn = '' }

$emailSource = 'parametro -Email'
if (-not $Email -and $accounts) { $Email = $accounts[0].Email; $emailSource = "perfil '$($accounts[0].Profile)'" }
if (-not $Email) {
    $Email = Get-ChildItem "$officeBase\$mainVer\Common\Identity\Identities" -ErrorAction SilentlyContinue |
        ForEach-Object { (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).EmailAddress } |
        Where-Object { $_ -match $mailRx } | Select-Object -First 1
    $emailSource = 'identidad de Office'
}
if (-not $Email -and $upn) { $Email = $upn; $emailSource = 'UPN de Windows' }
if ($Email) { $Email = $Email.Trim().ToLower() }

# ---------------------------------------------------------------------------
# Cabecera y confirmacion
# ---------------------------------------------------------------------------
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

if (-not $WhatIfPreference) { Open-Ui 'Rehacer perfil Outlook' @('confirmar', 'cerrar', 'cuentas', 'perfiles', 'autodiscover', 'credenciales', 'datos', 'perfil nuevo') }
try {
Enter-UiStep 'confirmar'
Write-Host ''
Write-Host '===========================================================' -ForegroundColor Cyan
Write-Host '   LIMPIEZA DE PERFILES Y CUENTAS - OUTLOOK CLASSIC' -ForegroundColor Cyan
Write-Host '===========================================================' -ForegroundColor Cyan
Write-Host ''
Write-Log "Usuario actual : $env:USERDOMAIN\$env:USERNAME" 'INFO'
Write-Log "Equipo         : $env:COMPUTERNAME" 'INFO'
Write-Log "Carpeta de log : $logDir" 'INFO'
Write-Log "Modo FullReset : $($FullReset.IsPresent)  |  AutoComplete: $($ClearAutoComplete.IsPresent)  |  WhatIf: $($WhatIfPreference)" 'INFO'
foreach ($a in $accounts) {
    Write-Log ("Cuenta detectada: {0}  (perfil '{1}'{2})" -f $a.Email, $a.Profile, $(if ($a.Default) { ', por defecto' } else { '' })) 'INFO'
}
if ($NoRecreate)  { Write-Log 'Perfil nuevo   : NO (-NoRecreate)' 'INFO' }
elseif ($Email)   { Write-Log "Perfil nuevo   : '$ProfileName' con $Email  [origen: $emailSource]" 'INFO' }
else              { Write-Log "Perfil nuevo   : '$ProfileName' vacio (no se detecto ninguna cuenta)" 'WARN' }
Write-Host ''
Write-Host 'Se CONSERVAN los archivos de datos (.pst / .ost).' -ForegroundColor Green
Write-Host 'Se ELIMINAN perfiles, cuentas, Autodiscover, credenciales cacheadas y OneAuth.' -ForegroundColor Yellow
Write-Host ''

if (-not $Force -and -not $WhatIfPreference) {
    Write-Host "Verifica que el usuario de arriba ($env:USERNAME) es el AFECTADO." -ForegroundColor Yellow
    $answer = Read-Host 'Continuar con la limpieza? (S/N)'
    if ($answer -notmatch '^[sSyY]$') {
        Write-Log 'Cancelado por el usuario.' 'WARN'
        return
    }
}

# ---------------------------------------------------------------------------
# 1. Cerrar Outlook Classic
# ---------------------------------------------------------------------------
Enter-UiStep 'cerrar'
Write-Log '--- 1. Cerrando Outlook Classic ---' 'INFO'
$procs = Get-Process -Name 'outlook' -ErrorAction SilentlyContinue
if (-not $procs) {
    Write-Log 'Outlook no esta en ejecucion.' 'SKIP'
} elseif ($WhatIfPreference) {
    Write-Log "[SIMULACION] Cerraria Outlook (PID: $($procs.Id -join ', '))" 'INFO'
} else {
    Write-Log "Cerrando Outlook (PID: $($procs.Id -join ', '))..." 'INFO'
    $procs | ForEach-Object { $_.CloseMainWindow() | Out-Null }   # cierre limpio
    Start-Sleep -Seconds 3
    $procs = Get-Process -Name 'outlook' -ErrorAction SilentlyContinue
    if ($procs) {
        Write-Log 'Cierre limpio fallido. Forzando cierre...' 'WARN'
        $procs | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2
    }
    if (Get-Process -Name 'outlook' -ErrorAction SilentlyContinue) {
        Write-Log 'NO se pudo cerrar Outlook. Cierralo manualmente y reintenta.' 'ERROR'
        exit 1
    } else {
        Write-Log 'Outlook cerrado.' 'OK'
    }
}

# ---------------------------------------------------------------------------
# 2. Versiones y cuentas (guardadas antes de borrar nada)
# ---------------------------------------------------------------------------
Enter-UiStep 'cuentas'
Write-Log '--- 2. Versiones de Outlook y cuentas de los perfiles ---' 'INFO'
foreach ($root in $officeRoots) { Write-Log "Detectado: $root" 'INFO' }
if (-not $officeRoots) { Write-Log 'No se detectaron claves de Outlook bajo Office.' 'WARN' }
$accFile = Join-Path $logDir 'accounts.txt'
if ($accounts) {
    if (-not $WhatIfPreference) {
        $accounts | ForEach-Object { "{0}`t{1}`t{2}" -f $_.Email, $_.Profile, $(if ($_.Default) { 'default' } else { '' }) } |
            Set-Content -Path $accFile -Encoding UTF8 -ErrorAction Stop
        Write-Log "Cuentas guardadas en $accFile" 'OK'
    }
    if ($accounts.Count -gt 1) {
        Write-Log "Solo se recrea la principal. Anadir a mano: $(($accounts | Select-Object -Skip 1 | ForEach-Object { $_.Email }) -join ', ')" 'WARN'
    }
} else {
    Write-Log 'No se encontraron cuentas en los perfiles actuales.' 'SKIP'
}

# ---------------------------------------------------------------------------
# 3. Eliminar perfiles, cuentas, DefaultProfile y Autodiscover por version
# ---------------------------------------------------------------------------
Enter-UiStep 'perfiles'
Write-Log '--- 3. Eliminando perfiles, cuentas y Autodiscover (registro) ---' 'INFO'
foreach ($root in $officeRoots) {
    Write-Log "Procesando: $root" 'INFO'
    Remove-RegKey   -Path "$root\Profiles"     -Desc "Perfiles y cuentas ($root\Profiles)"
    Remove-RegKey   -Path "$root\AutoDiscover" -Desc "Cache Autodiscover ($root\AutoDiscover)"
    Remove-RegValue -Path $root -Name 'DefaultProfile' -Desc "DefaultProfile ($root)"
    if ($FullReset) {
        Remove-RegKey -Path $root -Desc "Clave Outlook COMPLETA ($root)  [FullReset]"
    }
}

# Ubicacion heredada de perfiles (Outlook antiguo / MAPI clasico)
$legacy = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles'
Remove-RegKey -Path $legacy -Desc 'Perfiles heredados (Windows Messaging Subsystem)'

# ---------------------------------------------------------------------------
# 4. Borrar archivos XML de cache de Autodiscover en disco
#    (solo *.xml de autodiscover; NUNCA .pst/.ost)
# ---------------------------------------------------------------------------
Enter-UiStep 'autodiscover'
Write-Log '--- 4. Limpiando cache de Autodiscover en disco ---' 'INFO'
$outlookData = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'
if (Test-Path $outlookData) {
    $xmlFiles = Get-ChildItem -Path $outlookData -Filter '*autodiscover*.xml' -File -ErrorAction SilentlyContinue
    if (-not $xmlFiles) {
        Write-Log 'Sin archivos XML de Autodiscover en cache.' 'SKIP'
    }
    foreach ($f in $xmlFiles) {
        if ($WhatIfPreference) { Write-Log "[SIMULACION] Borraria XML: $($f.Name)" 'INFO'; continue }
        try {
            Remove-Item $f.FullName -Force -ErrorAction Stop
            Write-Log "XML Autodiscover borrado: $($f.Name)" 'OK'
        } catch {
            Write-Log "Error al borrar $($f.Name): $($_.Exception.Message)" 'ERROR'
        }
    }
} else {
    Write-Log "Carpeta no encontrada: $outlookData" 'SKIP'
}

# ---------------------------------------------------------------------------
# 5. Limpiar credenciales cacheadas (Administrador de credenciales Windows)
#    Causa muy habitual de fallos de autenticacion / no recibir correo.
# ---------------------------------------------------------------------------
Enter-UiStep 'credenciales'
Write-Log '--- 5. Limpiando credenciales de Office/Outlook/Exchange ---' 'INFO'
try {
    Remove-OneAuthCache -Target $oneAuthTarget -LogMessage { param($message, $level); Write-Log $message $level }
} catch {
    Write-Log "OneAuth FAIL: $($_.Exception.Message)" 'WARN'
}

$credPatterns = @('MicrosoftOffice', 'Outlook', 'Exchange', 'outlook.office365.com', 'autodiscover', 'msoidssp')
try {
    $targets = cmdkey /list |
        Select-String -Pattern 'Target:' |
        ForEach-Object { ($_ -replace '.*Target:\s*', '').Trim() } |
        Where-Object { $_ }
    $matched = $targets | Where-Object {
        $t = $_; ($credPatterns | Where-Object { $t -match [regex]::Escape($_) })
    }
    if (-not $matched) {
        Write-Log 'No se encontraron credenciales relacionadas.' 'SKIP'
    }
    foreach ($t in $matched) {
        if ($WhatIfPreference) { Write-Log "[SIMULACION] Borraria credencial: $t" 'INFO'; continue }
        & cmdkey "/delete:$t" *> $null
        if ($LASTEXITCODE -eq 0) { Write-Log "Credencial borrada: $t" 'OK' }
        else                     { Write-Log "No se pudo borrar credencial: $t" 'WARN' }
    }
} catch {
    Write-Log "Error procesando credenciales: $($_.Exception.Message)" 'WARN'
}

# ---------------------------------------------------------------------------
# 6. (Opcional) Vaciar cache de autocompletado / destinatarios (RoamCache)
# ---------------------------------------------------------------------------
if ($ClearAutoComplete) {
    Enter-UiStep 'autocompletado'
    Write-Log '--- 6. Vaciando cache de autocompletado (RoamCache) ---' 'INFO'
    $roam = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook\RoamCache'
    if (Test-Path $roam) {
        if ($WhatIfPreference) {
            Write-Log '[SIMULACION] Vaciaria RoamCache' 'INFO'
        } else {
            try {
                Get-ChildItem -LiteralPath $roam -File -ErrorAction Stop | Remove-Item -Force -ErrorAction Stop
                Write-Log 'RoamCache (autocompletado) vaciada.' 'OK'
            } catch {
                Write-Log "Error en RoamCache: $($_.Exception.Message)" 'WARN'
            }
        }
    } else {
        Write-Log 'RoamCache no encontrada.' 'SKIP'
    }
}

# ---------------------------------------------------------------------------
# 7. Inventario de archivos de datos (SE CONSERVAN, no se tocan)
# ---------------------------------------------------------------------------
Enter-UiStep 'datos'
Write-Log '--- 7. Inventario de archivos de datos (SE CONSERVAN) ---' 'INFO'
$dataDirs = @(
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'),
    (Join-Path $env:USERPROFILE  'Documents\Outlook Files'),
    (Join-Path $env:USERPROFILE  'Documents')
) | Select-Object -Unique

$dataFiles = @()
foreach ($d in $dataDirs) {
    if (Test-Path $d) {
        $dataFiles += Get-ChildItem -Path $d -Include '*.pst', '*.ost' -File -Recurse -ErrorAction SilentlyContinue
    }
}
$dataFiles = $dataFiles | Sort-Object FullName -Unique
if ($dataFiles) {
    foreach ($f in $dataFiles) {
        Write-Log ('  CONSERVADO: {0} ({1:N1} MB)' -f $f.FullName, ($f.Length / 1MB)) 'INFO'
    }
} else {
    Write-Log '  No se encontraron .pst/.ost en las rutas habituales.' 'WARN'
}

# ---------------------------------------------------------------------------
# 8. Recrear perfil y abrir Outlook con la cuenta detectada
# ---------------------------------------------------------------------------
$recreated = $false
if (-not $NoRecreate) {
    Enter-UiStep 'perfil nuevo'
    Write-Log '--- 8. Recreando perfil de Outlook ---' 'INFO'
    $olRoot   = "$officeBase\$mainVer\Outlook"
    $newProf  = "$olRoot\Profiles\$ProfileName"
    $adKey    = "$olRoot\AutoDiscover"
    $policy = Get-ItemProperty "HKCU:\Software\Policies\Microsoft\Office\$mainVer\Outlook\AutoDiscover" -ErrorAction SilentlyContinue
    $polZero = $policy -and ($policy.ZeroConfigExchange -eq 1)
    $policySet = $policy -and $policy.PSObject.Properties['ZeroConfigExchange']
    $useZero = (-not $policySet) -and $Email -and $upn -and ($Email -eq $upn)
    $olExe    = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE' -ErrorAction SilentlyContinue).'(default)'
    if (-not $olExe -or -not (Test-Path $olExe)) { $olExe = 'outlook.exe' }

    if     ($polZero) { Write-Log 'ZeroConfigExchange ya llega por directiva: Outlook configurara la cuenta solo.' 'INFO' }
    elseif ($useZero) { Write-Log "La cuenta coincide con el UPN de Windows: configuracion automatica (ZeroConfigExchange temporal)." 'INFO' }
    elseif ($Email -and -not $upn) { Write-Log 'Equipo sin UPN de dominio: se abrira el asistente con el correo en el portapapeles.' 'INFO' }
    elseif ($Email)   { Write-Log "La cuenta no coincide con el UPN ($upn): se abrira el asistente con el correo en el portapapeles." 'INFO' }

    if ($WhatIfPreference) {
        Write-Log "[SIMULACION] Crearia $newProf y DefaultProfile='$ProfileName'" 'INFO'
        if ($useZero) { Write-Log "[SIMULACION] Pondria ZeroConfigExchange=1 en $adKey hasta que se cree la cuenta" 'INFO' }
        Write-Log "[SIMULACION] Abriria: $olExe /profile `"$ProfileName`"" 'INFO'
    } else {
        try {
            New-Item -Path $newProf -Force -ErrorAction Stop | Out-Null
            Set-ItemProperty -Path $olRoot -Name 'DefaultProfile' -Value $ProfileName -Type String -ErrorAction Stop
            Write-Log "Perfil vacio creado y por defecto: $ProfileName" 'OK'
            $recreated = $true
        } catch {
            Write-Log "Error creando el perfil: $($_.Exception.Message)" 'ERROR'
        }
    }

    if ($recreated) {
        $temporaryZero = $false
        try {
            if ($useZero) {
                if (-not (Test-Path -LiteralPath $adKey)) {
                    New-Item -Path $adKey -Force -ErrorAction Stop | Out-Null
                }
                $settings = Get-ItemProperty -LiteralPath $adKey -ErrorAction Stop
                if (-not $settings.PSObject.Properties['ZeroConfigExchange']) {
                    New-ItemProperty -LiteralPath $adKey -Name ZeroConfigExchange -Value 1 -PropertyType DWord -ErrorAction Stop | Out-Null
                    $temporaryZero = $true
                }
            }
            if ($Email) {
                try { Set-Clipboard -Value $Email -ErrorAction Stop; Write-Log "Correo copiado al portapapeles: $Email" 'OK' }
                catch { Write-Log "No se pudo copiar el correo: $($_.Exception.Message)" 'WARN' }
            }
            Start-Process -FilePath $olExe -ArgumentList '/profile', ('"{0}"' -f $ProfileName) -ErrorAction Stop
            Write-Log 'Outlook abierto con el perfil nuevo.' 'OK'

            if ($temporaryZero) {
                Write-Log "Esperando a que Outlook cree la cuenta (max $WaitSeconds s)." 'INFO'
                $deadline = (Get-Date).AddSeconds($WaitSeconds)
                $created = $false
                do {
                    $created = [bool](Get-OutlookAccounts -Roots $olRoot | Where-Object {
                        $_.Profile -eq $ProfileName -and $_.Email -eq $Email
                    } | Select-Object -First 1)
                    if ($created -or -not (Get-Process -Name 'outlook' -ErrorAction SilentlyContinue)) { break }
                    $remaining = ($deadline - (Get-Date)).TotalMilliseconds
                    if ($remaining -le 0) { break }
                    Start-Sleep -Milliseconds ([int][Math]::Min(2000, [Math]::Ceiling($remaining)))
                } while ((Get-Date) -lt $deadline)
                if ($created) { Write-Log "Cuenta creada en el perfil '$ProfileName'." 'OK' }
                else { Write-Log 'Outlook no creo la cuenta a tiempo. Si hace falta el asistente, reabre Outlook y pega el correo.' 'WARN' }
            }
        } catch {
            Write-Log "No se pudo completar el inicio de Outlook: $($_.Exception.Message)" 'ERROR'
        } finally {
            if ($temporaryZero) {
                try {
                    $settings = Get-ItemProperty -LiteralPath $adKey -ErrorAction Stop
                    if ($settings.PSObject.Properties['ZeroConfigExchange']) {
                        Remove-ItemProperty -LiteralPath $adKey -Name ZeroConfigExchange -Force -ErrorAction Stop
                    }
                    Write-Log 'ZeroConfigExchange temporal retirado.' 'OK'
                } catch {
                    Write-Log "No se pudo retirar ZeroConfigExchange temporal: $($_.Exception.Message)" 'ERROR'
                }
            }
        }
    }
}

# ---------------------------------------------------------------------------
# Resumen final
# ---------------------------------------------------------------------------
Enter-UiEnd
Write-Host ''
Write-Host '===========================================================' -ForegroundColor Cyan
Write-Log 'LIMPIEZA FINALIZADA.' 'OK'
Write-Host "  Log           : $logFile" -ForegroundColor Cyan
Write-Host "  Backups (.reg): $backupDir" -ForegroundColor Cyan
Write-Host '===========================================================' -ForegroundColor Cyan
Write-Host ''
if ($recreated -and $Email) {
    Write-Host "SIGUIENTE PASO: en Outlook, si pide la cuenta pega $Email (Ctrl+V)" -ForegroundColor Green
    Write-Host 'y escribe la contrasena. Si solo pide la contrasena, introducirla.' -ForegroundColor Green
} elseif ($recreated) {
    Write-Host 'SIGUIENTE PASO: en Outlook, escribe el correo del usuario y la contrasena.' -ForegroundColor Green
} else {
    Write-Host 'SIGUIENTE PASO: abrir Outlook -> asistente de nuevo perfil,' -ForegroundColor Green
    Write-Host 'o crear el perfil desde Panel de control > Mail (Correo).' -ForegroundColor Green
}
Write-Host 'Para revertir el registro: doble clic en los .reg de backup.' -ForegroundColor Green
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
