<#
.SYNOPSIS
    [ES] Arregla el inicio de sesion de Teams cuando se queda en bucle o no autentica. Borra OneAuth del usuario objetivo.
    [EN] Fixes Teams sign-in when it loops or fails to authenticate. Deletes the target user's OneAuth cache.
.DESCRIPTION
    Elimina por completo la carpeta OneAuth del usuario objetivo. Se regenera al iniciar sesion.

    Soluciona el problema de "login atascado" en Microsoft Teams (Teams nuevo y clasico)
    cuando el usuario introduce credenciales pero el proceso se queda bloqueado y no completa.

    No se limita a borrar la cache: investiga el estado del sistema y corrige TODOS los
    componentes que suelen provocar un inicio de sesion atascado:

      - Procesos bloqueados de Teams / Update / WebView2.
      - Cache de Teams nuevo (paquete MSTeams) y Teams clasico (%APPDATA%).
      - Datos de WebView2 (EBWebView) usados por Teams nuevo.
      - Tokens de autenticacion WAM / TokenBroker.
      - Pila de identidad de Microsoft: IdentityCRL y OneAuth.
      - Credenciales atascadas en el Administrador de credenciales de Windows.
      - Identidad de Office / Microsoft 365 (registro HKCU).
      - Claves de registro de Teams y autenticacion.
      - Archivos temporales de Teams.
      - Higiene de red (cache DNS) y verificaciones de hora del sistema y hosts.
      - (Opcional) Re-registro/reparacion del paquete de Teams nuevo.

    Diseno orientado a maxima compatibilidad y resistencia en equipos lentos o con
    PowerShell inestable:
      - Compatible con Windows PowerShell 5.1 (el que trae Windows 11) y con PowerShell 7.
      - Sin modulos externos ni dependencias (usa cmdlets nativos + cmdkey/reg/dsregcmd).
      - Control de errores exhaustivo: cada accion va en try/catch y NUNCA detiene el script.
      - Verifica la existencia/estado de cada elemento ANTES de actuar y comprueba el
        resultado DESPUES.
      - Adaptativo: detecta version de Windows, Teams nuevo vs clasico, estado de union a
        Azure AD, y solo actua sobre lo que existe.
      - Copias de seguridad automaticas de claves de registro y de la lista de credenciales.
      - Modo simulacion (-DryRun) que muestra que se haria SIN borrar nada.

    IMPORTANTE - PERFIL DE USUARIO:
      Casi todo el problema vive en el perfil del USUARIO afectado (HKCU, %LOCALAPPDATA%,
      %APPDATA%). EJECUTA ESTE SCRIPT INICIANDO SESION COMO EL USUARIO AFECTADO Y SIN ELEVAR.
      Si se ejecuta "como administrador" con otra cuenta, se limpiaria el perfil equivocado.
      Los pocos pasos que requieren admin (sincronizar hora) se omiten con aviso si no hay
      privilegios; el resto funciona sin elevacion.

.PARAMETER DryRun
    Modo simulacion. Muestra exactamente que se cerraria/eliminaria pero NO realiza ningun
    cambio. RECOMENDADO para la primera ejecucion de prueba.

.PARAMETER Force
    Omite la pregunta de confirmacion interactiva (uso desatendido). Ignorado en -DryRun.

.PARAMETER Aggressive
    Habilita acciones mas amplias y potencialmente intrusivas:
      - Reset completo del WAM/AAD BrokerPlugin (cierra la sesion de TODAS las apps que
        usan cuentas de trabajo/Microsoft, no solo Teams; requiere reinicio despues).
      - Borrado completo (no solo cache) de las carpetas de datos de Teams.
      - Eliminacion de credenciales MSA/SSO genericas (virtualapp/didlogical, SSO_POP_Device).
    Usar solo si el modo normal no resuelve el bloqueo.

.PARAMETER IncludeOutlook
    Cierra Outlook y OneDrive al inicio de la reparacion. Si existe OneAuth, su limpieza
    puede cerrar Outlook, Office y OneDrive durante la fase de identidad.

.PARAMETER RepairTeams
    Tras la limpieza, intenta re-registrar/reparar el paquete de Teams nuevo (si esta
    instalado) para regenerar archivos danados.

.PARAMETER LogPath
    Carpeta donde guardar el log y las copias de seguridad. Por defecto se crea una carpeta
    con marca de tiempo en %TEMP%.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-TeamsLogin.ps1 -DryRun
    Prueba segura: muestra todo lo que se haria sin tocar nada. EJECUTAR ESTO PRIMERO.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-TeamsLogin.ps1
    Ejecucion normal con confirmacion y copias de seguridad.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-TeamsLogin.ps1 -Aggressive -RepairTeams -Force
    Reparacion profunda y desatendida (reiniciar el equipo al terminar).

.PARAMETER TargetUser
    Usuario de Windows para OneAuth (DOMINIO\usuario o usuario). Si se omite,
    detecta la sesion interactiva. Las demas operaciones conservan su propio contexto.

.NOTES
    Contexto: usuario
    Autor : Generado para Andersen (entorno corporativo).
    Compat: Windows 11, Windows PowerShell 5.1 / PowerShell 7+.
    Forma de uso recomendada en equipos problematicos: GUARDAR este .ps1 y ejecutarlo con
    -File (no pegar el contenido en la consola). Ejemplo:
        powershell -NoProfile -ExecutionPolicy Bypass -File "C:\ruta\Repair-TeamsLogin.ps1" -DryRun
#>

[CmdletBinding()]
param(
    [switch]$DryRun,
    [switch]$Force,
    [switch]$Aggressive,
    [switch]$IncludeOutlook,
    [switch]$RepairTeams,
    [string]$LogPath,
    [string]$TargetUser
)

# ============================================================================
#  CONFIGURACION GLOBAL Y ARRANQUE RESILIENTE
# ============================================================================
# No detener nunca el script ante un error no controlado: cada paso gestiona el suyo.
$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'   # evita barras de progreso lentas en equipos flojos
$script:DryRun         = [bool]$DryRun

# Contadores para el resumen final (hashtable normal: el incremento ++ es 100% fiable)
$script:Stats = @{
    Removed   = 0
    Skipped   = 0
    Warnings  = 0
    Errors    = 0
}

# --- Resolver carpeta de log/backup ---------------------------------------
try {
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
} catch {
    $stamp = 'run'
}
if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $base = $env:TEMP
    if ([string]::IsNullOrWhiteSpace($base)) { $base = $env:LOCALAPPDATA }
    if ([string]::IsNullOrWhiteSpace($base)) { $base = 'C:\Windows\Temp' }
    $script:BackupDir = Join-Path $base ("TeamsLoginFix_" + $stamp)
} else {
    $script:BackupDir = $LogPath
}
try {
    if (-not (Test-Path -LiteralPath $script:BackupDir)) {
        New-Item -ItemType Directory -Path $script:BackupDir -Force -ErrorAction Stop | Out-Null
    }
} catch {
    # Fallback final si no se puede crear: usar carpeta temporal del sistema
    $script:BackupDir = 'C:\Windows\Temp'
}
$script:LogFile = Join-Path $script:BackupDir 'Repair-TeamsLogin.log'

# ============================================================================
#  FUNCIONES AUXILIARES
# ============================================================================

function Write-Log {
    <#  Escribe en consola (con color) y en el archivo de log. Nunca lanza excepcion. #>
    param(
        [string]$Message,
        [ValidateSet('INFO','OK','WARN','ERROR','STEP','DRYRUN','HEAD')]
        [string]$Level = 'INFO'
    )
    $ts = ''
    try { $ts = (Get-Date).ToString('HH:mm:ss') } catch { $ts = '--:--:--' }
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
    $bar = ('-' * 70)
    Write-Log $bar 'HEAD'
    Write-Log $Title 'STEP'
    Write-Log $bar 'HEAD'
}

function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $pr = New-Object Security.Principal.WindowsPrincipal($id)
        return $pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        return $false
    }
}

function Test-PathSafe {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    try { return (Test-Path -LiteralPath $Path) } catch { return $false }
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

function Remove-ItemSafe {
    <#
        Elimina una ruta de forma segura:
        - Verifica existencia antes de actuar.
        - En -DryRun solo informa.
        - -ContentsOnly borra el contenido pero conserva la carpeta raiz.
        - Verifica el resultado y reporta archivos bloqueados sin abortar.
    #>
    param(
        [string]$Path,
        [switch]$ContentsOnly,
        [string]$Label
    )
    if ([string]::IsNullOrWhiteSpace($Label)) { $Label = $Path }
    if ([string]::IsNullOrWhiteSpace($Path))  { return }

    if (-not (Test-PathSafe $Path)) {
        Write-Log "No existe (omitido): $Label" 'INFO'
        $script:Stats.Skipped++
        return
    }

    if ($script:DryRun) {
        if ($ContentsOnly) { Write-Log "[SIMULACION] Se vaciaria: $Label" 'DRYRUN' }
        else               { Write-Log "[SIMULACION] Se eliminaria: $Label" 'DRYRUN' }
        return
    }

    try {
        if ($ContentsOnly) {
            $children = @()
            try { $children = Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue } catch {}
            $failed = 0
            foreach ($c in $children) {
                try {
                    Remove-Item -LiteralPath $c.FullName -Recurse -Force -ErrorAction Stop
                } catch {
                    $failed++
                    Write-Log "Bloqueado/no borrado: $($c.FullName) ($($_.Exception.Message))" 'WARN'
                }
            }
            if ($failed -eq 0) { Write-Log "Vaciado: $Label" 'OK'; $script:Stats.Removed++ }
            else               { Write-Log "Vaciado parcial: $Label ($failed elementos en uso)" 'WARN' }
        } else {
            Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
            if (Test-PathSafe $Path) {
                Write-Log "Eliminacion parcial (en uso): $Label" 'WARN'
            } else {
                Write-Log "Eliminado: $Label" 'OK'
                $script:Stats.Removed++
            }
        }
    } catch {
        Write-Log "Error al eliminar '$Label': $($_.Exception.Message)" 'WARN'
    }
}

function Stop-ProcessSafe {
    <#
        Cierra procesos por nombre. Opcionalmente filtra por ruta (-PathLike) para no
        cerrar ejecutables homonimos de otras aplicaciones (p.ej. Update.exe).
    #>
    param(
        [string[]]$Names,
        [string]$PathLike
    )
    foreach ($n in $Names) {
        $procs = @()
        try { $procs = @(Get-Process -Name $n -ErrorAction SilentlyContinue) } catch {}
        if (-not $procs -or $procs.Count -eq 0) {
            Write-Log "Proceso no activo: $n" 'INFO'
            continue
        }
        foreach ($p in $procs) {
            if ($PathLike) {
                $pp = $null
                try { $pp = $p.Path } catch {}
                # Si se exige filtro de ruta y NO se puede verificar, NO se cierra (evita
                # matar ejecutables homonimos de otras apps, p.ej. otro Update.exe).
                if (-not $pp) {
                    Write-Log "Omitido (no se pudo leer la ruta): $n (PID $($p.Id))" 'INFO'
                    continue
                }
                if ($pp -notlike $PathLike) {
                    Write-Log "Omitido (ruta distinta): $n -> $pp" 'INFO'
                    continue
                }
            }
            if ($script:DryRun) {
                Write-Log "[SIMULACION] Se cerraria proceso: $n (PID $($p.Id))" 'DRYRUN'
                continue
            }
            try {
                Stop-Process -Id $p.Id -Force -ErrorAction Stop
                Write-Log "Proceso cerrado: $n (PID $($p.Id))" 'OK'
            } catch {
                Write-Log "No se pudo cerrar $n (PID $($p.Id)): $($_.Exception.Message)" 'WARN'
            }
        }
    }
}

function ConvertTo-ProviderPath {
    param([string]$KeyPath)
    $p = $KeyPath
    $p = $p -replace '^HKCU\\', 'HKCU:\'
    $p = $p -replace '^HKLM\\', 'HKLM:\'
    $p = $p -replace '^HKCR\\', 'HKCR:\'
    return $p
}

function Backup-RegistryKey {
    <#  Exporta una clave de registro a un archivo .reg en la carpeta de backup. #>
    param([string]$KeyPath)
    $provider = ConvertTo-ProviderPath $KeyPath
    if (-not (Test-PathSafe $provider)) { return $false }
    $safe = ($KeyPath -replace '[\\:*?"<>|]', '_')
    $file = Join-Path $script:BackupDir ("reg_" + $safe + ".reg")
    try {
        $out = & reg.exe export "$KeyPath" "$file" /y 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-Log "Backup de registro: $KeyPath" 'OK'
            return $true
        } else {
            Write-Log "No se pudo exportar $KeyPath ($out)" 'WARN'
            return $false
        }
    } catch {
        Write-Log "Error exportando $KeyPath : $($_.Exception.Message)" 'WARN'
        return $false
    }
}

function Remove-RegistryKeySafe {
    param(
        [string]$KeyPath,
        [string]$Label
    )
    if ([string]::IsNullOrWhiteSpace($Label)) { $Label = $KeyPath }
    $provider = ConvertTo-ProviderPath $KeyPath
    if (-not (Test-PathSafe $provider)) {
        Write-Log "Clave no existe (omitida): $Label" 'INFO'
        $script:Stats.Skipped++
        return
    }
    Backup-RegistryKey -KeyPath $KeyPath | Out-Null
    if ($script:DryRun) {
        Write-Log "[SIMULACION] Se eliminaria clave: $Label" 'DRYRUN'
        return
    }
    try {
        Remove-Item -LiteralPath $provider -Recurse -Force -ErrorAction Stop
        Write-Log "Clave eliminada: $Label" 'OK'
        $script:Stats.Removed++
    } catch {
        Write-Log "Error al eliminar clave '$Label': $($_.Exception.Message)" 'WARN'
    }
}

function Invoke-Native {
    <#  Ejecuta una herramienta externa de forma segura y devuelve su salida como texto. #>
    param([string]$File, [string[]]$Arguments)
    try {
        $out = & $File @Arguments 2>&1 | Out-String
        return $out
    } catch {
        Write-Log "No se pudo ejecutar '$File': $($_.Exception.Message)" 'WARN'
        return ''
    }
}

# ============================================================================
#  INICIO
# ============================================================================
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

Open-Ui 'Reparar login de Teams' @('revisar', 'confirmar', 'cerrar', 'limpiar', 'sesiones', 'credenciales', 'registro', 'temporales', 'red y hora')
try {
Enter-UiStep 'revisar'
Clear-Host 2>$null
Write-Section 'REPARACION DE INICIO DE SESION DE MICROSOFT TEAMS (Windows 11)'
Write-Log "Carpeta de log y copias de seguridad: $script:BackupDir" 'INFO'

# Iniciar transcripcion (registro completo de la sesion). No es critico si falla.
try {
    Start-Transcript -Path (Join-Path $script:BackupDir 'transcript.txt') -Force -ErrorAction Stop | Out-Null
    $script:Transcript = $true
} catch {
    $script:Transcript = $false
}

if ($script:DryRun) {
    Write-Log 'MODO SIMULACION (-DryRun): no se realizara NINGUN cambio.' 'DRYRUN'
}

# Aviso de elevacion / perfil
$isAdmin = Test-IsAdmin
$whoami  = $env:USERNAME
if ($isAdmin) {
    Write-Log "Ejecutando con privilegios de administrador como '$whoami'." 'WARN'
    Write-Log "ASEGURATE de que '$whoami' es el USUARIO AFECTADO. Si no, ejecuta SIN elevar" 'WARN'
    Write-Log "con la cuenta del usuario: la limpieza actua sobre el perfil actual (HKCU/AppData)." 'WARN'
} else {
    Write-Log "Ejecutando como usuario '$whoami' (sin elevacion). Correcto para limpieza de perfil." 'OK'
    Write-Log "Algunos pasos de sistema (sincronizar hora) se omitiran por falta de permisos." 'INFO'
}

# ============================================================================
#  FASE 0 - DIAGNOSTICO (solo lectura)
# ============================================================================
Enter-UiStep 'revisar'
Write-Section 'FASE 0 - Diagnostico del sistema (solo lectura)'

# --- Version de Windows ---
$winName = ''; $winBuild = ''; $winVer = ''
try {
    $cv = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $winName  = (Get-ItemProperty -Path $cv -Name 'ProductName'        -ErrorAction SilentlyContinue).ProductName
    $winBuild = (Get-ItemProperty -Path $cv -Name 'CurrentBuildNumber' -ErrorAction SilentlyContinue).CurrentBuildNumber
    $winVer   = (Get-ItemProperty -Path $cv -Name 'DisplayVersion'     -ErrorAction SilentlyContinue).DisplayVersion
} catch {}
Write-Log "Sistema: $winName  (Version $winVer, Build $winBuild)" 'INFO'
Write-Log "PowerShell: $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))" 'INFO'

# --- Deteccion de Teams nuevo (paquete MSTeams) ---
$script:HasNewTeams   = $false
$script:NewTeamsPkg   = $null
try {
    $pkg = Get-AppxPackage -Name 'MSTeams' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($pkg) {
        $script:HasNewTeams = $true
        $script:NewTeamsPkg = $pkg
        Write-Log "Teams NUEVO detectado: version $($pkg.Version)" 'INFO'
    }
} catch {
    Write-Log "No se pudo consultar Appx (se continuara por rutas de carpeta)." 'WARN'
}
# Fallback por carpeta si Appx no respondio
$newTeamsData = Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe'
if (-not $script:HasNewTeams -and (Test-PathSafe $newTeamsData)) {
    $script:HasNewTeams = $true
    Write-Log "Datos de Teams NUEVO detectados en disco (Appx no respondio)." 'INFO'
}
if (-not $script:HasNewTeams) { Write-Log "Teams NUEVO no detectado." 'INFO' }

# --- Deteccion de Teams clasico ---
$classicData = Join-Path $env:APPDATA 'Microsoft\Teams'
$classicExe  = Join-Path $env:LOCALAPPDATA 'Microsoft\Teams\current\Teams.exe'
$script:HasClassicTeams = (Test-PathSafe $classicData) -or (Test-PathSafe $classicExe)
if ($script:HasClassicTeams) { Write-Log "Teams CLASICO detectado (datos o binarios presentes)." 'INFO' }
else                         { Write-Log "Teams CLASICO no detectado." 'INFO' }

# --- Estado de union a Azure AD (dsregcmd) ---
$dsreg = Invoke-Native 'dsregcmd.exe' @('/status')
if ($dsreg) {
    foreach ($k in 'AzureAdJoined','DomainJoined','WorkplaceJoined','WamDefaultSet','AzureAdPrt') {
        $m = [regex]::Match($dsreg, "(?im)^\s*$k\s*:\s*(\S+)")
        if ($m.Success) { Write-Log ("Identidad de dispositivo - {0,-16}: {1}" -f $k, $m.Groups[1].Value) 'INFO' }
    }
} else {
    Write-Log "dsregcmd no disponible (no critico)." 'INFO'
}

# --- Hora del sistema (un reloj desfasado rompe la validacion de tokens) ---
try {
    $now = Get-Date
    Write-Log "Hora local del equipo: $now" 'INFO'
} catch {}

# --- Hosts: comprobar que no se bloquean los endpoints de login ---
$hostsFile = Join-Path $env:WINDIR 'System32\drivers\etc\hosts'
if (Test-PathSafe $hostsFile) {
    try {
        $hostsContent = Get-Content -LiteralPath $hostsFile -ErrorAction SilentlyContinue
        $blockers = $hostsContent | Where-Object {
            $_ -notmatch '^\s*#' -and $_ -match '(login\.microsoftonline\.com|login\.windows\.net|teams\.microsoft\.com|office\.com|msftauth)'
        }
        if ($blockers) {
            Write-Log "ATENCION: el archivo hosts contiene entradas para endpoints de login/Teams:" 'WARN'
            foreach ($b in $blockers) { Write-Log "   hosts> $b" 'WARN' }
            Write-Log "Revisalas manualmente (este script NO modifica hosts por seguridad)." 'WARN'
        } else {
            Write-Log "Archivo hosts sin bloqueos de endpoints de login. Correcto." 'OK'
        }
    } catch {}
}

# ============================================================================
#  CONFIRMACION
# ============================================================================
if (-not $script:DryRun) {
    Enter-UiStep 'confirmar'
    Write-Log '' 'INFO'
    Write-Log 'Se van a aplicar cambios destructivos: procesos, cache, tokens, credenciales y registro.' 'WARN'
    Write-Log "Se guardan copias de seguridad de registro y credenciales en: $script:BackupDir" 'WARN'
    if ($Aggressive)     { Write-Log 'MODO AGGRESSIVE activo: tambien se reinicia WAM (cierra sesion de TODAS las apps).' 'WARN' }
    Write-Log 'La limpieza de OneAuth puede cerrar Outlook, Office y OneDrive en la sesion objetivo.' 'WARN'
    if ($IncludeOutlook) { Write-Log 'Se cerrara Outlook: guarda tu trabajo antes de continuar.' 'WARN' }
    if (-not $Force) {
        $answer = ''
        try { $answer = Read-Host 'Escribe S y pulsa Enter para continuar (cualquier otra cosa cancela)' } catch { $answer = '' }
        if ($answer -notmatch '^[SsYy]') {
            Write-Log 'Operacion cancelada por el usuario.' 'WARN'
            if ($script:Transcript) { try { Stop-Transcript | Out-Null } catch {} }
            return
        }
    }
}

# ============================================================================
#  FASE 1 - CERRAR PROCESOS
# ============================================================================
Enter-UiStep 'cerrar'
Write-Section 'FASE 1 - Cerrar procesos de Teams y relacionados'

# Teams nuevo y clasico (los nombres varian segun version)
Stop-ProcessSafe -Names @('ms-teams','msteams','Teams','msteamsupdate','msteamsupdatecheck')
# Update.exe SOLO si pertenece a Teams clasico (evita matar otros 'Update.exe')
Stop-ProcessSafe -Names @('Update') -PathLike '*\Microsoft\Teams\*'
# Complemento de Teams para reuniones en Outlook
Stop-ProcessSafe -Names @('TeamsMeetingAddin','TeamsAddinLauncher')

if ($IncludeOutlook) {
    Stop-ProcessSafe -Names @('OUTLOOK')
    Stop-ProcessSafe -Names @('OneDrive')
}

# Pequena espera para liberar bloqueos de archivos (sin Start-Sleep largo en equipos lentos)
if (-not $script:DryRun) { try { Start-Sleep -Seconds 2 } catch {} }

# ============================================================================
#  FASE 2 - CACHE Y DATOS DE TEAMS
# ============================================================================
Enter-UiStep 'limpiar'
Write-Section 'FASE 2 - Limpieza de cache y datos de Teams'

# --- Teams NUEVO (paquete MSTeams) ---
if ($script:HasNewTeams) {
    $pkgRoot = Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe'
    if ($Aggressive) {
        # Reset profundo: vaciar todo el almacenamiento del paquete (se regenera al abrir)
        foreach ($sub in 'LocalCache','LocalState','TempState','AC','Settings') {
            Remove-ItemSafe -Path (Join-Path $pkgRoot $sub) -ContentsOnly -Label "Teams nuevo: $sub"
        }
    } else {
        # Limpieza estandar: cache, temporales y WebView2 (conserva configuracion basica)
        Remove-ItemSafe -Path (Join-Path $pkgRoot 'LocalCache') -ContentsOnly -Label 'Teams nuevo: LocalCache'
        Remove-ItemSafe -Path (Join-Path $pkgRoot 'TempState')  -ContentsOnly -Label 'Teams nuevo: TempState'
        Remove-ItemSafe -Path (Join-Path $pkgRoot 'AC\Temp')    -ContentsOnly -Label 'Teams nuevo: AC\Temp'
    }
}

# --- Teams CLASICO (%APPDATA%\Microsoft\Teams) ---
if ($script:HasClassicTeams -and (Test-PathSafe $classicData)) {
    if ($Aggressive) {
        # Borrado completo de datos del usuario (NO toca el ejecutable en %LOCALAPPDATA%)
        Remove-ItemSafe -Path $classicData -ContentsOnly -Label 'Teams clasico: datos de usuario completos'
    } else {
        # Solo subcarpetas de cache/sesion que retienen el bloqueo de login
        $classicSubs = @(
            'Cache','blob_storage','databases','GPUCache','IndexedDB','Local Storage',
            'tmp','Service Worker','Application Cache','Code Cache','Cookies',
            'Network','EBWebView','Partitions'
        )
        foreach ($s in $classicSubs) {
            Remove-ItemSafe -Path (Join-Path $classicData $s) -Label "Teams clasico: $s"
        }
    }
}

# ============================================================================
#  FASE 3 - WEBVIEW2 (motor web de Teams nuevo)
# ============================================================================
Write-Section 'FASE 3 - Datos de WebView2 (EBWebView)'

if ($script:HasNewTeams) {
    $pkgRoot   = Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe'
    # WebView2 de Teams nuevo puede residir en distintas rutas segun version: limpiar todas las que existan
    $webviewCandidates = @(
        (Join-Path $pkgRoot 'LocalCache\Microsoft\MSTeams\EBWebView'),
        (Join-Path $pkgRoot 'AC\Microsoft\MSTeams\EBWebView'),
        (Join-Path $pkgRoot 'LocalCache\EBWebView')
    )
    foreach ($w in $webviewCandidates) {
        if (Test-PathSafe $w) { Remove-ItemSafe -Path $w -ContentsOnly -Label "WebView2: $w" }
    }
}
# WebView2 de Teams clasico (si quedo en %APPDATA%)
$classicWebView = Join-Path $classicData 'EBWebView'
if (Test-PathSafe $classicWebView) { Remove-ItemSafe -Path $classicWebView -Label 'WebView2 (Teams clasico)' }

# ============================================================================
#  FASE 4 - TOKENS WAM / TOKENBROKER
# ============================================================================
Enter-UiStep 'sesiones'
Write-Section 'FASE 4 - Tokens de autenticacion (WAM / TokenBroker)'

# Cache de TokenBroker: borrar SOLO el contenido de la cache (seguro, se regenera)
$tokenBrokerCache = Join-Path $env:LOCALAPPDATA 'Microsoft\TokenBroker\Cache'
Remove-ItemSafe -Path $tokenBrokerCache -ContentsOnly -Label 'TokenBroker\Cache'

if ($Aggressive) {
    Write-Log 'Reset profundo de WAM (Microsoft.AAD.BrokerPlugin): cierra la sesion de TODAS las apps.' 'WARN'
    $aadBroker = Join-Path $env:LOCALAPPDATA 'Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy'
    if (Test-PathSafe $aadBroker) {
        foreach ($sub in 'LocalState','AC\TokenBroker','TempState') {
            Remove-ItemSafe -Path (Join-Path $aadBroker $sub) -ContentsOnly -Label "WAM BrokerPlugin: $sub"
        }
        Write-Log 'Tras el reset de WAM se RECOMIENDA reiniciar el equipo.' 'WARN'
    }
}

# ============================================================================
#  FASE 5 - PILA DE IDENTIDAD (IdentityCRL / OneAuth)
# ============================================================================
Write-Section 'FASE 5 - Cache de identidad de Microsoft (IdentityCRL / OneAuth)'

try {
    $oneAuthTarget = Get-TargetUserProfile -TargetUser $TargetUser
    Remove-OneAuthCache -Target $oneAuthTarget -DryRun:$script:DryRun -LogMessage { param($message, $level); Write-Log $message $level }
} catch {
    Write-Log "OneAuth FAIL: $($_.Exception.Message)" 'WARN'
}

# IdentityCRL: cache clasica de identidad MSA/AAD
Remove-ItemSafe -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\IdentityCRL') -ContentsOnly -Label 'IdentityCRL (datos)'
Remove-RegistryKeySafe -KeyPath 'HKCU\Software\Microsoft\IdentityCRL' -Label 'IdentityCRL (registro)'

# ============================================================================
#  FASE 6 - ADMINISTRADOR DE CREDENCIALES DE WINDOWS
# ============================================================================
Enter-UiStep 'credenciales'
Write-Section 'FASE 6 - Credenciales atascadas (Administrador de credenciales)'

# Listar credenciales con cmdkey (rapido y fiable) y respaldar la lista
$credRaw = Invoke-Native 'cmdkey.exe' @('/list')
try { Set-Content -LiteralPath (Join-Path $script:BackupDir 'credentials_before.txt') -Value $credRaw -Encoding UTF8 -ErrorAction SilentlyContinue } catch {}

# Patrones de credenciales relacionadas con Teams / Office / autenticacion AAD-MSA
$credPatterns = @(
    'msteams', 'MSTeams', 'Teams',
    'MicrosoftOffice16', 'Office',
    'Microsoft_AAD', 'MicrosoftAccount',
    'login.microsoftonline.com', 'login.windows.net',
    'office.com', 'officeapps',
    'adalsso', 'OneDrive', 'msft.sts', 'enterpriseregistration'
)
if ($Aggressive) {
    # Credenciales SSO/MSA mas amplias (afectan a mas apps; usar solo en modo agresivo)
    $credPatterns += @('virtualapp/didlogical', 'SSO_POP_Device', 'WindowsLive', 'MicrosoftAccount:target')
}

# Extraer los destinos de la salida de cmdkey.
# IMPORTANTE: la etiqueta esta LOCALIZADA (ES "Destino:", EN "Target:", etc.). Se cubren
# varios idiomas y, ademas, un metodo de respaldo independiente del idioma que detecta el
# valor por su contenido (prefijos de namespace o "target=").
$targets = New-Object System.Collections.Generic.List[string]
$seen    = @{}
foreach ($line in ($credRaw -split "`r?`n")) {
    $t = $line.Trim()
    if ($t -eq '') { continue }
    $value = $null

    # 1) Por etiqueta localizada (EN/ES/FR/DE/IT/PT)
    $m = [regex]::Match($t, '^(?:Target|Destino|Cible|Ziel|Destinazione|Alvo|Obiettivo)\s*:\s*(.+)$', 'IgnoreCase')
    if ($m.Success) {
        $value = $m.Groups[1].Value.Trim()
    } else {
        # 2) Respaldo por contenido (independiente del idioma)
        $m2 = [regex]::Match($t, '^[^:]+:\s*(.+)$')
        if ($m2.Success) {
            $cand = $m2.Groups[1].Value.Trim()
            if ($cand -match '(?i)(target=|LegacyGeneric|WindowsLive|^Domain:|MicrosoftAccount|Microsoft_AAD|MicrosoftOffice|msteams)') {
                $value = $cand
            }
        }
    }

    if ($value -and -not $seen.ContainsKey($value)) {
        $seen[$value] = $true
        [void]$targets.Add($value)
    }
}

if ($targets.Count -eq 0) {
    Write-Log 'No se encontraron credenciales almacenadas (o cmdkey no devolvio datos).' 'INFO'
} else {
    $delCount = 0
    foreach ($tgt in $targets) {
        $match = $false
        foreach ($p in $credPatterns) {
            if ($tgt -like "*$p*") { $match = $true; break }
        }
        if (-not $match) { continue }

        if ($script:DryRun) {
            Write-Log "[SIMULACION] Se eliminaria credencial: $tgt" 'DRYRUN'
            $delCount++
            continue
        }
        # Deteccion de exito por CODIGO DE SALIDA (independiente del idioma de Windows).
        # Se prueban dos formas de destino: la completa y la version sin el prefijo de tipo
        # (p.ej. 'LegacyGeneric:target='), porque segun el tipo de credencial cmdkey espera
        # una u otra.
        $null = Invoke-Native 'cmdkey.exe' @("/delete:$tgt")
        $ok   = ($LASTEXITCODE -eq 0)
        $usedTarget = $tgt
        if (-not $ok) {
            $alt = $tgt -replace '^[^:]+:target=', ''
            if ($alt -ne $tgt) {
                $null = Invoke-Native 'cmdkey.exe' @("/delete:$alt")
                $ok = ($LASTEXITCODE -eq 0)
                if ($ok) { $usedTarget = $alt }
            }
        }
        if ($ok) {
            Write-Log "Credencial eliminada: $usedTarget" 'OK'
            $script:Stats.Removed++
            $delCount++
        } else {
            Write-Log "No se pudo eliminar (o requiere otro metodo): $tgt" 'WARN'
        }
    }
    if ($delCount -eq 0) { Write-Log 'Ninguna credencial coincidio con los patrones de Teams/Office.' 'INFO' }
}

# ============================================================================
#  FASE 7 - IDENTIDAD DE OFFICE / MICROSOFT 365 (registro)
# ============================================================================
Enter-UiStep 'registro'
Write-Section 'FASE 7 - Identidad de Office / Microsoft 365'

# Se respalda y se eliminan SOLO las subclaves de identidad/sesion.
# NO se tocan las claves de licencia/activacion de Office.
$officeIdentity = 'HKCU\Software\Microsoft\Office\16.0\Common\Identity'
if (Test-PathSafe (ConvertTo-ProviderPath $officeIdentity)) {
    Backup-RegistryKey -KeyPath $officeIdentity | Out-Null
    Remove-RegistryKeySafe -KeyPath "$officeIdentity\Identities" -Label 'Office Identity\Identities'
    Remove-RegistryKeySafe -KeyPath "$officeIdentity\Profiles"   -Label 'Office Identity\Profiles'
} else {
    Write-Log 'No hay clave de identidad de Office 16.0 (omitido).' 'INFO'
    $script:Stats.Skipped++
}

# ============================================================================
#  FASE 8 - CLAVES DE REGISTRO DE TEAMS
# ============================================================================
Write-Section 'FASE 8 - Claves de registro de Teams'

Remove-RegistryKeySafe -KeyPath 'HKCU\Software\Microsoft\Office\Teams' -Label 'Office\Teams'
# Politica/estado de autostart que a veces queda inconsistente (se respalda)
$teamsAddin = 'HKCU\Software\Microsoft\Office\Outlook\Addins\TeamsAddin.FastConnect'
if (Test-PathSafe (ConvertTo-ProviderPath $teamsAddin)) {
    Write-Log 'Complemento de Teams para Outlook detectado (no se elimina; informativo).' 'INFO'
}

# ============================================================================
#  FASE 9 - ARCHIVOS TEMPORALES DE TEAMS
# ============================================================================
Enter-UiStep 'temporales'
Write-Section 'FASE 9 - Archivos temporales de Teams'

$tempRoot = $env:TEMP
if (Test-PathSafe $tempRoot) {
    try {
        $tmpItems = Get-ChildItem -LiteralPath $tempRoot -Force -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -match '(?i)teams|squirrel|webview' }
        if ($tmpItems) {
            foreach ($it in $tmpItems) { Remove-ItemSafe -Path $it.FullName -Label "Temp: $($it.Name)" }
        } else {
            Write-Log 'Sin temporales de Teams en %TEMP%.' 'INFO'
        }
    } catch {
        Write-Log "No se pudieron enumerar temporales: $($_.Exception.Message)" 'WARN'
    }
}

# ============================================================================
#  FASE 10 - HIGIENE DE RED Y HORA
# ============================================================================
Enter-UiStep 'red y hora'
Write-Section 'FASE 10 - Red y hora del sistema'

# Vaciar cache DNS (no requiere admin)
if ($script:DryRun) {
    Write-Log '[SIMULACION] Se vaciaria la cache DNS (ipconfig /flushdns).' 'DRYRUN'
} else {
    $dns = Invoke-Native 'ipconfig.exe' @('/flushdns')
    if ($dns -match 'correctamente|successfully|vaciado|flushed') { Write-Log 'Cache DNS vaciada.' 'OK' }
    else { Write-Log 'Comando de vaciado DNS ejecutado.' 'INFO' }
}

# Sincronizar hora (requiere admin + servicio de hora). Se omite con aviso si no hay permisos.
if ($isAdmin) {
    if ($script:DryRun) {
        Write-Log '[SIMULACION] Se intentaria sincronizar la hora (w32tm /resync).' 'DRYRUN'
    } else {
        try { Start-Service -Name 'w32time' -ErrorAction SilentlyContinue } catch {}
        $sync = Invoke-Native 'w32tm.exe' @('/resync')
        if ($sync) { Write-Log "Sincronizacion de hora: $($sync.Trim())" 'INFO' }
    }
} else {
    Write-Log 'Sincronizacion de hora omitida (requiere administrador). Verifica que la hora sea correcta.' 'INFO'
}

# ============================================================================
#  FASE 11 - REPARACION / RE-REGISTRO DE TEAMS NUEVO (opcional)
# ============================================================================
if ($RepairTeams) {
    Enter-UiStep 'paquete'
    Write-Section 'FASE 11 - Reparacion del paquete de Teams nuevo'
    if ($script:HasNewTeams) {
        if ($script:DryRun) {
            Write-Log '[SIMULACION] Se re-registraria el paquete MSTeams (Add-AppxPackage -Register).' 'DRYRUN'
        } else {
            try {
                $pkg = Get-AppxPackage -Name 'MSTeams' -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($pkg -and $pkg.InstallLocation) {
                    $manifest = Join-Path $pkg.InstallLocation 'AppxManifest.xml'
                    if (Test-PathSafe $manifest) {
                        Add-AppxPackage -DisableDevelopmentMode -Register $manifest -ErrorAction Stop
                        Write-Log 'Paquete de Teams nuevo re-registrado correctamente.' 'OK'
                    } else {
                        Write-Log 'No se encontro AppxManifest.xml del paquete.' 'WARN'
                    }
                } else {
                    Write-Log 'No se pudo localizar la ruta de instalacion del paquete.' 'WARN'
                }
            } catch {
                Write-Log "Fallo al re-registrar Teams: $($_.Exception.Message)" 'WARN'
                Write-Log 'Alternativa: reinstalar con teamsbootstrapper.exe -p o desde Microsoft Store.' 'INFO'
            }
        }
    } else {
        Write-Log 'Teams nuevo no esta instalado. Para instalarlo: teamsbootstrapper.exe -p (requiere admin) o Microsoft Store.' 'INFO'
    }
}

# ============================================================================
#  RESUMEN FINAL
# ============================================================================
Enter-UiEnd
Write-Section 'RESUMEN'
Write-Log ("Elementos eliminados/limpiados : {0}" -f $script:Stats.Removed)  'INFO'
Write-Log ("Elementos omitidos (no existian): {0}" -f $script:Stats.Skipped) 'INFO'
Write-Log ("Avisos                         : {0}" -f $script:Stats.Warnings) 'INFO'
Write-Log ("Errores controlados            : {0}" -f $script:Stats.Errors)   'INFO'
Write-Log "Log y copias de seguridad en: $script:BackupDir" 'OK'

if ($script:DryRun) {
    Write-Log 'SIMULACION finalizada. No se cambio nada. Ejecuta sin -DryRun para aplicar.' 'DRYRUN'
} else {
    Write-Log 'Reparacion finalizada.' 'OK'
    Write-Log 'PASOS SIGUIENTES:' 'STEP'
    Write-Log '  1) REINICIA el equipo (recomendado, sobre todo si usaste -Aggressive).' 'INFO'
    Write-Log '  2) Abre Microsoft Teams e inicia sesion de nuevo.' 'INFO'
    Write-Log '  3) Si sigue atascado, vuelve a ejecutar con -Aggressive -RepairTeams.' 'INFO'
}

if ($script:Transcript) { try { Stop-Transcript | Out-Null } catch {} }
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
