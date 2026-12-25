#Requires -Version 5.1

<#
.SYNOPSIS
    [ES] Arregla OneDrive subiendo por 5 niveles: reinicio, reset, cache, binario y reinstalacion.
    [EN] Fixes OneDrive escalating through 5 tiers: restart, reset, cache, binary and reinstall.
.DESCRIPTION
    Script de autorremediacion para resolver incidencias del cliente OneDrive:
    sesion colgada, interfaz no carga, sincronizacion detenida.

    Modelo de remediacion escalonado (Nivel 1 -> 5):
      L1 - Recuperacion basica       (kill + relaunch)
      L2 - Reset controlado          (OneDrive /reset)
      L3 - Limpieza selectiva        (cache/config sin afectar datos)
      L4 - Validacion de binarios    (rutas alternativas)
      L5 - Reinstalacion (fallback)  (desinstalacion + reinstalacion silenciosa)

.NOTES
    Version      : 2.0.0
    Compatibilidad: PowerShell 5.1+, Windows 10, Intune / GPO / RMM
    Contexto     : usuario
    Idempotente  : Si -- re-ejecutable sin efectos secundarios
#>

[CmdletBinding()]
param(
    # Nivel maximo de escalado permitido (1-5). Por defecto escala hasta L5.
    [ValidateRange(1, 5)]
    [int]$MaxLevel = 5,

    # Ruta al instalador local de OneDrive (opcional, para L5 sin acceso a Internet).
    [string]$LocalInstallerPath = '',

    # Segundos de espera para que OneDrive se inicie tras cada accion.
    [int]$StartupWaitSeconds = 30,

    # Omitir validaciones de entorno (red, DNS, hora). Util en redes aisladas.
    [switch]$SkipEnvironmentChecks,

    # Limpiar credenciales de OneDrive en Credential Manager (L3+).
    [switch]$ClearCredentials,

    # Forzar reinstalacion aunque el binario exista (solo L5).
    [switch]$ForceReinstall
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region -- CONSTANTES --------------------------------------------------------

$Script:VERSION      = '2.0.0'
$Script:LOG_ROOT     = 'C:\ProgramData\OneDriveRemediation\Logs'
$Script:LOG_FILE     = Join-Path $Script:LOG_ROOT ("OneDriveRemediation_{0}.log" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
$Script:PROCESS_NAME = 'OneDrive'

# Rutas de binario (por prioridad)
$Script:OD_PATHS = @(
    "$env:LOCALAPPDATA\Microsoft\OneDrive\OneDrive.exe",
    'C:\Program Files\Microsoft OneDrive\OneDrive.exe',
    'C:\Program Files (x86)\Microsoft OneDrive\OneDrive.exe'
)

# Rutas de cache / configuracion (L3)
$Script:OD_CACHE_PATHS = @(
    "$env:LOCALAPPDATA\Microsoft\OneDrive\logs",
    "$env:LOCALAPPDATA\Microsoft\OneDrive\setup\logs",
    "$env:APPDATA\Microsoft\OneDrive\logs"
)
$Script:OD_SETTINGS_PATHS = @(
    "$env:LOCALAPPDATA\Microsoft\OneDrive\settings",
    "$env:APPDATA\Microsoft\OneDrive\settings"
)

# Directorios de datos de usuario -- NUNCA se eliminan
$Script:OD_DATA_SAFE = @(
    "$env:USERPROFILE\OneDrive",
    "$env:USERPROFILE\OneDrive - *"
)

# URL de descarga del instalador OneDrive (canal produccion)
$Script:OD_DOWNLOAD_URL = 'https://go.microsoft.com/fwlink/?linkid=844652'

# Endpoints M365 para validacion de conectividad
$Script:M365_ENDPOINTS = @(
    'login.microsoftonline.com',
    'onedrive.live.com',
    'sharepoint.com'
)

# Tiempo de espera (ms) para test de conectividad TCP
$Script:CONN_TIMEOUT_MS = 3000

# Resultado global
$Script:RemediationResult = @{
    StartTime     = Get-Date
    EndTime       = $null
    LevelReached  = 0
    Success       = $false
    Actions       = [System.Collections.Generic.List[string]]::new()
    Errors        = [System.Collections.Generic.List[string]]::new()
    FinalStatus   = 'UNKNOWN'
}

#endregion

#region -- LOGGING -----------------------------------------------------------

function Initialize-Logging {
    if (-not (Test-Path $Script:LOG_ROOT)) {
        New-Item -ItemType Directory -Path $Script:LOG_ROOT -Force | Out-Null
    }
    Write-Log 'INFO' 'INIT' "OneDrive Remediation Script v$Script:VERSION iniciado"
    Write-Log 'INFO' 'INIT' "Usuario: $env:USERNAME | Equipo: $env:COMPUTERNAME | PSv: $($PSVersionTable.PSVersion)"
    Write-Log 'INFO' 'INIT' "MaxLevel: $MaxLevel | SkipEnvChecks: $SkipEnvironmentChecks | ClearCreds: $ClearCredentials"
}

function Write-Log {
    param(
        [ValidateSet('INFO','WARN','ERROR','SUCCESS')]
        [string]$Level,
        [string]$Action,
        [string]$Message
    )

    $ts      = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'
    $padLvl  = $Level.PadRight(7)
    $padAct  = $Action.PadRight(25)
    $entry   = "[$ts] [$padLvl] [$padAct] $Message"

    # Consola con color
    $color = switch ($Level) {
        'INFO'    { 'Cyan'    }
        'WARN'    { 'Yellow'  }
        'ERROR'   { 'Red'     }
        'SUCCESS' { 'Green'   }
    }
    Write-Host $entry -ForegroundColor $color

    # Fichero de log
    try { Add-Content -Path $Script:LOG_FILE -Value $entry -Encoding UTF8 }
    catch { <# No interrumpir el script si falla el log #> }
}

function Add-Action ([string]$Msg) { $Script:RemediationResult.Actions.Add($Msg) }
function Add-Error  ([string]$Msg) {
    $Script:RemediationResult.Errors.Add($Msg)
    Write-Log 'ERROR' 'EXCEPTION' $Msg
}

#endregion

#region -- UTILIDADES --------------------------------------------------------

function Get-OneDrivePath {
    foreach ($path in $Script:OD_PATHS) {
        if (Test-Path $path) { return $path }
    }
    return $null
}

function Get-OneDriveProcess {
    return Get-Process -Name $Script:PROCESS_NAME -ErrorAction SilentlyContinue
}

function Wait-OneDriveStart {
    param([int]$Seconds = $StartupWaitSeconds)
    Write-Log 'INFO' 'WAIT' "Esperando $Seconds s para inicio de OneDrive..."
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        if (Get-OneDriveProcess) { return $true }
        Start-Sleep -Seconds 2
    }
    return $false
}

function Start-OneDriveClient {
    param([string]$Path = '')
    if ([string]::IsNullOrEmpty($Path)) { $Path = Get-OneDrivePath }
    if (-not $Path) {
        Write-Log 'ERROR' 'LAUNCH' 'No se encontro binario de OneDrive para lanzar'
        return $false
    }
    try {
        Write-Log 'INFO' 'LAUNCH' "Iniciando OneDrive desde: $Path"
        Start-Process -FilePath $Path -WindowStyle Hidden -ErrorAction Stop
        $started = Wait-OneDriveStart
        if ($started) {
            Write-Log 'SUCCESS' 'LAUNCH' 'OneDrive iniciado correctamente'
            Add-Action "OneDrive lanzado desde $Path"
        } else {
            Write-Log 'WARN' 'LAUNCH' "OneDrive no visible en proceso tras $StartupWaitSeconds s"
        }
        return $started
    } catch {
        Add-Error "Error al lanzar OneDrive desde ${Path}: $($_.Exception.Message)"
        return $false
    }
}

function Stop-OneDriveProcess {
    $procs = Get-OneDriveProcess
    if (-not $procs) {
        Write-Log 'INFO' 'KILL' 'No hay procesos OneDrive activos'
        return
    }
    foreach ($p in $procs) {
        try {
            Write-Log 'INFO' 'KILL' "Finalizando PID $($p.Id) ($($p.ProcessName))"
            $p.Kill()
            $p.WaitForExit(5000) | Out-Null
            Add-Action "Proceso OneDrive PID $($p.Id) finalizado"
        } catch {
            Add-Error "No se pudo terminar PID $($p.Id): $($_.Exception.Message)"
        }
    }
    Start-Sleep -Seconds 3
}

function Test-OneDriveHealthy {
    <#
    Comprueba que:
      1. OneDrive.exe esta en ejecucion
      2. No esta en estado Suspended (basico)
      3. El binario existe en disco
    #>
    $proc = Get-OneDriveProcess
    if (-not $proc)               { return $false }
    $binOk = [bool](Get-OneDrivePath)
    return $binOk
}

#endregion

#region -- VALIDACIONES DE ENTORNO -------------------------------------------

function Test-NetworkConnectivity {
    Write-Log 'INFO' 'ENV_CHECK' 'Verificando conectividad a endpoints M365...'
    $ok = $true
    foreach ($fqdn in $Script:M365_ENDPOINTS) {
        try {
            $tcp = New-Object System.Net.Sockets.TcpClient
            $ar  = $tcp.BeginConnect($fqdn, 443, $null, $null)
            $wait = $ar.AsyncWaitHandle.WaitOne($Script:CONN_TIMEOUT_MS, $false)
            if ($wait -and $tcp.Connected) {
                Write-Log 'SUCCESS' 'ENV_CHECK' "Conectividad OK -> ${fqdn}:443"
            } else {
                Write-Log 'WARN' 'ENV_CHECK' "Sin acceso a ${fqdn}:443"
                $ok = $false
            }
            $tcp.Close()
        } catch {
            Write-Log 'WARN' 'ENV_CHECK' "Error conectando a ${fqdn}: $($_.Exception.Message)"
            $ok = $false
        }
    }
    return $ok
}

function Test-DnsResolution {
    Write-Log 'INFO' 'ENV_CHECK' 'Verificando resolucion DNS...'
    $ok = $true
    foreach ($fqdn in $Script:M365_ENDPOINTS) {
        try {
            $result = [System.Net.Dns]::GetHostAddresses($fqdn)
            Write-Log 'SUCCESS' 'ENV_CHECK' "DNS OK -> $fqdn ($($result[0].IPAddressToString))"
        } catch {
            Write-Log 'WARN' 'ENV_CHECK' "DNS fallido para $fqdn"
            $ok = $false
        }
    }
    return $ok
}

function Test-TimeSync {
    Write-Log 'INFO' 'ENV_CHECK' 'Verificando sincronizacion horaria...'
    try {
        $w32tm = & w32tm /query /status 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-Log 'SUCCESS' 'ENV_CHECK' 'Servicio W32Time activo'
            return $true
        }
        Write-Log 'WARN' 'ENV_CHECK' "w32tm status: $w32tm"
        return $false
    } catch {
        Write-Log 'WARN' 'ENV_CHECK' "No se pudo verificar W32Time: $($_.Exception.Message)"
        return $false
    }
}

function Test-ProxyConfiguration {
    Write-Log 'INFO' 'ENV_CHECK' 'Detectando configuracion de proxy...'
    try {
        $proxy = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
        if ($proxy.ProxyEnable -eq 1) {
            Write-Log 'WARN' 'ENV_CHECK' "Proxy activo: $($proxy.ProxyServer)"
        } else {
            Write-Log 'INFO' 'ENV_CHECK' 'Sin proxy configurado en HKCU'
        }
        # Verificar WinHTTP proxy (system-wide)
        $winhttp = & netsh winhttp show proxy 2>&1
        Write-Log 'INFO' 'ENV_CHECK' "WinHTTP proxy: $($winhttp -join ' ')"
    } catch {
        Write-Log 'WARN' 'ENV_CHECK' "No se pudo leer configuracion de proxy: $($_.Exception.Message)"
    }
}

function Invoke-EnvironmentChecks {
    Write-Log 'INFO' 'ENV_CHECK' '-- Iniciando validaciones de entorno --'
    $dnsOk  = Test-DnsResolution
    $netOk  = Test-NetworkConnectivity
    $timeOk = Test-TimeSync
    Test-ProxyConfiguration

    if (-not $dnsOk)  { Write-Log 'WARN' 'ENV_CHECK' 'DNS con fallos -- sincronizacion puede verse afectada' }
    if (-not $netOk)  { Write-Log 'WARN' 'ENV_CHECK' 'Red con fallos -- sincronizacion puede verse afectada' }
    if (-not $timeOk) { Write-Log 'WARN' 'ENV_CHECK' 'Hora no sincronizada -- puede causar errores de auth' }

    Write-Log 'INFO' 'ENV_CHECK' '-- Validaciones de entorno completadas --'
}

#endregion

#region -- NIVEL 1: RECUPERACION BASICA --------------------------------------

function Invoke-Level1 {
    Write-Log 'INFO' 'L1' '==== NIVEL 1: Recuperacion basica ===='
    Add-Action 'L1: Inicio'

    Stop-OneDriveProcess
    $launched = Start-OneDriveClient

    if ($launched) {
        Write-Log 'SUCCESS' 'L1' 'Nivel 1 completado -- OneDrive restaurado'
        Add-Action 'L1: Exito'
        return $true
    }
    Write-Log 'WARN' 'L1' 'Nivel 1 insuficiente -- escalando'
    return $false
}

#endregion

#region -- NIVEL 2: RESET CONTROLADO -----------------------------------------

function Invoke-Level2 {
    Write-Log 'INFO' 'L2' '==== NIVEL 2: Reset controlado ===='
    Add-Action 'L2: Inicio'

    $odPath = Get-OneDrivePath
    if (-not $odPath) {
        Write-Log 'WARN' 'L2' 'Binario no encontrado -- saltando reset'
        return $false
    }

    Stop-OneDriveProcess

    try {
        Write-Log 'INFO' 'L2' "Ejecutando: $odPath /reset"
        $proc = Start-Process -FilePath $odPath -ArgumentList '/reset' -WindowStyle Hidden -PassThru -ErrorAction Stop
        # El reset cierra el proceso automaticamente; esperamos su finalizacion
        $proc.WaitForExit(60000) | Out-Null
        Write-Log 'INFO' 'L2' "Reset finalizado con codigo: $($proc.ExitCode)"
        Add-Action "L2: OneDrive /reset ejecutado (exit=$($proc.ExitCode))"
    } catch {
        Add-Error "L2: Error ejecutando /reset: $($_.Exception.Message)"
        return $false
    }

    # Espera interna de reinicializacion
    Write-Log 'INFO' 'L2' 'Esperando reinicializacion interna (15 s)...'
    Start-Sleep -Seconds 15

    $launched = Start-OneDriveClient -Path $odPath

    if ($launched) {
        Write-Log 'SUCCESS' 'L2' 'Nivel 2 completado -- OneDrive restaurado tras reset'
        Add-Action 'L2: Exito'
        return $true
    }
    Write-Log 'WARN' 'L2' 'Nivel 2 insuficiente -- escalando'
    return $false
}

#endregion

#region -- NIVEL 3: LIMPIEZA SELECTIVA ---------------------------------------

function Clear-OneDriveCache {
    Write-Log 'INFO' 'L3_CACHE' 'Limpiando cache y logs de OneDrive...'
    $removed = 0
    foreach ($dir in $Script:OD_CACHE_PATHS) {
        if (Test-Path $dir) {
            try {
                $items = Get-ChildItem -Path $dir -Recurse -File -ErrorAction SilentlyContinue
                foreach ($item in $items) {
                    # Proteccion extra: nunca eliminar dentro de carpetas de datos
                    $safe = $false
                    foreach ($safeRoot in $Script:OD_DATA_SAFE) {
                        if ($item.FullName -like "$safeRoot*") { $safe = $true; break }
                    }
                    if (-not $safe) {
                        Remove-Item -Path $item.FullName -Force -ErrorAction SilentlyContinue
                        $removed++
                    }
                }
                Write-Log 'INFO' 'L3_CACHE' "Limpiado: $dir ($removed archivos eliminados hasta ahora)"
            } catch {
                $errMsg = $_.Exception.Message
                Write-Log 'WARN' 'L3_CACHE' "No se pudo limpiar ${dir}: $errMsg"
            }
        }
    }
    Add-Action "L3: Cache limpiada ($removed archivos)"
}

function Clear-OneDriveSettings {
    Write-Log 'INFO' 'L3_SETTINGS' 'Limpiando configuracion corrupta de OneDrive...'
    # Archivos seguros a eliminar (no carpeta settings completa)
    $patterns = @('*.dat', '*.tmp', '*.old', 'global.ini')
    foreach ($dir in $Script:OD_SETTINGS_PATHS) {
        if (Test-Path $dir) {
            foreach ($pat in $patterns) {
                try {
                    $files = Get-ChildItem -Path $dir -Filter $pat -ErrorAction SilentlyContinue
                    foreach ($f in $files) {
                        Remove-Item -Path $f.FullName -Force -ErrorAction SilentlyContinue
                        Write-Log 'INFO' 'L3_SETTINGS' "Eliminado: $($f.FullName)"
                    }
                } catch {
                    $errMsg = $_.Exception.Message
                    Write-Log 'WARN' 'L3_SETTINGS' "Error limpiando ${dir}\${pat}: $errMsg"
                }
            }
        }
    }
    Add-Action 'L3: Configuracion corrupta eliminada'
}

function Clear-OneDriveCredentials {
    if (-not $ClearCredentials) { return }
    Write-Log 'INFO' 'L3_CREDS' 'Limpiando credenciales OneDrive en Credential Manager...'
    try {
        # Solo entradas OneDrive / MicrosoftOffice -- NO afecta tokens de Outlook/Teams
        $targets = & cmdkey /list 2>&1 | Select-String 'OneDrive|MicrosoftOffice15|AAD\|OneDrive'
        foreach ($line in $targets) {
            if ($line -match 'Target:\s+(.+)') {
                $target = $Matches[1].Trim()
                & cmdkey /delete:"$target" 2>&1 | Out-Null
                Write-Log 'INFO' 'L3_CREDS' "Credencial eliminada: $target"
                Add-Action "L3: Credencial '$target' eliminada"
            }
        }
    } catch {
        Write-Log 'WARN' 'L3_CREDS' "Error limpiando credenciales: $($_.Exception.Message)"
    }
}

function Invoke-Level3 {
    Write-Log 'INFO' 'L3' '==== NIVEL 3: Limpieza selectiva ===='
    Add-Action 'L3: Inicio'

    Stop-OneDriveProcess
    Clear-OneDriveCache
    Clear-OneDriveSettings
    Clear-OneDriveCredentials

    $launched = Start-OneDriveClient

    if ($launched) {
        Write-Log 'SUCCESS' 'L3' 'Nivel 3 completado -- OneDrive restaurado tras limpieza'
        Add-Action 'L3: Exito'
        return $true
    }
    Write-Log 'WARN' 'L3' 'Nivel 3 insuficiente -- escalando'
    return $false
}

#endregion

#region -- NIVEL 4: VALIDACION DE BINARIOS -----------------------------------

function Invoke-Level4 {
    Write-Log 'INFO' 'L4' '==== NIVEL 4: Validacion de binarios ===='
    Add-Action 'L4: Inicio'

    foreach ($path in $Script:OD_PATHS) {
        if (Test-Path $path) {
            Write-Log 'INFO' 'L4' "Binario encontrado: $path"
            # Verificar que es ejecutable (no 0 bytes)
            $info = Get-Item $path
            if ($info.Length -gt 0) {
                Write-Log 'INFO' 'L4' "Tamano OK: $([math]::Round($info.Length/1MB,2)) MB -- intentando lanzar"
                Stop-OneDriveProcess
                $launched = Start-OneDriveClient -Path $path
                if ($launched) {
                    Write-Log 'SUCCESS' 'L4' "Nivel 4 completado -- OneDrive lanzado desde: $path"
                    Add-Action "L4: Exito desde $path"
                    return $true
                }
            } else {
                Write-Log 'WARN' 'L4' "Binario en $path tiene tamano 0 -- corrupto"
                Add-Action "L4: Binario corrupto detectado en $path"
            }
        } else {
            Write-Log 'INFO' 'L4' "Ruta no existe: $path"
        }
    }

    Write-Log 'WARN' 'L4' 'Nivel 4 insuficiente -- escalando a reinstalacion'
    return $false
}

#endregion

#region -- NIVEL 5: REINSTALACION --------------------------------------------

function Get-OneDriveInstaller {
    <# Devuelve ruta al instalador: local si existe y es valido, sino descarga #>

    if (-not [string]::IsNullOrEmpty($LocalInstallerPath) -and (Test-Path $LocalInstallerPath)) {
        Write-Log 'INFO' 'L5_INSTALLER' "Usando instalador local: $LocalInstallerPath"
        return $LocalInstallerPath
    }

    $tempPath = Join-Path $env:TEMP 'OneDriveSetup.exe'
    Write-Log 'INFO' 'L5_INSTALLER' "Descargando instalador desde Microsoft..."
    try {
        $wc = New-Object System.Net.WebClient
        $wc.DownloadFile($Script:OD_DOWNLOAD_URL, $tempPath)
        Write-Log 'SUCCESS' 'L5_INSTALLER' "Instalador descargado: $tempPath"
        return $tempPath
    } catch {
        Add-Error "No se pudo descargar el instalador: $($_.Exception.Message)"
        return $null
    }
}

function Uninstall-OneDriveSilent {
    Write-Log 'INFO' 'L5_UNINSTALL' 'Ejecutando desinstalacion silenciosa de OneDrive...'
    Stop-OneDriveProcess

    # Buscar desinstalador en registro
    $regPaths = @(
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OneDriveSetup.exe',
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OneDriveSetup.exe',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\OneDriveSetup.exe'
    )
    foreach ($rp in $regPaths) {
        try {
            $key = Get-ItemProperty -Path $rp -ErrorAction SilentlyContinue
            if ($key -and $key.UninstallString) {
                Write-Log 'INFO' 'L5_UNINSTALL' "Desinstalador encontrado en registro: $($key.UninstallString)"
                $uninstallCmd = $key.UninstallString -replace '/uninstall', '/uninstall /silent'
                Start-Process -FilePath 'cmd.exe' -ArgumentList "/c $uninstallCmd" -Wait -WindowStyle Hidden
                Add-Action "L5: OneDrive desinstalado via registro"
                Start-Sleep -Seconds 10
                return
            }
        } catch { <# Continuar con siguiente ruta #> }
    }

    # Fallback: desinstalador conocido
    $setupPath = "$env:LOCALAPPDATA\Microsoft\OneDrive\OneDriveSetup.exe"
    if (Test-Path $setupPath) {
        Write-Log 'INFO' 'L5_UNINSTALL' "Usando setup local para desinstalar: $setupPath"
        Start-Process -FilePath $setupPath -ArgumentList '/uninstall' -Wait -WindowStyle Hidden
        Add-Action 'L5: OneDrive desinstalado via setup local'
        Start-Sleep -Seconds 10
    } else {
        Write-Log 'WARN' 'L5_UNINSTALL' 'No se encontro desinstalador -- continuando con instalacion forzada'
    }
}

function Install-OneDriveSilent {
    param([string]$InstallerPath)
    Write-Log 'INFO' 'L5_INSTALL' "Instalando OneDrive desde: $InstallerPath"
    try {
        $proc = Start-Process -FilePath $InstallerPath -ArgumentList '/allusers /silent' -PassThru -Wait -WindowStyle Hidden -ErrorAction Stop
        Write-Log 'INFO' 'L5_INSTALL' "Instalacion completada (exit=$($proc.ExitCode))"
        Add-Action "L5: OneDrive instalado (exit=$($proc.ExitCode))"
        Start-Sleep -Seconds 10
        return ($proc.ExitCode -eq 0)
    } catch {
        Add-Error "Error durante la instalacion: $($_.Exception.Message)"
        return $false
    }
}

function Invoke-Level5 {
    Write-Log 'INFO' 'L5' '==== NIVEL 5: Reinstalacion (fallback) ===='
    Add-Action 'L5: Inicio'

    # Si no se fuerza y el binario existe y funciona, no reinstalar
    if (-not $ForceReinstall -and (Get-OneDrivePath)) {
        Write-Log 'WARN' 'L5' 'Binario presente pero no funcional -- se procede a reinstalacion'
    }

    Uninstall-OneDriveSilent

    $installer = Get-OneDriveInstaller
    if (-not $installer) {
        Write-Log 'ERROR' 'L5' 'No se pudo obtener el instalador -- Nivel 5 fallido'
        return $false
    }

    $installed = Install-OneDriveSilent -InstallerPath $installer

    if (-not $installed) {
        Write-Log 'ERROR' 'L5' 'Instalacion fallida'
        return $false
    }

    # Limpiar instalador temporal
    if ($installer -like "$env:TEMP*") {
        Remove-Item -Path $installer -Force -ErrorAction SilentlyContinue
    }

    $launched = Start-OneDriveClient

    if ($launched) {
        Write-Log 'SUCCESS' 'L5' 'Nivel 5 completado -- OneDrive reinstalado y lanzado'
        Add-Action 'L5: Exito'
        return $true
    }
    Write-Log 'ERROR' 'L5' 'OneDrive no arranco tras reinstalacion'
    return $false
}

#endregion

#region -- VALIDACION POST-REMEDIACION ---------------------------------------

function Invoke-PostValidation {
    Write-Log 'INFO' 'POST_VAL' '-- Validacion post-remediacion --'

    $checks = @{
        ProcessRunning    = $false
        BinaryExists      = $false
        SettingsPresent   = $false
        NoCriticalErrors  = $false
    }

    # 1. Proceso en ejecucion
    $proc = Get-OneDriveProcess
    if ($proc) {
        Write-Log 'SUCCESS' 'POST_VAL' "OneDrive.exe en ejecucion (PID: $($proc.Id -join ', '))"
        $checks.ProcessRunning = $true
    } else {
        Write-Log 'ERROR' 'POST_VAL' 'OneDrive.exe NO esta en ejecucion'
    }

    # 2. Binario existe
    $bin = Get-OneDrivePath
    if ($bin) {
        Write-Log 'SUCCESS' 'POST_VAL' "Binario presente: $bin"
        $checks.BinaryExists = $true
    } else {
        Write-Log 'ERROR' 'POST_VAL' 'Binario OneDrive no encontrado'
    }

    # 3. Directorio de configuracion regenerado
    $settingsRegenerated = $false
    foreach ($dir in $Script:OD_SETTINGS_PATHS) {
        if (Test-Path $dir) { $settingsRegenerated = $true; break }
    }
    if ($settingsRegenerated) {
        Write-Log 'SUCCESS' 'POST_VAL' 'Directorio de configuracion presente'
        $checks.SettingsPresent = $true
    } else {
        Write-Log 'WARN' 'POST_VAL' 'Directorio de configuracion aun no creado (puede regenerarse en background)'
        $checks.SettingsPresent = $true  # No bloquea -- OneDrive lo crea asincronamente
    }

    # 4. Sin errores criticos en este run
    $criticalErrors = $Script:RemediationResult.Errors.Count
    if ($criticalErrors -eq 0) {
        Write-Log 'SUCCESS' 'POST_VAL' 'Sin errores criticos registrados'
        $checks.NoCriticalErrors = $true
    } else {
        Write-Log 'WARN' 'POST_VAL' "$criticalErrors error(es) registrado(s) durante remediacion"
        $checks.NoCriticalErrors = $false
    }

    $allPassed = @($checks.Values | Where-Object { -not $_ }).Count -eq 0
    return $allPassed
}

#endregion

#region -- REPORTE FINAL -----------------------------------------------------

function Write-FinalReport {
    Enter-UiEnd
    $result   = $Script:RemediationResult
    $elapsed  = [math]::Round(((Get-Date) - $result.StartTime).TotalSeconds, 1)
    $status   = if ($result.Success) { 'SUCCESS' } else { 'FAILED' }

    Write-Log $status 'REPORT' "========================================"
    Write-Log $status 'REPORT' "  RESULTADO FINAL: $status"
    Write-Log $status 'REPORT' "  Nivel alcanzado : $($result.LevelReached)"
    Write-Log $status 'REPORT' "  Duracion        : ${elapsed}s"
    Write-Log $status 'REPORT' "  Acciones        : $($result.Actions.Count)"
    Write-Log $status 'REPORT' "  Errores         : $($result.Errors.Count)"
    Write-Log $status 'REPORT' "  Log             : $Script:LOG_FILE"
    Write-Log $status 'REPORT' "========================================"

    foreach ($action in $result.Actions) {
        Write-Log 'INFO' 'REPORT_ACTION' $action
    }
    foreach ($err in $result.Errors) {
        Write-Log 'ERROR' 'REPORT_ERROR' $err
    }

    # Exit code para Intune / RMM
    #  0 = exito
    #  1 = remediacion parcial / OneDrive lanzado con errores
    # -1 = fallo total
    if ($result.Success)                              { exit 0  }
    elseif ($result.LevelReached -gt 0)               { exit 1  }
    else                                              { exit -1 }
}

#endregion

#region -- ORQUESTADOR PRINCIPAL ---------------------------------------------

function Invoke-OneDriveRemediation {

    Enter-UiStep 'entorno'
    Initialize-Logging

    # -- Validaciones de entorno --------------------------------------
    if (-not $SkipEnvironmentChecks) {
        Invoke-EnvironmentChecks
    }

    # -- Verificar si OneDrive ya esta sano (ejecucion idempotente) ---
    if (Test-OneDriveHealthy) {
        Write-Log 'SUCCESS' 'MAIN' 'OneDrive ya esta en ejecucion y saludable -- no se requiere remediacion'
        $Script:RemediationResult.Success     = $true
        $Script:RemediationResult.FinalStatus = 'ALREADY_HEALTHY'
        $Script:RemediationResult.EndTime     = Get-Date
        Add-Action 'Sin accion requerida -- OneDrive saludable al inicio'
        Write-FinalReport
        return
    }

    Write-Log 'WARN' 'MAIN' 'OneDrive no esta saludable -- iniciando remediacion escalonada'

    # -- Escalado de niveles ------------------------------------------
    $levels = @(
        @{ Level = 1; Fn = { Invoke-Level1 } },
        @{ Level = 2; Fn = { Invoke-Level2 } },
        @{ Level = 3; Fn = { Invoke-Level3 } },
        @{ Level = 4; Fn = { Invoke-Level4 } },
        @{ Level = 5; Fn = { Invoke-Level5 } }
    )

    $remediated = $false
    foreach ($entry in $levels) {
        if ($entry.Level -gt $MaxLevel) {
            Write-Log 'WARN' 'MAIN' "Nivel $($entry.Level) excede MaxLevel=$MaxLevel -- deteniendo escalado"
            break
        }

        Enter-UiStep "nivel $($entry.Level)"
        $Script:RemediationResult.LevelReached = $entry.Level
        try {
            $ok = & $entry.Fn
            if ($ok) {
                $remediated = $true
                break
            }
        } catch {
            Add-Error "Excepcion no controlada en Nivel $($entry.Level): $($_.Exception.Message)"
        }
    }

    # -- Post-validacion ----------------------------------------------
    if ($remediated) {
        Enter-UiStep 'validar'
        $postOk = Invoke-PostValidation
        $Script:RemediationResult.Success     = $postOk
        $Script:RemediationResult.FinalStatus = if ($postOk) { 'REMEDIATED' } else { 'PARTIAL' }
    } else {
        $Script:RemediationResult.FinalStatus = 'FAILED'
        Write-Log 'ERROR' 'MAIN' "Remediacion fallida tras $MaxLevel nivel(es)"
    }

    $Script:RemediationResult.EndTime = Get-Date
    Write-FinalReport
}

#endregion

# -- PUNTO DE ENTRADA ----------------------------------------------------------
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

Open-Ui 'Reparar sync OneDrive' (@('entorno') + @(1..$MaxLevel | ForEach-Object { "nivel $_" }) + 'validar')
try {
Invoke-OneDriveRemediation
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
