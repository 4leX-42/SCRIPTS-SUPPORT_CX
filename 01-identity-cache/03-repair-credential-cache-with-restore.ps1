#Requires -Version 5.1

<#
.SYNOPSIS
    [ES] Repara la cache de credenciales de Microsoft 365 por niveles, y sabe deshacer los cambios. Respalda y elimina OneAuth del usuario objetivo.
    [EN] Repairs the Microsoft 365 credential cache in tiers, and can roll the changes back. Backs up and removes the target user's OneAuth cache.
.DESCRIPTION
    El nivel OneAuth respalda y elimina la cache de OneAuth del usuario objetivo.
    La restauracion usa la ruta original guardada en el manifiesto.

    Sintoma objetivo (OWA al arrancar):
        err: AccountTerminationException  /  et: ServerError  /  st: 440  /  ehk: X-OWA-Error
    Cuando la MISMA cuenta funciona en otro equipo pero falla aqui (tanto en Outlook
    de escritorio como en OWA dentro del navegador), la causa habitual NO es la cuenta
    sino los artefactos de autenticacion cacheados localmente:
        - Administrador de credenciales de Windows (entradas de Office/MSAL/WAM)
        - OneAuth        : AppData\Local\Microsoft\OneAuth del usuario objetivo
        - TokenBroker    : %LOCALAPPDATA%\Microsoft\TokenBroker\Cache
        - IdentityCache  : %LOCALAPPDATA%\Microsoft\IdentityCache
        - Identidad Office (registro): HKCU\...\Office\16.0\Common\Identity
        - WAM / AAD.BrokerPlugin (SSO del navegador en equipos Entra-joined)
        - Cookies de los dominios de M365 en Edge/Chrome
        - Primary Refresh Token (PRT) del equipo

    Diseno SEGURO:
        - Modo por defecto = Diagnose (SOLO LECTURA). No toca nada.
        - Cada operacion destructiva hace BACKUP previo (carpetas via robocopy,
          registro via reg export) y queda registrada en un manifest.json.
        - Modo Restore deshace los cambios desde una sesion de backup.
        - Soporta -DryRun (simula) y pide confirmacion salvo -Force.
        - Los tiers invasivos (navegador, WAM, perfil de Outlook) son OPT-IN.
        - NUNCA borra .PST (datos locales). Solo .OST (cache re-descargable).

    IMPORTANTE: debe ejecutarse DENTRO de la sesion de Windows del usuario afectado
    (el usuario afectado), porque HKCU y %LOCALAPPDATA% son por-usuario. Si lo ejecutas como
    otro usuario limpiaras el cache equivocado. El script lo verifica y avisa.

.PARAMETER Mode
    Diagnose (def, solo lectura) | Repair | Restore

.PARAMETER Accounts
    Cuentas (UPN) afectadas. Se usan para acotar el match de credenciales/reporte.
    Por defecto: usuario@es.andersen.com

.PARAMETER Tiers
    Que limpiar en Repair. Set seguro por defecto. Invasivos opt-in:
    BrowserCookies, WamBroker, PRT, OutlookProfile.

.PARAMETER BackupRoot
    Raiz de backups/logs. Def: %LOCALAPPDATA%\M365CacheRepair

.PARAMETER RestoreFrom
    Carpeta Session_* a restaurar (solo Mode Restore).

.PARAMETER CloseApps
    Cierra Outlook/Teams/OneDrive (y navegadores si se limpia BrowserCookies) antes de limpiar.

.PARAMETER DryRun
    Simula: muestra que haria, sin tocar nada.

.PARAMETER Force
    No pide confirmacion interactiva.

.EXAMPLE
    # 1) Diagnostico (recomendado primero, no toca nada)
    .\Repair-M365CredentialCache.ps1 -Mode Diagnose

.EXAMPLE
    # 2) Reparacion segura (cierra apps, sin tocar navegador/WAM/perfil)
    .\Repair-M365CredentialCache.ps1 -Mode Repair -CloseApps

.EXAMPLE
    # 3) Reparacion + cookies de navegador (OWA falla en el navegador)
    .\Repair-M365CredentialCache.ps1 -Mode Repair -CloseApps `
        -Tiers CredentialManager,OneAuth,TokenBroker,IdentityCache,OfficeIdentityRegistry,BrowserCookies,WamBroker,PRT

.EXAMPLE
    # 4) Deshacer
    .\Repair-M365CredentialCache.ps1 -Mode Restore -RestoreFrom "$env:LOCALAPPDATA\M365CacheRepair\Session_20260622_101500"

.PARAMETER TargetUser
    Usuario de Windows para OneAuth (DOMINIO\usuario o usuario). Por defecto, la
    sesion interactiva. Restore usa la ruta registrada en el manifiesto.

.NOTES
    Contexto: usuario
    Autor: IT   |   Probado en Windows 10/11, PowerShell 5.1+
#>

[CmdletBinding()]
param(
    [ValidateSet('Diagnose','Repair','Restore')]
    [string]$Mode = 'Diagnose',

    [string[]]$Accounts = @('usuario@es.andersen.com'),

    [ValidateSet('CredentialManager','OneAuth','TokenBroker','IdentityCache',
                 'OfficeIdentityRegistry','BrowserCookies','WamBroker','PRT','OutlookProfile')]
    [string[]]$Tiers = @('CredentialManager','OneAuth','TokenBroker','IdentityCache','OfficeIdentityRegistry'),

    [string]$BackupRoot = (Join-Path $env:LOCALAPPDATA 'M365CacheRepair'),

    [string]$RestoreFrom,

    [switch]$CloseApps,

    [switch]$DryRun,

    [switch]$Force,
    [string]$TargetUser
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

# ----------------------------------------------------------------------------
#  Estado global
# ----------------------------------------------------------------------------
$script:DryRun   = [bool]$DryRun
$script:Force    = [bool]$Force
$script:LogFile  = $null
$script:Manifest = New-Object System.Collections.Generic.List[object]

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

$LA = $env:LOCALAPPDATA

# Rutas de cache conocidas (por-usuario)
$script:CachePaths = @{
    TokenBroker   = (Join-Path $LA 'Microsoft\TokenBroker\Cache')
    IdentityCache = (Join-Path $LA 'Microsoft\IdentityCache')
}
$script:WamPkg      = (Join-Path $LA 'Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy')
$script:WamAccounts = (Join-Path $script:WamPkg 'AC\TokenBroker\Accounts')

# Clave de identidad de Office (16.0 = Office 2016/2019/2021/365)
$script:OfficeIdentityKey = 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity'

# Patrones de credenciales relacionadas con M365 (substring, case-insensitive)
$script:CredPatterns = @(
    'MicrosoftOffice','MicrosoftAccount','OneAuthAccount','MicrosoftOfficeData',
    'msteams','Microsoft_OC1','SSO_POP_Device','login.microsoftonline.com',
    'login.windows.net','login.windows-ppe.net','msteams_adalsso','OneDrive',
    'office.com','outlook.office','MS.Online',
    'WindowsLive:target=virtualapp/didlogical'
) + $Accounts

# Dominios de cookies a indicar para limpieza manual dirigida (navegador)
$script:M365CookieDomains = @(
    'login.microsoftonline.com','login.live.com','login.windows.net',
    'office.com','office365.com','outlook.office.com','outlook.office365.com',
    'microsoft.com','microsoftonline.com','msauth.net','msftauth.net','sharepoint.com'
)

# ----------------------------------------------------------------------------
#  Utilidades
# ----------------------------------------------------------------------------
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','WARN','ERROR','OK','STEP','DRY')]
        [string]$Level = 'INFO'
    )
    $ts   = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $line = "[$ts][$Level] $Message"
    switch ($Level) {
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'OK'    { Write-Host $line -ForegroundColor Green }
        'STEP'  { Write-Host $line -ForegroundColor Cyan }
        'DRY'   { Write-Host $line -ForegroundColor Magenta }
        default { Write-Host $line }
    }
    if ($script:LogFile) {
        try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 } catch {}
    }
}

function New-SessionDir {
    param([string]$Root)
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
    $dir   = Join-Path $Root ("Session_$stamp")
    New-Item -ItemType Directory -Path (Join-Path $dir 'files')    -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $dir 'registry') -Force | Out-Null
    return $dir
}

function Confirm-Proceed {
    param([string]$Question)
    if ($script:Force) { return $true }
    $ans = Read-Host "$Question  [s/N]"
    return ($ans -match '^(s|si|si|y|yes)$')
}

function Add-Manifest {
    param([hashtable]$Entry)
    $script:Manifest.Add([pscustomobject]$Entry) | Out-Null
}

function Get-FolderInfo {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        $size = 0
        try {
            $size = (Get-ChildItem -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue |
                     Measure-Object -Property Length -Sum).Sum
            if (-not $size) { $size = 0 }
        } catch {}
        return [pscustomobject]@{ Path = $Path; Exists = $true; SizeMB = [math]::Round(($size / 1MB), 2) }
    }
    return [pscustomobject]@{ Path = $Path; Exists = $false; SizeMB = 0 }
}

function Test-Endpoint {
    param([string]$HostName, [int]$Port = 443, [int]$TimeoutMs = 3000)
    $client = $null
    try {
        $client = New-Object System.Net.Sockets.TcpClient
        $iar = $client.BeginConnect($HostName, $Port, $null, $null)
        $ok  = $iar.AsyncWaitHandle.WaitOne($TimeoutMs)
        if ($ok -and $client.Connected) { $client.EndConnect($iar); return $true }
        return $false
    } catch {
        return $false
    } finally {
        if ($client) { $client.Close() }
    }
}

function Get-DsRegStatus {
    $out = @{}
    try {
        $txt = & dsregcmd /status 2>$null
        foreach ($k in 'AzureAdJoined','EnterpriseJoined','DomainJoined','AzureAdPrt','TenantName','WamDefaultSet') {
            $m = $txt | Select-String -Pattern ('^\s*' + [regex]::Escape($k) + '\s*:\s*(.+)$')
            if ($m) { $out[$k] = ($m.Matches[0].Groups[1].Value).Trim() }
        }
    } catch {}
    return $out
}

# ----------------------------------------------------------------------------
#  Backup / borrado de carpetas (robocopy = soporta rutas largas y archivos bloqueados)
# ----------------------------------------------------------------------------
function Backup-Folder {
    param([string]$Path, [string]$SessionDir, [string]$Label)
    if (-not (Test-Path -LiteralPath $Path)) {
        Write-Log "No existe (omitido): $Path" 'INFO'
        return $null
    }
    $dest = Join-Path (Join-Path $SessionDir 'files') $Label
    if ($script:DryRun) { Write-Log "DRYRUN backup: '$Path' -> '$dest'" 'DRY'; return $dest }
    Write-Log "Backup: '$Path' -> '$dest'" 'STEP'
    & robocopy "$Path" "$dest" /E /COPY:DAT /R:1 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { Write-Log "robocopy devolvio codigo $LASTEXITCODE para $Path (parcial)" 'WARN' }
    return $dest
}

function Clear-Folder {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    if ($script:DryRun) { Write-Log "DRYRUN borraria: $Path" 'DRY'; return }
    try {
        Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
        Write-Log "Borrado: $Path" 'OK'
    } catch {
        Write-Log "No se pudo borrar del todo '$Path': $($_.Exception.Message)" 'WARN'
    }
}

function Invoke-FolderTier {
    param([string]$Path, [string]$SessionDir, [string]$Label)
    $bk = Backup-Folder -Path $Path -SessionDir $SessionDir -Label $Label
    if ($bk) {
        Clear-Folder -Path $Path
        Add-Manifest @{ type = 'folder'; label = $Label; original = $Path; backup = $bk }
    }
}

# ----------------------------------------------------------------------------
#  Backup / borrado de registro
# ----------------------------------------------------------------------------
function ConvertTo-RegExePath {
    param([string]$ProviderPath)  # 'HKCU:\Software\...' -> 'HKCU\Software\...'
    return ($ProviderPath -replace '^HKCU:\\', 'HKCU\' -replace '^HKLM:\\', 'HKLM\')
}

function Backup-RegKey {
    param([string]$ProviderPath, [string]$SessionDir, [string]$Label)
    if (-not (Test-Path -LiteralPath $ProviderPath)) {
        Write-Log "Clave de registro ausente (omitido): $ProviderPath" 'INFO'
        return $null
    }
    $file   = Join-Path (Join-Path $SessionDir 'registry') ($Label + '.reg')
    $regKey = ConvertTo-RegExePath $ProviderPath
    if ($script:DryRun) { Write-Log "DRYRUN reg export '$regKey' -> '$file'" 'DRY'; return $file }
    & reg export "$regKey" "$file" /y | Out-Null
    if ($LASTEXITCODE -eq 0) { Write-Log "Exportado: $regKey -> $file" 'STEP'; return $file }
    Write-Log "Fallo reg export de $regKey" 'WARN'
    return $null
}

function Clear-RegKey {
    param([string]$ProviderPath)
    if (-not (Test-Path -LiteralPath $ProviderPath)) { return }
    if ($script:DryRun) { Write-Log "DRYRUN borraria clave: $ProviderPath" 'DRY'; return }
    try {
        Remove-Item -LiteralPath $ProviderPath -Recurse -Force -ErrorAction Stop
        Write-Log "Clave de registro borrada: $ProviderPath" 'OK'
    } catch {
        Write-Log "No se pudo borrar la clave '$ProviderPath': $($_.Exception.Message)" 'WARN'
    }
}

# ----------------------------------------------------------------------------
#  Cierre de aplicaciones
# ----------------------------------------------------------------------------
function Get-RunningTargets {
    param([switch]$IncludeBrowsers)
    $names = @('OUTLOOK','Teams','ms-teams','OneDrive','lync','UcMapi','WINWORD','EXCEL','POWERPNT','ONENOTE','MSACCESS')
    if ($IncludeBrowsers) { $names += @('msedge','chrome') }
    return Get-Process -Name $names -ErrorAction SilentlyContinue
}

function Stop-Apps {
    param([switch]$IncludeBrowsers)
    $procs = Get-RunningTargets -IncludeBrowsers:$IncludeBrowsers
    if (-not $procs) { Write-Log "No hay apps objetivo en ejecucion." 'INFO'; return }
    $list = ($procs | Select-Object -ExpandProperty ProcessName -Unique) -join ', '
    Write-Log "Apps en ejecucion: $list" 'WARN'
    Write-Log "AVISO: cierra correos/documentos sin guardar antes de continuar." 'WARN'
    if (-not (Confirm-Proceed "Cerrar estas aplicaciones a la fuerza?")) {
        Write-Log "El usuario opto por NO cerrar apps. Las rutas bloqueadas se omitiran." 'WARN'
        return
    }
    if ($script:DryRun) { Write-Log "DRYRUN cerraria: $list" 'DRY'; return }
    foreach ($p in $procs) {
        try { Stop-Process -Id $p.Id -Force -ErrorAction Stop } catch {}
    }
    Start-Sleep -Seconds 2
    Write-Log "Aplicaciones cerradas." 'OK'
}

# ----------------------------------------------------------------------------
#  Tier: Administrador de credenciales de Windows
# ----------------------------------------------------------------------------
function Get-M365CredentialTargets {
    $raw = & cmdkey /list 2>$null
    $targets = @()
    foreach ($line in $raw) {
        if ($line -match '^\s*Target:\s*(.+?)\s*$') {
            $t = $matches[1]
            foreach ($p in $script:CredPatterns) {
                if ($t -match [regex]::Escape($p)) { $targets += $t; break }
            }
        }
    }
    return @($targets | Select-Object -Unique)
}

function Invoke-CredentialTier {
    param([string]$SessionDir)
    $targets = @(Get-M365CredentialTargets)
    $bkFile  = Join-Path $SessionDir 'credentials_removed.txt'
    if (-not $targets -or $targets.Count -eq 0) {
        Write-Log "No se encontraron credenciales M365 en el Administrador de credenciales." 'INFO'
        return
    }
    Write-Log ("Credenciales M365 encontradas: " + $targets.Count) 'STEP'
    if (-not $script:DryRun) {
        Set-Content -LiteralPath $bkFile -Value $targets -Encoding UTF8
    }
    foreach ($t in $targets) {
        if ($script:DryRun) { Write-Log "DRYRUN borraria credencial: $t" 'DRY'; continue }
        & cmdkey "/delete:$t" 2>$null | Out-Null
        $code = $LASTEXITCODE
        if ($code -ne 0 -and $t -match 'target=(.+)$') {
            & cmdkey "/delete:$($matches[1])" 2>$null | Out-Null
            $code = $LASTEXITCODE
        }
        if ($code -eq 0) { Write-Log "Credencial borrada: $t" 'OK' }
        else             { Write-Log "No se pudo borrar credencial: $t" 'WARN' }
    }
    Add-Manifest @{ type = 'credentials'; note = 'Las credenciales no se restauran; las apps re-autentican.'; listFile = $bkFile }
}

# ----------------------------------------------------------------------------
#  Tier: Identidad de Office (registro)
# ----------------------------------------------------------------------------
function Invoke-OfficeIdentityTier {
    param([string]$SessionDir)
    $bk = Backup-RegKey -ProviderPath $script:OfficeIdentityKey -SessionDir $SessionDir -Label 'Office16_Identity'
    if ($bk) {
        Add-Manifest @{ type = 'registry'; label = 'Office16_Identity'; key = $script:OfficeIdentityKey; backup = $bk }
        Clear-RegKey -ProviderPath (Join-Path $script:OfficeIdentityKey 'Identities')
        Clear-RegKey -ProviderPath (Join-Path $script:OfficeIdentityKey 'Profiles')
    }
}

# ----------------------------------------------------------------------------
#  Tier: WAM / AAD.BrokerPlugin (SSO del navegador en equipos Entra-joined)  [OPT-IN]
# ----------------------------------------------------------------------------
function Invoke-WamTier {
    param([string]$SessionDir)
    Write-Log "WAM/BrokerPlugin: limpia el SSO de cuentas de trabajo de Windows (reversible)." 'WARN'
    if (-not (Confirm-Proceed "Limpiar el cache de WAM (AAD.BrokerPlugin)?")) {
        Write-Log "Tier WamBroker omitido por el usuario." 'INFO'; return
    }
    Invoke-FolderTier -Path $script:WamAccounts -SessionDir $SessionDir -Label 'WAM_BrokerPlugin_Accounts'
}

# ----------------------------------------------------------------------------
#  Tier: Cookies de navegador (Edge/Chrome) para M365   [OPT-IN]
# ----------------------------------------------------------------------------
function Get-BrowserProfiles {
    $roots = @(
        @{ Name = 'Edge';   Path = (Join-Path $LA 'Microsoft\Edge\User Data') },
        @{ Name = 'Chrome'; Path = (Join-Path $LA 'Google\Chrome\User Data') }
    )
    $profiles = @()
    foreach ($r in $roots) {
        if (-not (Test-Path -LiteralPath $r.Path)) { continue }
        Get-ChildItem -LiteralPath $r.Path -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $cookieNew = Join-Path $_.FullName 'Network\Cookies'
            $cookieOld = Join-Path $_.FullName 'Cookies'
            if ((Test-Path $cookieNew) -or (Test-Path $cookieOld)) {
                $profiles += [pscustomobject]@{
                    Browser   = $r.Name
                    Profile   = $_.Name
                    CookieNew = $cookieNew
                    CookieOld = $cookieOld
                }
            }
        }
    }
    return $profiles
}

function Invoke-BrowserCookieTier {
    param([string]$SessionDir)
    Write-Log "AVISO: este tier borra TODAS las cookies de los perfiles Edge/Chrome (cierra sesion en todos los sitios)." 'WARN'
    Write-Log "Alternativa quirurgica (sin tocar otros sitios): en el navegador, borra cookies SOLO de:" 'WARN'
    foreach ($d in $script:M365CookieDomains) { Write-Host "      - $d" -ForegroundColor DarkYellow }
    if (-not (Confirm-Proceed "Borrar TODAS las cookies de los perfiles del navegador?")) {
        Write-Log "Tier BrowserCookies omitido. Usa la limpieza manual dirigida de arriba." 'INFO'; return
    }
    $profiles = Get-BrowserProfiles
    if (-not $profiles) { Write-Log "No se encontraron perfiles de navegador con cookies." 'INFO'; return }
    foreach ($p in $profiles) {
        $label = ("{0}_{1}_Cookies" -f $p.Browser, ($p.Profile -replace '\s', '_'))
        foreach ($cookieFile in @($p.CookieNew, $p.CookieOld)) {
            if (-not (Test-Path -LiteralPath $cookieFile)) { continue }
            $destDir = Join-Path (Join-Path $SessionDir 'files') $label
            if (-not $script:DryRun) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
            $dest = Join-Path $destDir (Split-Path $cookieFile -Leaf)
            if ($script:DryRun) {
                Write-Log "DRYRUN backup+borrar cookie: $cookieFile" 'DRY'
            } else {
                try {
                    Copy-Item -LiteralPath $cookieFile -Destination $dest -Force -ErrorAction Stop
                    Remove-Item -LiteralPath $cookieFile -Force -ErrorAction Stop
                    Write-Log "Cookies borradas ($($p.Browser)/$($p.Profile)): $cookieFile" 'OK'
                    Add-Manifest @{ type = 'file'; label = $label; original = $cookieFile; backup = $dest }
                } catch {
                    Write-Log "No se pudo procesar '$cookieFile' (navegador abierto?): $($_.Exception.Message)" 'WARN'
                }
            }
        }
    }
}

# ----------------------------------------------------------------------------
#  Tier: PRT (Primary Refresh Token)   [OPT-IN, bajo riesgo]
# ----------------------------------------------------------------------------
function Invoke-PrtTier {
    $ds = Get-DsRegStatus
    if ($ds.ContainsKey('AzureAdJoined') -and $ds['AzureAdJoined'] -notmatch 'YES') {
        Write-Log "Equipo no Entra-joined (AzureAdJoined=$($ds['AzureAdJoined'])). PRT no aplica; se omite." 'INFO'
        return
    }
    Write-Log "PRT actual: AzureAdPrt=$($ds['AzureAdPrt'])  Tenant=$($ds['TenantName'])" 'STEP'
    if ($script:DryRun) { Write-Log "DRYRUN ejecutaria: dsregcmd /refreshprt" 'DRY'; return }
    try {
        $out = & dsregcmd /refreshprt 2>&1
        Write-Log ("dsregcmd /refreshprt -> " + ($out -join ' ')) 'OK'
    } catch {
        Write-Log "dsregcmd /refreshprt no disponible o fallo: $($_.Exception.Message)" 'WARN'
    }
    Write-Log "Si el PRT sigue mal, cierra sesion de Windows y vuelve a entrar (renueva el PRT)." 'INFO'
}

# ----------------------------------------------------------------------------
#  Tier: Perfil de Outlook (renombra .OST, NUNCA toca .PST)   [OPT-IN, mas invasivo]
# ----------------------------------------------------------------------------
function Invoke-OutlookProfileTier {
    param([string]$SessionDir)
    Write-Log "Perfil de Outlook: respalda el registro de perfiles y renombra .OST (cache). NO toca .PST." 'WARN'
    if (-not (Confirm-Proceed "Renombrar .OST y respaldar el registro de perfiles de Outlook?")) {
        Write-Log "Tier OutlookProfile omitido." 'INFO'; return
    }
    # Respaldo del registro de perfiles
    $profKey = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
    $bk = Backup-RegKey -ProviderPath $profKey -SessionDir $SessionDir -Label 'Outlook16_Profiles'
    if ($bk) { Add-Manifest @{ type = 'registry'; label = 'Outlook16_Profiles'; key = $profKey; backup = $bk } }

    # Renombrar .OST (re-descargable). PST se ignora deliberadamente.
    $stamp     = (Get-Date).ToString('yyyyMMdd_HHmmss')
    $ostFolder = Join-Path $LA 'Microsoft\Outlook'
    if (-not (Test-Path -LiteralPath $ostFolder)) { Write-Log "Carpeta de Outlook no encontrada." 'INFO'; return }
    $osts = Get-ChildItem -LiteralPath $ostFolder -Filter *.ost -ErrorAction SilentlyContinue
    foreach ($ost in $osts) {
        $newName = "$($ost.Name).bak_$stamp"
        if ($script:DryRun) { Write-Log "DRYRUN renombraria OST: $($ost.FullName) -> $newName" 'DRY'; continue }
        try {
            Rename-Item -LiteralPath $ost.FullName -NewName $newName -ErrorAction Stop
            Write-Log "OST renombrado: $($ost.Name) -> $newName" 'OK'
            Add-Manifest @{ type = 'rename'; original = $ost.FullName; renamed = (Join-Path $ostFolder $newName) }
        } catch {
            Write-Log "No se pudo renombrar OST (Outlook abierto?): $($_.Exception.Message)" 'WARN'
        }
    }
}

# ----------------------------------------------------------------------------
#  MODO: Diagnose (solo lectura)
# ----------------------------------------------------------------------------
function Invoke-Diagnose {
    New-Item -ItemType Directory -Path $BackupRoot -Force | Out-Null
    $reportDir = Join-Path $BackupRoot 'Diagnostics'
    New-Item -ItemType Directory -Path $reportDir -Force | Out-Null
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
    $script:LogFile = Join-Path $reportDir "Diagnose_$stamp.log"

    Write-Log "===== DIAGNOSTICO (solo lectura) =====" 'STEP'
    Write-Log ("Usuario Windows actual : {0}" -f $env:USERNAME) 'INFO'
    Write-Log ("USERPROFILE            : {0}" -f $env:USERPROFILE) 'INFO'
    Write-Log ("Cuentas objetivo       : {0}" -f ($Accounts -join ', ')) 'INFO'

    # Estado de union al dominio / Entra y PRT
    Enter-UiStep 'identidad'
    Write-Log "----- Estado de identidad del equipo (dsregcmd) -----" 'STEP'
    $ds = Get-DsRegStatus
    if ($ds.Count -gt 0) {
        foreach ($k in $ds.Keys) { Write-Log ("  {0,-16}: {1}" -f $k, $ds[$k]) 'INFO' }
        if ($ds.ContainsKey('AzureAdPrt') -and $ds['AzureAdPrt'] -notmatch 'YES') {
            Write-Log "  >> PRT ausente/invalido: probable causa del fallo de SSO en navegador." 'WARN'
        }
    } else { Write-Log "  dsregcmd no devolvio datos." 'WARN' }

    # Office ClickToRun
    Enter-UiStep 'office'
    Write-Log "----- Version de Office -----" 'STEP'
    try {
        $c2r = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop
        Write-Log ("  Producto: {0}" -f $c2r.ProductReleaseIds) 'INFO'
        Write-Log ("  Version : {0}" -f $c2r.VersionToReport) 'INFO'
    } catch { Write-Log "  No se detecto Office ClickToRun." 'WARN' }

    # Credenciales M365
    Enter-UiStep 'credenciales'
    Write-Log "----- Credenciales M365 en Administrador de credenciales -----" 'STEP'
    $targets = @(Get-M365CredentialTargets)
    if ($targets.Count -gt 0) { foreach ($t in $targets) { Write-Log "  $t" 'INFO' } }
    else { Write-Log "  Ninguna encontrada." 'INFO' }

    # Carpetas de cache
    Enter-UiStep 'caches'
    Write-Log "----- Carpetas de cache de tokens -----" 'STEP'
    foreach ($key in $script:CachePaths.Keys) {
        $i = Get-FolderInfo $script:CachePaths[$key]
        Write-Log ("  {0,-14}: existe={1}  tamano={2} MB  ({3})" -f $key, $i.Exists, $i.SizeMB, $i.Path) 'INFO'
    }
    $wi = Get-FolderInfo $script:WamAccounts
    Write-Log ("  {0,-14}: existe={1}  tamano={2} MB" -f 'WAM_Accounts', $wi.Exists, $wi.SizeMB) 'INFO'

    # Identidad Office
    $idExists = Test-Path -LiteralPath $script:OfficeIdentityKey
    Write-Log ("  OfficeIdentity (registro): existe={0}" -f $idExists) 'INFO'

    # Perfiles de navegador
    Enter-UiStep 'navegadores'
    Write-Log "----- Perfiles de navegador con cookies -----" 'STEP'
    $bp = Get-BrowserProfiles
    if ($bp) { foreach ($p in $bp) { Write-Log ("  {0} / {1}" -f $p.Browser, $p.Profile) 'INFO' } }
    else { Write-Log "  Ninguno detectado." 'INFO' }

    # OST/PST
    Enter-UiStep 'outlook'
    Write-Log "----- Archivos de datos de Outlook -----" 'STEP'
    $ostFolder = Join-Path $LA 'Microsoft\Outlook'
    if (Test-Path $ostFolder) {
        Get-ChildItem -LiteralPath $ostFolder -Include *.ost,*.pst -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
            Write-Log ("  {0}  ({1} MB)" -f $_.FullName, [math]::Round($_.Length / 1MB, 2)) 'INFO'
        }
    }
    Write-Log "  (Solo se renombran .OST en el tier OutlookProfile; los .PST NUNCA se tocan.)" 'INFO'

    # Conectividad
    Enter-UiStep 'conexion'
    Write-Log "----- Conectividad a endpoints M365 (443) -----" 'STEP'
    foreach ($h in 'outlook.office365.com','login.microsoftonline.com','outlook.office.com') {
        $ok = Test-Endpoint -HostName $h
        Write-Log ("  {0,-32}: {1}" -f $h, ($(if ($ok) { 'OK' } else { 'SIN CONEXION' }))) ($(if ($ok) { 'OK' } else { 'WARN' }))
    }

    Enter-UiEnd
    Write-Log "===== FIN DIAGNOSTICO =====" 'STEP'
    Write-Log "Reporte: $script:LogFile" 'OK'
    Write-Host ""
    Write-Host "Siguiente paso sugerido (dentro de la sesion de Windows del usuario afectado):" -ForegroundColor Cyan
    Write-Host "  .\Repair-M365CredentialCache.ps1 -Mode Repair -CloseApps" -ForegroundColor White
    Write-Host "  # Si OWA falla en el navegador, anade tiers BrowserCookies,WamBroker,PRT" -ForegroundColor DarkGray
}

# ----------------------------------------------------------------------------
#  MODO: Repair
# ----------------------------------------------------------------------------
function Invoke-Repair {
    $session = New-SessionDir -Root $BackupRoot
    $script:LogFile = Join-Path $session 'repair.log'

    Enter-UiStep 'confirmar'
    Write-Log "===== REPARACION =====" 'STEP'
    Write-Log ("Modo simulacion (DryRun): {0}" -f $script:DryRun) ($(if ($script:DryRun) { 'DRY' } else { 'INFO' }))
    Write-Log ("Sesion de backup: {0}" -f $session) 'INFO'
    Write-Log ("Tiers: {0}" -f ($Tiers -join ', ')) 'INFO'

    # --- Verificacion CRITICA de contexto de usuario ---
    Write-Host ""
    Write-Host "  ##############################################################" -ForegroundColor Yellow
    Write-Host "  #  Limpiando el cache del usuario de Windows:" -ForegroundColor Yellow
    Write-Host ("  #    USUARIO     : {0}" -f $env:USERNAME) -ForegroundColor Yellow
    Write-Host ("  #    PERFIL      : {0}" -f $env:USERPROFILE) -ForegroundColor Yellow
    Write-Host ("  #    CUENTA(S)   : {0}" -f ($Accounts -join ', ')) -ForegroundColor Yellow
    Write-Host "  #  Debe ser la sesion del USUARIO AFECTADO (HKCU/%LOCALAPPDATA% son por-usuario)." -ForegroundColor Yellow
    Write-Host "  ##############################################################" -ForegroundColor Yellow
    Write-Host ""
    if (-not (Confirm-Proceed "Confirmas que esta es la sesion correcta y deseas continuar?")) {
        Write-Log "Cancelado por el usuario." 'WARN'; return
    }

    # --- Cierre de apps ---
    Enter-UiStep 'cerrar'
    if ($CloseApps) {
        Stop-Apps -IncludeBrowsers:($Tiers -contains 'BrowserCookies')
    } else {
        $running = Get-RunningTargets -IncludeBrowsers:($Tiers -contains 'BrowserCookies')
        if ($running) {
            $list = ($running | Select-Object -ExpandProperty ProcessName -Unique) -join ', '
            Write-Log "Apps abiertas ($list). Sin -CloseApps; las rutas bloqueadas se omitiran." 'WARN'
        }
    }

    # --- Ejecucion de tiers ---
    foreach ($tier in $Tiers) {
        Enter-UiStep $tier
        Write-Log "----- TIER: $tier -----" 'STEP'
        switch ($tier) {
            'CredentialManager'      { Invoke-CredentialTier -SessionDir $session }
            'OneAuth'                { Invoke-FolderTier -Path $script:CachePaths.OneAuth       -SessionDir $session -Label 'OneAuth' }
            'TokenBroker'            { Invoke-FolderTier -Path $script:CachePaths.TokenBroker   -SessionDir $session -Label 'TokenBroker_Cache' }
            'IdentityCache'          { Invoke-FolderTier -Path $script:CachePaths.IdentityCache -SessionDir $session -Label 'IdentityCache' }
            'OfficeIdentityRegistry' { Invoke-OfficeIdentityTier -SessionDir $session }
            'BrowserCookies'         { Invoke-BrowserCookieTier  -SessionDir $session }
            'WamBroker'              { Invoke-WamTier            -SessionDir $session }
            'PRT'                    { Invoke-PrtTier }
            'OutlookProfile'         { Invoke-OutlookProfileTier -SessionDir $session }
        }
    }

    Enter-UiEnd
    # --- Manifest ---
    $manifestPath = Join-Path $session 'manifest.json'
    if (-not $script:DryRun) {
        $script:Manifest | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $manifestPath -Encoding UTF8
        Write-Log "Manifest guardado: $manifestPath" 'OK'
    } else {
        Write-Log "DRYRUN: no se escribe manifest." 'DRY'
    }

    Write-Log "===== REPARACION COMPLETADA =====" 'STEP'
    Write-Host ""
    Write-Host "PASOS FINALES:" -ForegroundColor Cyan
    Write-Host "  1) REINICIA el equipo (o cierra y abre sesion de Windows)." -ForegroundColor White
    Write-Host "  2) Abre Outlook -> aceptara el inicio de sesion moderno y re-autenticara." -ForegroundColor White
    Write-Host "  3) Abre OWA en el navegador (ventana nueva) e inicia sesion de nuevo." -ForegroundColor White
    Write-Host ""
    Write-Host "Para deshacer:" -ForegroundColor DarkGray
    Write-Host ("  .\Repair-M365CredentialCache.ps1 -Mode Restore -RestoreFrom `"{0}`"" -f $session) -ForegroundColor DarkGray
}

# ----------------------------------------------------------------------------
#  MODO: Restore
# ----------------------------------------------------------------------------
function Invoke-Restore {
    if (-not $RestoreFrom -or -not (Test-Path -LiteralPath $RestoreFrom)) {
        throw "Especifica -RestoreFrom con una carpeta Session_* valida."
    }
    $script:LogFile = Join-Path $RestoreFrom 'restore.log'
    $manifestPath = Join-Path $RestoreFrom 'manifest.json'
    if (-not (Test-Path -LiteralPath $manifestPath)) { throw "No se encontro manifest.json en $RestoreFrom" }

    Enter-UiStep 'confirmar'
    Write-Log "===== RESTAURACION =====" 'STEP'
    Write-Log "Origen: $RestoreFrom" 'INFO'
    if (-not (Confirm-Proceed "Restaurar el estado previo desde este backup?")) {
        Write-Log "Cancelado por el usuario." 'WARN'; return
    }

    Enter-UiStep 'restaurar'
    $entries = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
    foreach ($e in $entries) {
        switch ($e.type) {
            'folder' {
                if (Test-Path -LiteralPath $e.backup) {
                    Write-Log "Restaurando carpeta -> $($e.original)" 'STEP'
                    & robocopy "$($e.backup)" "$($e.original)" /E /COPY:DAT /R:1 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
                    Write-Log "Carpeta restaurada: $($e.original)" 'OK'
                }
            }
            'file' {
                if (Test-Path -LiteralPath $e.backup) {
                    $dir = Split-Path $e.original -Parent
                    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                    Copy-Item -LiteralPath $e.backup -Destination $e.original -Force
                    Write-Log "Archivo restaurado: $($e.original)" 'OK'
                }
            }
            'registry' {
                if (Test-Path -LiteralPath $e.backup) {
                    & reg import "$($e.backup)" | Out-Null
                    if ($LASTEXITCODE -eq 0) { Write-Log "Registro restaurado: $($e.key)" 'OK' }
                    else { Write-Log "Fallo reg import de $($e.backup)" 'WARN' }
                }
            }
            'rename' {
                if (Test-Path -LiteralPath $e.renamed) {
                    Rename-Item -LiteralPath $e.renamed -NewName (Split-Path $e.original -Leaf) -Force
                    Write-Log "OST restaurado: $($e.original)" 'OK'
                }
            }
            'credentials' {
                Write-Log "Las credenciales borradas NO se restauran; las apps re-autentican solas." 'INFO'
            }
        }
    }
    Enter-UiEnd
    Write-Log "===== RESTAURACION COMPLETADA (reinicia el equipo) =====" 'STEP'
}

# ----------------------------------------------------------------------------
#  Punto de entrada
# ----------------------------------------------------------------------------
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

Open-Ui $(@{ Diagnose = 'Diagnosticar credenciales M365'; Repair = 'Reparar credenciales M365'; Restore = 'Restaurar credenciales M365' }[$Mode]) $(switch ($Mode) {
    'Diagnose' { 'identidad', 'office', 'credenciales', 'caches', 'navegadores', 'outlook', 'conexion' }
    'Repair'   { @('confirmar', 'cerrar') + $Tiers }
    'Restore'  { 'confirmar', 'restaurar' }
})
try {
try {
    Write-Host ""
    Write-Host "  Repair-M365CredentialCache  |  Mode=$Mode  DryRun=$($script:DryRun)" -ForegroundColor Cyan
    if ($Mode -eq 'Diagnose' -or ($Mode -eq 'Repair' -and 'OneAuth' -in $Tiers)) {
        $oneAuthTarget = Get-TargetUserProfile -TargetUser $TargetUser
        $script:CachePaths.OneAuth = Join-Path $oneAuthTarget.LocalAppData 'Microsoft\OneAuth'
    }

    switch ($Mode) {
        'Diagnose' { Invoke-Diagnose }
        'Repair'   { Invoke-Repair }
        'Restore'  { Invoke-Restore }
    }
    exit 0
} catch {
    Write-Log "ERROR FATAL: $($_.Exception.Message)" 'ERROR'
    Write-Log ($_.ScriptStackTrace) 'ERROR'
    exit 1
}
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
