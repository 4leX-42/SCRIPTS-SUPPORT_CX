#requires -version 5.1

<#
.SYNOPSIS
    [ES] Reset del nuevo Outlook (olk): quita la cuenta guardada para poder entrar con otra (equipo unido a otra organizacion). Borra OneAuth del usuario objetivo salvo con -SkipCredentialCache.
    [EN] New Outlook (olk) reset: clears the cached account so a different one can sign in (device joined to another organization). Deletes the target user's OneAuth cache unless -SkipCredentialCache is set.
.DESCRIPTION
    Caso tipico: el nuevo Outlook da OwaUserHasNoMailboxAndNoLicenseAssignedException aunque la
    cuenta tiene licencia y buzon. El equipo esta unido a Entra ID de otra organizacion y olk entra
    con la cuenta principal de Windows, que en el tenant correcto no tiene buzon.

    Cierra olk, renombra a .bak-<fecha> Olk e IdentityCache de %LOCALAPPDATA%\Microsoft,
    borra OneAuth del usuario objetivo y resetea la app Microsoft.OutlookForWindows. Al abrirlo, elegir "Usar otra
    cuenta" y entrar con la cuenta del buzon. NO desconectar la cuenta de la otra organizacion en
    Configuracion > Cuentas > Acceso a trabajo o escuela: saca el equipo de su dominio.

    -SwitchToClassic vuelve a Outlook clasico (UseNewOutlook=0) si olk insiste con la cuenta mala.
    Se ejecuta en la sesion del usuario afectado, sin elevar.

    Para deshacer, cierra olk, borra las carpetas nuevas Olk e IdentityCache y quita
    el sufijo .bak-<fecha> a las renombradas. OneAuth se regenera al iniciar sesion.
.PARAMETER TargetUser
    Usuario de Windows para OneAuth (DOMINIO\usuario o usuario). Si se omite,
    detecta la sesion interactiva. Las demas operaciones conservan su propio contexto.

.NOTES
    Contexto: usuario
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [switch]$SkipCredentialCache,
    [switch]$SkipAppReset,
    [switch]$SwitchToClassic,
    [switch]$NoStart,
    [string]$TargetUser
)

$ErrorActionPreference = 'Continue'

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','OK','WARN','ERR')]
        [string]$Level = 'INFO'
    )

    $color = switch ($Level) {
        'INFO' { 'Cyan' }
        'OK'   { 'Green' }
        'WARN' { 'Yellow' }
        'ERR'  { 'Red' }
    }

    Write-Host "[$Level] $Message" -ForegroundColor $color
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

function Show-JoinState {
    Write-Log 'Estado de union del equipo (dsregcmd)...' 'INFO'

    $out = & dsregcmd.exe /status 2>$null
    if (-not $out) {
        Write-Log 'dsregcmd no disponible' 'WARN'
        return
    }

    foreach ($campo in @('AzureAdJoined', 'DomainJoined', 'WorkplaceJoined', 'TenantName')) {
        $linea = $out | Where-Object { $_ -match "^\s*$campo\s*:" } | Select-Object -First 1
        if ($linea) { Write-Log $linea.Trim() 'INFO' }
    }
}

function Stop-NewOutlook {
    Write-Log 'Cerrando el nuevo Outlook...' 'INFO'

    Get-Process -Name 'olk' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2

    if (-not $WhatIfPreference -and (Get-Process -Name 'olk' -ErrorAction SilentlyContinue)) {
        Write-Log 'olk sigue abierto; cerrarlo a mano y repetir' 'ERR'
        exit 1
    }
}

function Backup-Folder {
    param([string]$Path)

    if (-not (Test-Path $Path)) {
        Write-Log "No existe: $Path" 'INFO'
        return
    }

    $nuevo = '{0}.bak-{1}' -f (Split-Path $Path -Leaf), $script:Stamp
    try {
        Rename-Item -LiteralPath $Path -NewName $nuevo -ErrorAction Stop
        Write-Log "Renombrado: $Path -> $nuevo" 'OK'
    }
    catch {
        Write-Log "No se pudo renombrar (en uso?): $Path" 'WARN'
    }
}

function Reset-NewOutlookApp {
    if ($SkipAppReset) {
        Write-Log 'Reset de la app omitido' 'WARN'
        return
    }

    Import-Module Appx -ErrorAction SilentlyContinue
    $pkg = Get-AppxPackage -Name 'Microsoft.OutlookForWindows' -ErrorAction SilentlyContinue
    if (-not $pkg) {
        Write-Log 'Microsoft.OutlookForWindows no instalado para este usuario' 'WARN'
        return
    }

    if (-not (Get-Command Reset-AppxPackage -ErrorAction SilentlyContinue)) {
        Write-Log 'Reset-AppxPackage no disponible: Configuracion > Aplicaciones > Outlook (new) > Restablecer' 'WARN'
        return
    }

    try {
        $pkg | Reset-AppxPackage -ErrorAction Stop
        Write-Log 'App del nuevo Outlook reseteada' 'OK'
    }
    catch {
        Write-Log "Fallo Reset-AppxPackage: $($_.Exception.Message)" 'WARN'
    }
}

function Set-ClassicOutlook {
    $key = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Preferences'
    try {
        New-Item -Path $key -Force -ErrorAction Stop | Out-Null
        Set-ItemProperty -Path $key -Name 'UseNewOutlook' -Value 0 -Type DWord -ErrorAction Stop
        Write-Log 'Outlook clasico por defecto (UseNewOutlook=0)' 'OK'
    }
    catch {
        Write-Log 'No se pudo fijar UseNewOutlook=0' 'WARN'
    }
}

$script:Stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

Write-Log '==== RESET NUEVO OUTLOOK ====' 'INFO'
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
    Write-Log "$($_.Exception.Message) Ejecuta el script en el PowerShell normal del usuario afectado, sin elevar." 'ERR'
    exit 1
}
if (-not $PSCmdlet.ShouldProcess($oneAuthTarget.UserName, 'Resetear el nuevo Outlook')) { return }
$ConfirmPreference = 'None'

Show-JoinState
Stop-NewOutlook

$carpetas = @('Olk')
if (-not $SkipCredentialCache) { $carpetas += 'IdentityCache' }
foreach ($c in $carpetas) {
    Backup-Folder -Path (Join-Path $env:LOCALAPPDATA "Microsoft\$c")
}

if (-not $SkipCredentialCache) {
    Remove-OneAuthCache -Target $oneAuthTarget -LogMessage { param($message, $level); Write-Log $message $level }
    Write-Log 'Teams/Word pueden pedir iniciar sesion tras la limpieza de credenciales' 'INFO'
}

if ($SwitchToClassic) {
    Set-ClassicOutlook
    if (-not $NoStart) { Start-Process 'outlook.exe' }
}
else {
    Reset-NewOutlookApp
    if (-not $NoStart) { Start-Process 'shell:AppsFolder\Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows' }
    Write-Log 'Al abrir: "Usar otra cuenta" y entrar con la cuenta del buzon, no con la de Windows' 'INFO'
}
Write-Log '==== RESET COMPLETADO ====' 'OK'
