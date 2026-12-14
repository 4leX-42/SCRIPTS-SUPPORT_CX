<#
.SYNOPSIS
    [ES] Re-registra el complemento de reunion de Teams en Outlook clasico y lo blinda. Borra OneAuth del usuario objetivo.
    [EN] Re-registers the Teams meeting add-in in classic Outlook and hardens it. Deletes the target user's OneAuth cache.

.DESCRIPTION
    Elimina por completo la cache OneAuth del usuario objetivo. Se regenera al iniciar sesion.

    [ES]
    Va un paso mas alla que 02-repair-teams-outlook-addin: en vez de borrar caches,
    ataca el registro COM. Cierra Outlook, localiza Microsoft.Teams.AddinLoader.dll
    con la arquitectura que le toca a Outlook, lo vuelve a registrar por usuario
    (regsvr32 /n /i:user), fuerza LoadBehavior = 3, limpia Resiliency y anade el
    ProgID a doNotDisableAddinList y addinlist por policy de usuario, para que
    Outlook no lo vuelva a deshabilitar por lento.

    Se ejecuta como el usuario afectado; no necesita admin (las claves de HKLM se
    saltan si no hay permisos). Usar cuando el complemento reaparece deshabilitado
    una y otra vez despues de limpiar caches.

    [EN]
    Goes one step further than 02-repair-teams-outlook-addin: instead of clearing
    caches it goes after the COM registration. Closes Outlook, locates
    Microsoft.Teams.AddinLoader.dll for Outlook's own bitness, re-registers it
    per-user (regsvr32 /n /i:user), forces LoadBehavior = 3, clears Resiliency and
    adds the ProgID to doNotDisableAddinList and addinlist through user policy, so
    Outlook stops disabling it for being slow.

    Runs as the affected user; admin not required (HKLM keys are skipped when
    permissions are missing). Use it when the add-in keeps coming back disabled
    after cache cleanups.

.PARAMETER NoKillOutlook
    [ES] No cierra Outlook. El re-registro COM puede no aplicar hasta reiniciarlo.
    [EN] Leaves Outlook running. The COM re-registration may not apply until restart.

.EXAMPLE
    .-repair-teams-addin-com.ps1

.EXAMPLE
    .-repair-teams-addin-com.ps1 -NoKillOutlook

.PARAMETER TargetUser
    Usuario de Windows para OneAuth (DOMINIO\usuario o usuario). Si se omite,
    detecta la sesion interactiva. Las demas operaciones conservan su propio contexto.

.NOTES
    Contexto: usuario
    [ES] Se ejecuta como el usuario afectado. PowerShell 5.1 y 7. Windows 10 y 11.
    [EN] Run as the affected user. PowerShell 5.1 and 7. Windows 10 and 11.
#>

[CmdletBinding()]
param(
    [switch]$NoKillOutlook,
    [string]$TargetUser
)

$ErrorActionPreference = 'Stop'
$ProgId = 'TeamsAddin.FastConnect'

function Write-Step  { param($m) Write-Host "[*] $m" -ForegroundColor Cyan }
function Write-Ok    { param($m) Write-Host "[+] $m" -ForegroundColor Green }
function Write-Warn2 { param($m) Write-Host "[!] $m" -ForegroundColor Yellow }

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

# ---------------------------------------------------------------- 0. Outlook
if (-not $NoKillOutlook) {
    $ol = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
    if ($ol) {
        Write-Step "Cerrando Outlook..."
        $ol | ForEach-Object { $_.CloseMainWindow() | Out-Null }
        Start-Sleep -Seconds 5
        Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Stop-Process -Force
        Start-Sleep -Seconds 2
        Write-Ok "Outlook cerrado."
    } else {
        Write-Ok "Outlook no estaba abierto."
    }
}

# ------------------------------------------------- 1. Localizar AddinLoader
Write-Step "Buscando Microsoft.Teams.AddinLoader.dll ..."

$searchRoots = @(
    (Join-Path $env:LOCALAPPDATA 'Microsoft\TeamsMeetingAddin'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\TeamsMeetingAdd-in'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\TeamsMeetingAddins')
) | Where-Object { Test-Path $_ }

$dlls = @()
foreach ($root in $searchRoots) {
    $dlls += Get-ChildItem -Path $root -Filter 'Microsoft.Teams.AddinLoader.dll' -Recurse -ErrorAction SilentlyContinue
}

if (-not $dlls) {
    Write-Warn2 "No se encontro AddinLoader.dll. Reinstala/actualiza el cliente de Teams (el add-in se despliega con Teams)."
} else {
    # Bitness de Outlook decide x64 vs x86
    $bitness = 'x64'
    try {
        $plat = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop).Platform
        if ($plat -eq 'x86') { $bitness = 'x86' }
    } catch {
        if (-not [Environment]::Is64BitOperatingSystem) { $bitness = 'x86' }
    }
    Write-Ok "Outlook detectado como $bitness."

    $target = $dlls |
        Where-Object { $_.FullName -match "\\$bitness\\" } |
        Sort-Object { try { [version]($_.Directory.Parent.Name) } catch { [version]'0.0.0.0' } } -Descending |
        Select-Object -First 1

    if (-not $target) { $target = $dlls | Select-Object -First 1 }
    Write-Ok "DLL: $($target.FullName)"

    if ($bitness -eq 'x86') {
        $regsvr = Join-Path $env:WINDIR 'SysWOW64\regsvr32.exe'
    } else {
        $regsvr = Join-Path $env:WINDIR 'System32\regsvr32.exe'
    }

    Write-Step "Re-registrando COM por usuario (regsvr32 /n /i:user) ..."
    & $regsvr /s /u "$($target.FullName)" 2>$null
    Start-Sleep -Seconds 1
    & $regsvr /n /i:user /s "$($target.FullName)"
    Start-Sleep -Seconds 2
    Write-Ok "regsvr32 ejecutado."
}

# --------------------------------------------- 2. LoadBehavior en HKCU/HKLM
Write-Step "Forzando LoadBehavior = 3 ..."

$addinKeys = @(
    "HKCU:\SOFTWARE\Microsoft\Office\Outlook\Addins\$ProgId",
    "HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins\$ProgId",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins\$ProgId"
)

foreach ($k in $addinKeys) {
    if (Test-Path $k) {
        try {
            Set-ItemProperty -Path $k -Name 'LoadBehavior' -Value 3 -Type DWord -Force
            Write-Ok "LoadBehavior=3 -> $k"
        } catch {
            Write-Warn2 "Sin permisos para $k (requiere admin). Continuo."
        }
    }
}

$hkcuAddin = "HKCU:\SOFTWARE\Microsoft\Office\Outlook\Addins\$ProgId"
if (-not (Test-Path $hkcuAddin)) {
    New-Item -Path $hkcuAddin -Force | Out-Null
    New-ItemProperty -Path $hkcuAddin -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null
    New-ItemProperty -Path $hkcuAddin -Name 'FriendlyName' -Value 'Microsoft Teams Meeting Add-in for Microsoft Office' -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $hkcuAddin -Name 'Description'  -Value 'Microsoft Teams Meeting Add-in for Microsoft Office' -PropertyType String -Force | Out-Null
    Write-Ok "Clave HKCU del add-in creada."
}

# ------------------------------------------------------- 3. Limpiar Resiliency
Write-Step "Limpiando Resiliency (DisabledItems / CrashingAddinList) ..."

$officeVersions = @('16.0','15.0','14.0')
$cleaned = 0

foreach ($v in $officeVersions) {
    $resBase = "HKCU:\SOFTWARE\Microsoft\Office\$v\Outlook\Resiliency"
    if (-not (Test-Path $resBase)) { continue }

    foreach ($sub in @('DisabledItems','CrashingAddinList','DoNotDisableAddinList','NotificationReminderApps')) {
        $p = Join-Path $resBase $sub
        if (Test-Path $p) {
            Remove-Item -Path $p -Recurse -Force -ErrorAction SilentlyContinue
            Write-Ok "Borrado: $p"
            $cleaned++
        }
    }
}
if ($cleaned -eq 0) { Write-Ok "Nada que limpiar en Resiliency." }

# ------------------------------- 4. Blindar contra auto-deshabilitado
Write-Step "Blindando add-in contra auto-deshabilitado ..."

$polRes = 'HKCU:\SOFTWARE\Policies\Microsoft\Office\16.0\outlook\resiliency\doNotDisableAddinList'
New-Item -Path $polRes -Force | Out-Null
New-ItemProperty -Path $polRes -Name $ProgId -Value 1 -PropertyType DWord -Force | Out-Null
Write-Ok "doNotDisableAddinList <- $ProgId = 1"

$polAddinList = 'HKCU:\SOFTWARE\Policies\Microsoft\Office\16.0\outlook\resiliency\addinlist'
New-Item -Path $polAddinList -Force | Out-Null
New-ItemProperty -Path $polAddinList -Name $ProgId -Value 1 -PropertyType DWord -Force | Out-Null
Write-Ok "addinlist <- $ProgId = 1 (siempre habilitado)"

$polOutlook = 'HKCU:\SOFTWARE\Policies\Microsoft\Office\16.0\outlook\options\general'
New-Item -Path $polOutlook -Force | Out-Null
New-ItemProperty -Path $polOutlook -Name 'DisableAddinCrashDetection'    -Value 1 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $polOutlook -Name 'DisableAllAddinCrashDetection' -Value 1 -PropertyType DWord -Force | Out-Null
Write-Ok "Deteccion de crash de add-ins desactivada (policy de usuario)."

# ------------------------------------------- 5. Limpiar caches
Write-Step "Limpiando caches relacionadas ..."

try {
    $oneAuthTarget = Get-TargetUserProfile -TargetUser $TargetUser
    Remove-OneAuthCache -Target $oneAuthTarget -KeepOutlook:$NoKillOutlook -LogMessage {
        param($message, $level)
        switch ($level) {
            'OK' { Write-Ok $message }
            'WARN' { Write-Warn2 $message }
            default { Write-Step $message }
        }
    }
} catch {
    Write-Warn2 "OneAuth FAIL: $($_.Exception.Message)"
}

$caches = @(
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\WebServiceCache'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Teams\meeting-addin')
)
foreach ($c in $caches) {
    if (Test-Path $c) {
        Remove-Item -Path (Join-Path $c '*') -Recurse -Force -ErrorAction SilentlyContinue
        Write-Ok "Cache limpiada: $c"
    }
}

# ------------------------------------------------------------- 6. Verificacion
Write-Host ""
Write-Step "Estado final:"
foreach ($k in $addinKeys) {
    if (Test-Path $k) {
        $lb = (Get-ItemProperty -Path $k -ErrorAction SilentlyContinue).LoadBehavior
        Write-Host ("    {0}  LoadBehavior={1}" -f $k, $lb)
    }
}

$stillDisabled = $false
foreach ($v in $officeVersions) {
    if (Test-Path "HKCU:\SOFTWARE\Microsoft\Office\$v\Outlook\Resiliency\DisabledItems") { $stillDisabled = $true }
}
if ($stillDisabled) { Write-Warn2 "DisabledItems reaparecio." } else { Write-Ok "DisabledItems limpio." }

Write-Host ""
Write-Ok "Listo. Abre Outlook y comprueba Archivo > Opciones > Complementos."
Write-Host "    Si vuelve a caer: Archivo > Opciones > Centro de confianza > Configuracion" -ForegroundColor DarkGray
Write-Host "    del Centro de confianza > Complementos (desmarcar 'Requerir firma de editor de confianza')." -ForegroundColor DarkGray
