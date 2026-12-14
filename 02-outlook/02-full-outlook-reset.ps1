#requires -version 5.1

<#
.SYNOPSIS
    [ES] Resetea Outlook clasico, borra OneAuth y recrea el perfil con la cuenta detectada.
    [EN] Resets classic Outlook, deletes OneAuth and recreates the profile with the detected account.
.DESCRIPTION
    Ejecutar en el PowerShell normal del usuario afectado.
    1. Cierra Outlook y guarda en memoria la cuenta del perfil predeterminado,
       la identidad de Office o el UPN (User Principal Name) de Windows.
    2. Limpia complementos, Resiliency, panel de navegacion y caches.
    3. Exporta el registro a %TEMP% y elimina los perfiles tras verificar el respaldo.
    4. Limpia Autodiscover, credenciales cacheadas de Office/Outlook y OneAuth.
    5. Crea y abre el perfil predeterminado. Si la cuenta coincide con el UPN,
       intenta configurarla automaticamente con ZeroConfigExchange temporal.
       Si hace falta el asistente, deja el correo en el portapapeles.
       Outlook puede pedir autenticacion. Las directivas de empresa se respetan.
.PARAMETER SkipProfileReset
    Conserva los perfiles existentes y abre Outlook como de costumbre.
.PARAMETER SkipOST
    Conserva los archivos .ost durante la limpieza por patrones.
.PARAMETER SkipRoamCache
    Omite las carpetas temporales de adjuntos, formularios y registros de Outlook.
.PARAMETER DeleteWholeLocalOutlookFolder
    Vacia todo Microsoft\Outlook de AppData\Local, incluidos archivos .pst y .ost
    que se hayan guardado ahi. Tiene prioridad sobre -SkipOST.
.PARAMETER TargetUser
    Cuenta de Windows (DOMINIO\usuario o usuario). Debe coincidir con la cuenta
    de este PowerShell y con el usuario detectado en la sesion interactiva.
.PARAMETER Email
    Direccion de correo que se usara para el perfil en lugar de la detectada.
.PARAMETER ProfileName
    Nombre del perfil predeterminado nuevo. Por defecto, Outlook.
.PARAMETER WaitSeconds
    Tiempo maximo de espera de la cuenta cuando se activa ZeroConfigExchange
    temporalmente. Por defecto, 600 segundos.
.PARAMETER NoRecreate
    Elimina los perfiles y abre Outlook sin crear un perfil previamente.
.PARAMETER WhatIf
    Muestra la operacion prevista sin cerrar aplicaciones ni cambiar el equipo.
.EXAMPLE
    Set-ExecutionPolicy -Scope Process Bypass -Force; [Net.ServicePointManager]::SecurityProtocol=3072; $f="$env:TEMP\02-full-outlook-reset.ps1"; irm https://raw.githubusercontent.com/andersen-labs/SCRIPTS-SUPPORT_CX/main/02-outlook/02-full-outlook-reset.ps1 -OutFile $f; & $f
.NOTES
    Contexto: usuario
    Windows PowerShell 5.1 y PowerShell 7.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [switch]$SkipProfileReset,
    [switch]$SkipOST,
    [switch]$SkipRoamCache,
    [switch]$DeleteWholeLocalOutlookFolder,
    [string]$TargetUser,
    [ValidatePattern('^\s*[^@\s]+@[^@\s]+\.[^@\s]+\s*$')]
    [string]$Email,
    [ValidatePattern('^[^\s\\/:*?"<>|\p{Cc}][^\\/:*?"<>|\p{Cc}]{0,254}$')]
    [string]$ProfileName = 'Outlook',
    [ValidateRange(1, 86400)]
    [int]$WaitSeconds = 600,
    [switch]$NoRecreate
)

$ErrorActionPreference = 'Continue'
$logFile = $null
$backupDir = $null
$warningCount = 0
$errorCount = 0

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','OK','WARN','ERR')]
        [string]$Level = 'INFO'
    )

    $color = switch ($Level) {
        'INFO' { 'Cyan' }
        'OK'   { 'Green' }
        'WARN' { $script:warningCount++; 'Yellow' }
        'ERR'  { $script:errorCount++; 'Red' }
    }

    $line = '[{0:HH:mm:ss}] [{1}] {2}' -f (Get-Date), $Level, $Message
    Write-Host $line -ForegroundColor $color
    if ($logFile) {
        try {
            Add-Content -LiteralPath $logFile -Value $line -Encoding UTF8 -ErrorAction Stop
        } catch {
            $script:warningCount++
            Write-Warning "No se pudo escribir el log: $($_.Exception.Message)"
        }
    }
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

function ConvertFrom-RegText {
    param($Value)
    # MAPI guarda 'Account Name' / 'Email' como REG_BINARY UTF-16LE terminado en nulo
    if ($Value -is [byte[]]) { return [Text.Encoding]::Unicode.GetString($Value).Trim([char]0).Trim() }
    if ($null -ne $Value)    { return ([string]$Value).Trim() }
    return ''
}

function Get-OutlookAccounts {
    param([string[]]$Roots)
    $mailRx = '^[^@\s]+@[^@\s]+\.[^@\s]+$'
    $list = @(); $i = 0
    foreach ($root in $Roots) {
        $profiles = Join-Path $root 'Profiles'
        if (-not (Test-Path -LiteralPath $profiles -ErrorAction Stop)) { continue }
        $def = (Get-ItemProperty -LiteralPath $root -ErrorAction Stop).DefaultProfile
        foreach ($p in (Get-ChildItem -LiteralPath $profiles -ErrorAction Stop)) {
            $accRoot = Join-Path $p.PSPath '9375CFF0413111d3B88A00104B2A6676'
            if (-not (Test-Path -LiteralPath $accRoot -ErrorAction Stop)) { continue }
            foreach ($a in (Get-ChildItem -LiteralPath $accRoot -ErrorAction Stop)) {
                $props = Get-ItemProperty -LiteralPath $a.PSPath -ErrorAction Stop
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

function Get-OutlookRoots {
    param([string]$OfficeBase)

    if (Test-Path -LiteralPath $OfficeBase -ErrorAction Stop) {
        Get-ChildItem -LiteralPath $OfficeBase -ErrorAction Stop |
            Where-Object { $_.PSChildName -match '^\d+\.\d+$' } |
            Sort-Object { [version]$_.PSChildName } -Descending |
            ForEach-Object {
                $root = Join-Path $_.PSPath 'Outlook'
                if (Test-Path -LiteralPath $root -ErrorAction Stop) {
                    Join-Path $OfficeBase "$($_.PSChildName)\Outlook"
                }
            }
    }
}

function Get-OutlookAccountSelection {
    param(
        [string[]]$Roots,
        [string]$OfficeBase,
        [string]$Version,
        [string]$Email,
        [string]$WindowsUpn
    )

    $mailRx = '^[^@\s]+@[^@\s]+\.[^@\s]+$'
    $accounts = @(Get-OutlookAccounts -Roots $Roots)
    $source = 'parametro -Email'
    if (-not $Email -and $accounts.Count) {
        $Email = $accounts[0].Email
        $source = "perfil '$($accounts[0].Profile)'"
    }
    if (-not $Email) {
        $identity = Join-Path $OfficeBase "$Version\Common\Identity\Identities"
        if (Test-Path -LiteralPath $identity -ErrorAction Stop) {
            $Email = Get-ChildItem -LiteralPath $identity -ErrorAction Stop |
                ForEach-Object { (Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction Stop).EmailAddress } |
                Where-Object { $_ -match $mailRx } | Select-Object -First 1
            $source = 'identidad de Office'
        }
    }
    if (-not $Email -and $WindowsUpn -match $mailRx) {
        $Email = $WindowsUpn
        $source = 'UPN de Windows'
    }
    if (-not $Email) { $source = 'sin cuenta detectada' }

    [pscustomobject]@{
        Email = if ($Email) { $Email.Trim().ToLowerInvariant() } else { '' }
        Source = $source
    }
}

function Get-OutlookExecutable {
    foreach ($hive in 'HKLM:', 'HKCU:') {
        $path = "$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
        if (-not (Test-Path -LiteralPath $path -ErrorAction Stop)) { continue }
        $exe = (Get-Item -LiteralPath $path -ErrorAction Stop).GetValue('')
        if ($exe -and (Test-Path -LiteralPath $exe -PathType Leaf -ErrorAction Stop)) { return $exe }
    }
    return 'outlook.exe'
}

function Stop-OutlookProcesses {
    param([int]$SessionId)

    $names = @('outlook','olk','ucmapi')
    $processes = @(Get-Process -Name $names -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $SessionId })
    if (-not $processes.Count) {
        Write-Log 'Outlook no estaba abierto.'
        return
    }

    $processes | Stop-Process -Force -ErrorAction Stop
    Start-Sleep -Seconds 3
    if (Get-Process -Name $names -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $SessionId }) {
        throw 'Outlook sigue abierto. Cierralo y vuelve a lanzar la reparacion.'
    }
    Write-Log 'Procesos de Outlook cerrados en la sesion objetivo.' 'OK'
}

function Disable-OutlookAddins {
    $regPaths = @(
        'HKCU:\Software\Microsoft\Office\Outlook\Addins',
        'HKLM:\Software\Microsoft\Office\Outlook\Addins',
        'HKLM:\Software\WOW6432Node\Microsoft\Office\Outlook\Addins'
    )

    foreach ($path in $regPaths) {
        try {
            if (-not (Test-Path -LiteralPath $path -ErrorAction Stop)) { continue }
            foreach ($addin in Get-ChildItem -LiteralPath $path -ErrorAction Stop) {
                try {
                    Set-ItemProperty -LiteralPath $addin.PSPath -Name LoadBehavior -Value 0 -Type DWord -ErrorAction Stop
                    Write-Log "Add-in deshabilitado: $($addin.PSChildName)" 'OK'
                } catch {
                    Write-Log "No se pudo deshabilitar $($addin.PSChildName): $($_.Exception.Message)" 'WARN'
                }
            }
        } catch {
            Write-Log "No se pudo enumerar $path. $($_.Exception.Message)" 'WARN'
        }
    }
}

function Remove-OutlookRegistryKey {
    param([string]$Path)

    if (Test-Path -LiteralPath $Path -ErrorAction Stop) {
        Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
        if (Test-Path -LiteralPath $Path -ErrorAction Stop) { throw "La clave sigue presente: $Path" }
        Write-Log "Clave eliminada: $Path" 'OK'
    }
}

function Clear-OutlookResiliency {
    param([string[]]$Roots)

    foreach ($root in $Roots) {
        foreach ($name in 'DisabledItems', 'CrashingAddinList', 'StartupItems') {
            try {
                Remove-OutlookRegistryKey -Path "$root\Resiliency\$name"
            } catch {
                Write-Log "No se pudo limpiar $name en $root. $($_.Exception.Message)" 'WARN'
            }
        }
    }
}

function Reset-NavigationPane {
    param([string[]]$Roots)

    $roam = Join-Path $env:APPDATA 'Microsoft\Outlook'
    foreach ($root in $Roots) {
        try {
            $profiles = "$root\Profiles"
            if (-not (Test-Path -LiteralPath $profiles -ErrorAction Stop)) { continue }
            foreach ($navProfile in Get-ChildItem -LiteralPath $profiles -ErrorAction Stop) {
                $config = Join-Path $roam ($navProfile.PSChildName + '.xml')
                if (Test-Path -LiteralPath $config -PathType Leaf -ErrorAction Stop) {
                    Remove-Item -LiteralPath $config -Force -ErrorAction Stop
                    Write-Log "Panel de navegacion limpiado: $($navProfile.PSChildName)" 'OK'
                }
            }
        } catch {
            Write-Log "No se pudo limpiar el panel de navegacion en $root. $($_.Exception.Message)" 'WARN'
        }
    }
}

function Remove-FilesByPattern {
    param(
        [string]$BasePath,
        [string[]]$Patterns,
        [string]$Exclude,
        [switch]$Recurse
    )

    if (-not (Test-Path -LiteralPath $BasePath)) { return }

    foreach ($pattern in $Patterns) {
        try {
            $items = Get-ChildItem -LiteralPath $BasePath -Filter $pattern -File -Force -ErrorAction Stop -Recurse:$Recurse
            foreach ($item in $items) {
                if ($Exclude -and $item.Name -like $Exclude) { continue }
                try {
                    Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop
                    Write-Log "Borrado: $($item.FullName)" 'OK'
                } catch {
                    Write-Log "No se pudo borrar $($item.FullName). $($_.Exception.Message)" 'WARN'
                }
            }
        } catch {
            Write-Log "Error leyendo patron $pattern en $BasePath. $($_.Exception.Message)" 'WARN'
        }
    }
}

function Remove-FolderContent {
    param(
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) { return }

    try {
        $items = Get-ChildItem -LiteralPath $Path -Force -ErrorAction Stop
        foreach ($item in $items) {
            try {
                Remove-Item -LiteralPath $item.FullName -Recurse -Force -ErrorAction Stop
                Write-Log "Eliminado: $($item.FullName)" 'OK'
            } catch {
                Write-Log "No se pudo eliminar $($item.FullName). $($_.Exception.Message)" 'WARN'
            }
        }
    } catch {
        Write-Log "No se pudo procesar $Path. $($_.Exception.Message)" 'WARN'
    }
}

function Clear-OutlookCaches {
    $localOutlook = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'
    $roamOutlook = Join-Path $env:APPDATA 'Microsoft\Outlook'

    Remove-FilesByPattern -BasePath (Join-Path $env:LOCALAPPDATA 'Microsoft\Office') -Patterns '*.officeUI' -Recurse
    Remove-FilesByPattern -BasePath (Join-Path $env:APPDATA 'Microsoft\Office') -Patterns '*.officeUI' -Recurse
    if (-not $DeleteWholeLocalOutlookFolder) {
        Remove-FilesByPattern -BasePath $localOutlook -Patterns '*.xml','*.dat','*.tmp','*.oab','*.fav' -Exclude '*autodiscover*.xml' -Recurse
        if (-not $SkipOST) {
            Remove-FilesByPattern -BasePath $localOutlook -Patterns '*.ost' -Recurse
        }
    }
    Remove-FilesByPattern -BasePath $roamOutlook -Patterns '*.xml','*.dat','*.tmp','*.srs' -Exclude '*autodiscover*.xml' -Recurse

    if (-not $SkipRoamCache) {
        Remove-FolderContent -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\INetCache\Content.Outlook')
        Remove-FolderContent -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\FORMS')
        Remove-FolderContent -Path (Join-Path $env:TEMP 'Outlook Logging')
    }
}



function Backup-RegKey {
    param([string]$Path, [string]$Directory)

    if (-not (Test-Path -LiteralPath $Path -ErrorAction Stop)) { return }
    $regPath = $Path.Replace(':', '')
    $file = Join-Path $Directory (($regPath -replace '\\', '_') + '.reg')
    & reg.exe export $regPath $file /y *> $null
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $file -PathType Leaf -ErrorAction Stop)) {
        throw "No se pudo exportar $Path. Se detiene el borrado de perfiles."
    }
    Write-Log "Respaldo verificado: $file" 'OK'
}

function Backup-And-RemoveProfiles {
    param([string[]]$Roots, [string]$Directory)

    $legacy = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles'
    foreach ($root in $Roots) { Backup-RegKey -Path $root -Directory $Directory }
    if ($SkipProfileReset) {
        Write-Log 'Se conservan los perfiles existentes (-SkipProfileReset).'
        return
    }

    Backup-RegKey -Path $legacy -Directory $Directory
    foreach ($root in $Roots) {
        Remove-OutlookRegistryKey -Path "$root\Profiles"
        $props = Get-ItemProperty -LiteralPath $root -ErrorAction Stop
        if ($props.PSObject.Properties['DefaultProfile']) {
            Remove-ItemProperty -LiteralPath $root -Name DefaultProfile -Force -ErrorAction Stop
            $props = Get-ItemProperty -LiteralPath $root -ErrorAction Stop
            if ($props.PSObject.Properties['DefaultProfile']) { throw "DefaultProfile sigue presente: $root" }
            Write-Log "DefaultProfile eliminado: $root" 'OK'
        }
    }
    Remove-OutlookRegistryKey -Path $legacy
}

function Clear-AutodiscoverCache {
    param([string[]]$Roots)

    foreach ($root in $Roots) {
        try {
            Remove-OutlookRegistryKey -Path "$root\AutoDiscover"
        } catch {
            Write-Log "No se pudo limpiar Autodiscover en $root. $($_.Exception.Message)" 'WARN'
        }
    }
    foreach ($appData in $env:LOCALAPPDATA, $env:APPDATA) {
        Remove-FilesByPattern -BasePath (Join-Path $appData 'Microsoft\Outlook') -Patterns '*autodiscover*.xml' -Recurse
    }
    if ($DeleteWholeLocalOutlookFolder) {
        Remove-FolderContent -Path (Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook')
    }
}

function Clear-OutlookCredentials {
    $patterns = 'MicrosoftOffice|Outlook|Exchange|outlook\.office365\.com|autodiscover|msoidssp'
    try {
        $lines = & cmdkey.exe /list 2>$null
        if ($LASTEXITCODE -ne 0) { throw "cmdkey /list devolvio $LASTEXITCODE" }
        # cmdkey traduce la etiqueta de la linea, pero mantiene el prefijo del destino.
        $targets = @(
            foreach ($line in $lines) {
                if ($line -match '(?i)\b(?:LegacyGeneric|Domain|DomainExtended|Generic):target=(.+)$') {
                    $name = $Matches[1].Trim()
                    if ($name -match $patterns) { $name }
                }
            }
        )
        if (-not $targets.Count) { Write-Log 'Sin credenciales relacionadas.' }
        $removed = 0
        foreach ($credentialTarget in $targets | Sort-Object -Unique) {
            & cmdkey.exe "/delete:$credentialTarget" *> $null
            if ($LASTEXITCODE -eq 0) { $removed++ }
            else { Write-Log "No se pudo borrar una credencial relacionada (cmdkey: $LASTEXITCODE)." 'WARN' }
        }
        if ($removed) { Write-Log "Credenciales relacionadas borradas: $removed" 'OK' }
    } catch {
        Write-Log "No se pudieron limpiar las credenciales: $($_.Exception.Message)" 'WARN'
    }
}

function Start-OutlookClean {
    param([string]$Executable, [string]$OutlookProfile)

    if ($OutlookProfile) {
        Start-Process -FilePath $Executable -ArgumentList '/profile', ('"{0}"' -f $OutlookProfile) -ErrorAction Stop
    } else {
        Start-Process -FilePath $Executable -ErrorAction Stop
    }
    Write-Log 'Outlook iniciado.' 'OK'
}

function Initialize-OutlookProfile {
    param(
        [string]$Root,
        [string]$Version,
        [string]$OutlookProfile,
        [string]$Address,
        [string]$WindowsUpn,
        [string]$Executable,
        [int]$Timeout,
        [int]$SessionId
    )

    $profiles = Join-Path $Root 'Profiles'
    if (Test-Path -LiteralPath (Join-Path $profiles $OutlookProfile) -ErrorAction Stop) {
        throw "El perfil $OutlookProfile sigue presente. No se sobrescribira."
    }
    if (-not (Test-Path -LiteralPath $profiles -ErrorAction Stop)) {
        New-Item -Path $profiles -Force -ErrorAction Stop | Out-Null
    }
    New-Item -Path $profiles -Name $OutlookProfile -ErrorAction Stop | Out-Null
    Set-ItemProperty -LiteralPath $Root -Name DefaultProfile -Value $OutlookProfile -Type String -ErrorAction Stop
    if ((Get-ItemProperty -LiteralPath $Root -Name DefaultProfile -ErrorAction Stop).DefaultProfile -ne $OutlookProfile) {
        throw "No se pudo verificar DefaultProfile='$OutlookProfile'."
    }
    $script:profileCreated = $true
    Write-Log "Perfil vacio creado y predeterminado: $OutlookProfile" 'OK'

    if ($Address) {
        try { Set-Clipboard -Value $Address -ErrorAction Stop }
        catch { Write-Log "No se pudo copiar el correo al portapapeles: $($_.Exception.Message)" 'WARN' }
    }

    $policy = $null
    $policyKey = "HKCU:\Software\Policies\Microsoft\Office\$Version\Outlook\AutoDiscover"
    if (Test-Path -LiteralPath $policyKey -ErrorAction Stop) {
        $policy = (Get-ItemProperty -LiteralPath $policyKey -ErrorAction Stop).PSObject.Properties['ZeroConfigExchange']
    }

    $adKey = Join-Path $Root 'AutoDiscover'
    $localZero = $null
    if (Test-Path -LiteralPath $adKey -ErrorAction Stop) {
        $localZero = (Get-ItemProperty -LiteralPath $adKey -ErrorAction Stop).PSObject.Properties['ZeroConfigExchange']
    }
    $useZero = -not $policy -and -not $localZero -and $Address -and $WindowsUpn -and ($Address -eq $WindowsUpn)
    if (-not $useZero) {
        if ($policy) {
            Write-Log "Se respeta la directiva ZeroConfigExchange=$($policy.Value)."
            if ($policy.Value -eq 1 -and $Address -and $Address -ne $WindowsUpn) {
                Write-Log 'La directiva puede configurar otra cuenta. Comprueba el correo al abrir Outlook.' 'WARN'
            }
        } elseif ($localZero) {
            Write-Log 'ZeroConfigExchange local sigue presente. Se conserva su valor y Outlook aplicara esa configuracion.' 'WARN'
        } else {
            Write-Log 'Completa el asistente de Outlook. Pega el correo si esta disponible en el portapapeles.'
        }
        Start-OutlookClean -Executable $Executable -OutlookProfile $OutlookProfile
        return
    }

    $removeZero = $false
    $configured = $false
    try {
        if (-not (Test-Path -LiteralPath $adKey -ErrorAction Stop)) {
            New-Item -Path $adKey -Force -ErrorAction Stop | Out-Null
        }
        New-ItemProperty -LiteralPath $adKey -Name ZeroConfigExchange -Value 1 -PropertyType DWord -ErrorAction Stop | Out-Null
        $removeZero = $true
        Start-OutlookClean -Executable $Executable -OutlookProfile $OutlookProfile
        Write-Log "Esperando hasta $Timeout segundos a que Outlook registre la cuenta. Completa la autenticacion si Outlook la solicita."
        $deadline = (Get-Date).AddSeconds($Timeout)
        do {
            $configured = [bool](Get-OutlookAccounts -Roots $Root | Where-Object {
                $_.Profile -eq $OutlookProfile -and $_.Email -eq $Address
            } | Select-Object -First 1)
            if ($configured) { break }
            if (-not (Get-Process -Name 'outlook' -ErrorAction SilentlyContinue |
                    Where-Object { $_.SessionId -eq $SessionId })) { break }
            $remaining = ($deadline - (Get-Date)).TotalMilliseconds
            if ($remaining -le 0) { break }
            Start-Sleep -Milliseconds ([int][Math]::Min(2000, [Math]::Ceiling($remaining)))
        } while ((Get-Date) -lt $deadline)
    } finally {
        if ($removeZero) {
            try {
                $props = Get-ItemProperty -LiteralPath $adKey -ErrorAction Stop
                if ($props.PSObject.Properties['ZeroConfigExchange']) {
                    Remove-ItemProperty -LiteralPath $adKey -Name ZeroConfigExchange -Force -ErrorAction Stop
                    $props = Get-ItemProperty -LiteralPath $adKey -ErrorAction Stop
                    if ($props.PSObject.Properties['ZeroConfigExchange']) { throw 'El valor sigue presente.' }
                }
                Write-Log 'ZeroConfigExchange temporal retirado.' 'OK'
            } catch {
                Write-Log "No se pudo retirar ZeroConfigExchange temporal: $($_.Exception.Message)" 'ERR'
            }
        }
    }

    if ($configured) {
        Write-Log "Cuenta $Address detectada en el perfil $OutlookProfile." 'OK'
    } else {
        if (Get-Process -Name 'outlook' -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $SessionId }) {
            Write-Log "La cuenta $Address aun no figura en el perfil. Si Outlook no muestra el asistente, vuelve a abrirlo y pega el correo." 'WARN'
        } else {
            Write-Log "La cuenta $Address no se creo automaticamente. Se vuelve a abrir Outlook para el asistente." 'WARN'
            Start-OutlookClean -Executable $Executable -OutlookProfile $OutlookProfile
        }
    }
}

try {
    $target = Get-TargetUserProfile
    if ($TargetUser) {
        $requested = Get-TargetUserProfile -TargetUser $TargetUser
        if ($requested.Sid -ne $target.Sid) {
            throw 'El usuario indicado no coincide con el de la sesion interactiva.'
        }
    }
    if (-not $target.SameAsCurrent) {
        throw "Este PowerShell pertenece a otra cuenta. El usuario afectado es $($target.UserName)."
    }
} catch {
    Write-Log "$($_.Exception.Message) Ejecuta el reset en el PowerShell normal del usuario afectado, sin elevar." 'ERR'
    exit 1
}

$action = if ($SkipProfileReset) { 'Limpiar Outlook y conservar sus perfiles' }
    elseif ($NoRecreate) { 'Resetear Outlook y dejar la creacion del perfil al asistente' }
    else { "Resetear Outlook y recrear el perfil '$ProfileName'" }
if (-not $PSCmdlet.ShouldProcess($target.UserName, $action)) { return }
$ConfirmPreference = 'None'

$officeBase = 'HKCU:\Software\Microsoft\Office'
$selection = $null
$profileCreated = $false
$oneAuthResult = 'NO (pendiente)'
try {
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss_fff'
    $backupDir = Join-Path $env:TEMP "OutlookReset_$stamp"
    New-Item -Path $backupDir -ItemType Directory -ErrorAction Stop | Out-Null
    $logFile = Join-Path $backupDir 'reset.log'
    Write-Log '==== RESET COMPLETO DE OUTLOOK CLASICO ===='

    Write-Log '1. Cierre de Outlook y deteccion de la cuenta'
    Stop-OutlookProcesses -SessionId $target.SessionId
    $officeRoots = @(Get-OutlookRoots -OfficeBase $officeBase)
    $version = if ($officeRoots.Count) { Split-Path (Split-Path $officeRoots[0] -Parent) -Leaf } else { '16.0' }
    $upn = ''
    try {
        $value = ([string](& whoami.exe /upn 2>$null)).Trim()
        if ($LASTEXITCODE -eq 0 -and $value -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $upn = $value }
    } catch { Write-Log "No se pudo consultar el UPN de Windows: $($_.Exception.Message)" 'WARN' }
    $selection = Get-OutlookAccountSelection -Roots $officeRoots -OfficeBase $officeBase -Version $version -Email $Email -WindowsUpn $upn
    if ($selection.Email) { Write-Log "Cuenta capturada: $($selection.Email) ($($selection.Source))" }
    else { Write-Log 'No se detecto una cuenta. El asistente pedira el correo.' 'WARN' }

    Write-Log '2. Limpieza de complementos, Resiliency, panel de navegacion y caches'
    Disable-OutlookAddins
    Clear-OutlookResiliency -Roots $officeRoots
    Reset-NavigationPane -Roots $officeRoots
    Clear-OutlookCaches

    Write-Log '3. Respaldo del registro y borrado de perfiles'
    Backup-And-RemoveProfiles -Roots $officeRoots -Directory $backupDir

    Write-Log '4. Limpieza de Autodiscover, credenciales y OneAuth'
    Clear-AutodiscoverCache -Roots $officeRoots
    Clear-OutlookCredentials
    try {
        $oneAuth = Join-Path $target.LocalAppData 'Microsoft\OneAuth'
        $hadOneAuth = Test-Path -LiteralPath $oneAuth -ErrorAction Stop
        Remove-OneAuthCache -Target $target -LogMessage {
            param($message, $level)
            Write-Log $message $level
        }
        if (Test-Path -LiteralPath $oneAuth -ErrorAction Stop) {
            $oneAuthResult = 'NO (sigue presente)'
        } elseif ($hadOneAuth) {
            $oneAuthResult = 'SI'
        } else {
            $oneAuthResult = 'NO (ya estaba ausente)'
        }
    } catch {
        $oneAuthResult = 'NO (sin verificar)'
        Write-Log "OneAuth: $($_.Exception.Message)" 'WARN'
    }

    Write-Log '5. Inicio de Outlook'
    $olExe = Get-OutlookExecutable
    if ($NoRecreate -or $SkipProfileReset) {
        Start-OutlookClean -Executable $olExe
    } else {
        Initialize-OutlookProfile -Root "$officeBase\$version\Outlook" -Version $version -OutlookProfile $ProfileName -Address $selection.Email -WindowsUpn $upn -Executable $olExe -Timeout $WaitSeconds -SessionId $target.SessionId
    }
} catch {
    Write-Log "Reset interrumpido: $($_.Exception.Message)" 'ERR'
} finally {
    $usedAddress = if ($selection -and $selection.Email) { $selection.Email } else { 'sin cuenta detectada' }
    $created = if ($profileCreated) { 'SI' } else { 'NO' }
    Write-Log '==== RESUMEN ===='
    Write-Log "Cuenta usada: $usedAddress"
    Write-Log "Perfil creado: $created"
    Write-Log "OneAuth eliminado: $oneAuthResult"
    if ($logFile) {
        Write-Log "Respaldo y log: $backupDir"
        Write-Log 'Para restaurar el registro, cierra Outlook e importa los archivos .reg del respaldo.'
    } else {
        Write-Log 'Respaldo y log: carpeta no disponible.'
    }
    Write-Log "Avisos: $warningCount. Errores: $errorCount."
}
if ($errorCount) { exit 1 }
