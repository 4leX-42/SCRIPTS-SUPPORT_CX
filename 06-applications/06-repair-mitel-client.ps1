<#
.SYNOPSIS
    [ES] Repara el cliente Mitel Connect / MiCollab: cache, registro, Outlook, credenciales y DNS.
    [EN] Repairs the Mitel Connect / MiCollab client: cache, registry, Outlook, credentials and DNS.

.DESCRIPTION
    [ES]
    Para el caso tipico de "el Mitel no arranca", "se queda conectando", "pide credenciales
    en bucle" o "no conecta al servidor". Diagnostica primero y solo actua sobre lo que
    existe, en dos mitades que no cubre la misma cuenta:

      Cliente : procesos y servicios Mitel, cache y perfil (%APPDATA% y %LOCALAPPDATA%,
                incluida la herencia de ShoreTel), %PROGRAMDATA%, HKCU\Software\Mitel,
                complemento de Outlook (se retira por defecto: no hace falta para
                telefonear) y lista de resiliencia de Outlook (DisabledItems /
                CrashingAddinList), y credenciales guardadas.
      Red     : servidores DNS del adaptador fisico, sufijo DNS de busqueda, archivo hosts,
                reglas de firewall del ejecutable del cliente y caches de resolucion
                (DNS, ARP, NetBIOS).

    Descubre el servidor Mitel sin que haya que decirlo: lo saca de las credenciales
    guardadas (el cliente las guarda como Mitel/<servidor>/<usuario>), de la configuracion
    y el registro del cliente, de los registros SRV de voz del dominio y de nombres
    habituales contra el sufijo DNS del equipo. Descarta webs publicas y telemetria para no
    perseguir hosts que no son el PBX. Con el candidato elegido comprueba resolucion DNS y
    puertos 443, 5060, 5061, 5222 y 31453, y prueba cada servidor DNS del adaptador por
    separado para senalar cual es el que no resuelve.

    Limites deliberados: no reinicia el equipo, no resetea Winsock ni la pila TCP/IP, no
    toca otros servicios ni otras aplicaciones, y excluye adaptadores virtuales
    (VMware, Hyper-V, Npcap, loopback). Antes de modificar algo copia a la carpeta de log
    cada clave de registro (.reg), el archivo hosts y la configuracion DNS previa, esta con
    el comando exacto de reversion en dns_backup.txt.

    Con -FixDns solo devuelve a DHCP los servidores DNS FIJOS que no resuelven el servidor
    Mitel; si resuelven, no los toca.

    [EN]
    For the usual "Mitel won't start", "stuck on connecting", "credential prompt loop" or
    "cannot connect to server" cases. Diagnoses first and only acts on what exists, split in
    two halves that require different accounts:

      Client  : Mitel processes and services, cache and profile (%APPDATA%, %LOCALAPPDATA%,
                including ShoreTel leftovers), %PROGRAMDATA%, HKCU\Software\Mitel, the
                Outlook add-in and Outlook resiliency lists, and stored credentials.
      Network : DNS servers on physical adapters, DNS search suffix, hosts file, firewall
                rules for the client executable and name resolution caches.

    Discovers the Mitel server on its own from stored credentials, client configuration and
    registry, domain voice SRV records and common host names against the machine DNS
    suffixes, then checks DNS resolution and ports 443, 5060, 5061, 5222 and 31453, testing
    each configured DNS server separately.

    Never reboots, never resets Winsock or the TCP/IP stack, never touches unrelated
    services. Registry keys, the hosts file and the previous DNS configuration are backed up
    before any change, with the exact revert command in dns_backup.txt.

.PARAMETER DryRun
    Simula la ejecucion completa sin cambiar nada. Recomendado en la primera pasada.

.PARAMETER Force
    Omite la confirmacion interactiva. Se ignora con -DryRun.

.PARAMETER AllUsers
    Limpia el perfil de todos los usuarios del equipo, montando su NTUSER.DAT cuando no
    tienen sesion abierta. Requiere administrador.

.PARAMETER KeepOutlookAddin
    Conserva el complemento Mitel de Outlook y lo reactiva si Outlook lo dejo desactivado.
    Por defecto el complemento se ELIMINA: no es necesario para telefonear y es una causa
    habitual de arranques lentos y cuelgues de Outlook. La clave se exporta a .reg en la
    carpeta de log, asi que se puede restaurar con un doble clic.

.PARAMETER DisableOutlookAddin
    En vez de eliminarlo, lo deja instalado pero desactivado (LoadBehavior=0). Util cuando
    el complemento lo despliega una GPO y volveria a aparecer al siguiente ciclo.

.PARAMETER KeepCredentials
    No borra las credenciales guardadas de Mitel.

.PARAMETER ServerHost
    Servidor Mitel contra el que verificar DNS y puertos. Si se omite, se descubre solo.

.PARAMETER FixDns
    Corrige la configuracion DNS: devuelve a DHCP los DNS fijos que no resuelven y aplica el
    sufijo de busqueda. Requiere administrador.

.PARAMETER DnsServers
    Servidores DNS a fijar en los adaptadores fisicos activos, en orden. Implica -FixDns.

.PARAMETER DnsSuffix
    Sufijo DNS a anadir a la lista de busqueda, necesario si el cliente usa el nombre corto
    del servidor. Implica -FixDns.

.PARAMETER FixHosts
    Comenta las entradas Mitel del archivo hosts cuya IP no responde. Requiere administrador.

.PARAMETER FixFirewall
    Crea reglas de permiso de entrada y salida para el ejecutable del cliente si no existen.
    Requiere administrador.

.PARAMETER Reinstall
    Ruta al instalador del cliente. Tras la limpieza lo ejecuta en silencio con
    /s /v"/qn REBOOT=ReallySuppress". Requiere administrador.

.PARAMETER LogPath
    Carpeta de log y copias de seguridad. Por defecto una carpeta con marca de tiempo en %TEMP%.

.EXAMPLE
    .\06-repair-mitel-client.ps1 -DryRun
    Simulacion completa: diagnostico y lo que se haria, sin cambiar nada.

.EXAMPLE
    .\06-repair-mitel-client.ps1
    Pasada de usuario, con la sesion del usuario afectado y sin elevar: cache, HKCU,
    Outlook y credenciales.

.EXAMPLE
    .\06-repair-mitel-client.ps1 -AllUsers -FixDns -FixHosts -FixFirewall -Force
    Pasada de maquina en consola de administrador. Es la que resuelve el "no conecta al
    servidor", porque ahi vive el DNS.

.EXAMPLE
    .\06-repair-mitel-client.ps1 -DnsServers 10.10.0.10,10.10.0.11 -DnsSuffix midominio.local -Force
    Fija los DNS del dominio y el sufijo de busqueda cuando el equipo de red los facilita.

.EXAMPLE
    .\06-repair-mitel-client.ps1 -KeepOutlookAddin
    Limpieza conservando el complemento de Outlook (lo reactiva si estaba desactivado).

.NOTES
    Contexto: mixto
    PowerShell 5.1 y 7.
    Dos pasadas: primero sin admin en la sesion del usuario afectado (perfil, HKCU, Outlook,
    credenciales), luego en consola de administrador (ProgramData, servicios, DNS, hosts,
    firewall). El script detecta con que cuenta se ejecuta, omite con aviso lo que no puede
    hacer y al final imprime el comando de la pasada que falta.
#>


[CmdletBinding()]
param(
    [switch]$DryRun,
    [switch]$Force,
    [switch]$AllUsers,
    [switch]$KeepOutlookAddin,
    [switch]$DisableOutlookAddin,
    [switch]$KeepCredentials,
    [string]$ServerHost,
    [switch]$FixDns,
    [string[]]$DnsServers,
    [string]$DnsSuffix,
    [switch]$FixHosts,
    [switch]$FixFirewall,
    [string]$Reinstall,
    [string]$LogPath
)

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'
$script:DryRun         = [bool]$DryRun
$script:Stats          = @{ Removed = 0; Skipped = 0; Warnings = 0; Errors = 0 }
$script:Findings       = New-Object System.Collections.ArrayList
$script:StoppedSvcs    = New-Object System.Collections.ArrayList
$script:TestName       = $null
$script:ServerCands    = @()

try { $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss') } catch { $stamp = 'run' }
if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $base = $env:TEMP
    if ([string]::IsNullOrWhiteSpace($base)) { $base = $env:LOCALAPPDATA }
    if ([string]::IsNullOrWhiteSpace($base)) { $base = 'C:\Windows\Temp' }
    $script:BackupDir = Join-Path $base ("MitelFix_" + $stamp)
} else {
    $script:BackupDir = $LogPath
}
try {
    if (-not (Test-Path -LiteralPath $script:BackupDir)) {
        New-Item -ItemType Directory -Path $script:BackupDir -Force -ErrorAction Stop | Out-Null
    }
} catch { $script:BackupDir = 'C:\Windows\Temp' }
$script:LogFile = Join-Path $script:BackupDir 'Repair-MitelClient.log'

$script:MitelProcNames = @(
    'MitelConnect','ConnectAgent','Mitel.Connect','MiCollab','MiVoice',
    'ShoreTel','ShoreTelCommunicator','ShoreTelAgent','MitelSoftphone','MiCollabClient'
)
$script:UserRelPaths = @(
    'AppData\Roaming\Mitel','AppData\Local\Mitel',
    'AppData\Roaming\ShoreTel','AppData\Local\ShoreTel',
    'AppData\Roaming\MiCollab','AppData\Local\MiCollab',
    'AppData\Local\Temp\Mitel','AppData\Local\Temp\ShoreTel'
)
$script:MachinePaths = @(
    (Join-Path $env:ProgramData 'Mitel'),
    (Join-Path $env:ProgramData 'ShoreTel'),
    (Join-Path $env:ProgramData 'MiCollab')
)
$script:UserRegSuffixes = @('Software\Mitel','Software\ShoreTel','Software\MiCollab')
$script:AddinRegRoots = @(
    'HKCU\Software\Microsoft\Office\Outlook\Addins',
    'HKLM\SOFTWARE\Microsoft\Office\Outlook\Addins',
    'HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins'
)
$script:MitelAddinPatterns = @('*Mitel*','*MiCollab*','*MiVoice*','*ShoreTel*')
$script:VoiceRegex   = 'mitel|shoretel|micollab|mivoice|director|pbx|voip|sip|telef|phone|ucb|mbg'
$script:CommonNames  = @('hq','mitel','micollab','connect','mbg','ucb','mivoice','shoretel','director','pbx')
$script:SrvRecords   = @('_sip._tcp','_sip._udp','_sipinternaltls._tcp','_xmpp-client._tcp')
$script:VirtualNic   = 'VMware|VirtualBox|Hyper-V|Loopback|Npcap|TAP-|Bluetooth|WSL|vEthernet'
$script:MitelPorts = @(
    @{ Port = 443;   Desc = 'HTTPS / MiCollab' },
    @{ Port = 5060;  Desc = 'SIP' },
    @{ Port = 5061;  Desc = 'SIP TLS' },
    @{ Port = 5222;  Desc = 'XMPP presencia' },
    @{ Port = 31453; Desc = 'Mitel Connect servicios' }
)

# ---------------------------------------------------------------- utilidades

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','OK','WARN','ERROR','STEP','DRYRUN','HEAD')][string]$Level = 'INFO'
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
    Write-Log ('-' * 70) 'HEAD'
    Write-Log $Title 'STEP'
    Write-Log ('-' * 70) 'HEAD'
}

function Add-Finding { param([string]$Text) try { [void]$script:Findings.Add($Text) } catch {} }

function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Test-PathSafe {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    try { return (Test-Path -LiteralPath $Path) } catch { return $false }
}

function Get-FolderSizeMB {
    param([string]$Path)
    if (-not (Test-PathSafe $Path)) { return 0 }
    try {
        $b = (Get-ChildItem -LiteralPath $Path -Recurse -Force -File -ErrorAction SilentlyContinue |
              Measure-Object -Property Length -Sum).Sum
        if (-not $b) { return 0 }
        return [math]::Round($b / 1MB, 1)
    } catch { return 0 }
}

function Remove-ItemSafe {
    param([string]$Path, [string]$Label)
    if ([string]::IsNullOrWhiteSpace($Label)) { $Label = $Path }
    if ([string]::IsNullOrWhiteSpace($Path))  { return }
    if (-not (Test-PathSafe $Path)) { $script:Stats.Skipped++; return }
    $mb = Get-FolderSizeMB $Path
    if ($script:DryRun) { Write-Log "[SIMULACION] Se eliminaria: $Label ($mb MB)" 'DRYRUN'; return }
    try {
        Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
        if (Test-PathSafe $Path) { Write-Log "Parcial (archivos en uso): $Label" 'WARN' }
        else { Write-Log "Eliminado: $Label ($mb MB)" 'OK'; $script:Stats.Removed++ }
    } catch { Write-Log "No se pudo eliminar '$Label': $($_.Exception.Message)" 'WARN' }
}

function Stop-ProcessSafe {
    param([string[]]$Names)
    foreach ($n in $Names) {
        $procs = @()
        try { $procs = @(Get-Process -Name $n -ErrorAction SilentlyContinue) } catch {}
        foreach ($p in $procs) {
            if ($script:DryRun) { Write-Log "[SIMULACION] Se cerraria: $n (PID $($p.Id))" 'DRYRUN'; continue }
            try {
                Stop-Process -Id $p.Id -Force -ErrorAction Stop
                Write-Log "Proceso cerrado: $n (PID $($p.Id))" 'OK'
            } catch { Write-Log "No se pudo cerrar $n : $($_.Exception.Message)" 'WARN' }
        }
    }
}

function ConvertTo-ProviderPath {
    param([string]$KeyPath)
    $p = $KeyPath
    $p = $p -replace '^HKCU\\', 'HKCU:\'
    $p = $p -replace '^HKLM\\', 'HKLM:\'
    $p = $p -replace '^HKU\\',  'Registry::HKEY_USERS\'
    return $p
}

function Backup-RegistryKey {
    param([string]$KeyPath)
    if (-not (Test-PathSafe (ConvertTo-ProviderPath $KeyPath))) { return $false }
    $file = Join-Path $script:BackupDir ("reg_" + ($KeyPath -replace '[\\:*?"<>|]', '_') + ".reg")
    try {
        $out = & reg.exe export "$KeyPath" "$file" /y 2>&1
        if ($LASTEXITCODE -eq 0) { return $true }
        Write-Log "No se pudo exportar $KeyPath ($out)" 'WARN'
        return $false
    } catch { Write-Log "Error exportando $KeyPath : $($_.Exception.Message)" 'WARN'; return $false }
}

function Remove-RegistryKeySafe {
    param([string]$KeyPath, [string]$Label)
    if ([string]::IsNullOrWhiteSpace($Label)) { $Label = $KeyPath }
    $provider = ConvertTo-ProviderPath $KeyPath
    if (-not (Test-PathSafe $provider)) { $script:Stats.Skipped++; return }
    Backup-RegistryKey -KeyPath $KeyPath | Out-Null
    if ($script:DryRun) { Write-Log "[SIMULACION] Se eliminaria clave: $Label" 'DRYRUN'; return }
    try {
        Remove-Item -LiteralPath $provider -Recurse -Force -ErrorAction Stop
        Write-Log "Clave eliminada: $Label" 'OK'
        $script:Stats.Removed++
    } catch { Write-Log "Error al eliminar '$Label': $($_.Exception.Message)" 'WARN' }
}

function Invoke-Native {
    param([string]$File, [string[]]$Arguments)
    try { return (& $File @Arguments 2>&1 | Out-String) }
    catch { Write-Log "No se pudo ejecutar '$File': $($_.Exception.Message)" 'WARN'; return '' }
}

function Invoke-NativeStep {
    param([string]$File, [string[]]$Arguments, [string]$Label)
    if ([string]::IsNullOrWhiteSpace($Label)) { $Label = "$File $($Arguments -join ' ')" }
    if ($script:DryRun) { Write-Log "[SIMULACION] Se ejecutaria: $Label" 'DRYRUN'; return }
    $cmd = $null
    try { $cmd = Get-Command $File -ErrorAction Stop } catch {}
    if (-not $cmd) { Write-Log "Herramienta no disponible: $File" 'WARN'; return }
    $null = Invoke-Native -File $File -Arguments $Arguments
    if ($LASTEXITCODE -eq 0 -or $null -eq $LASTEXITCODE) { Write-Log "OK: $Label" 'OK' }
    else { Write-Log "Fallo (codigo $LASTEXITCODE): $Label" 'WARN' }
}

# --------------------------------------------------------------------- perfiles

function Get-UserProfileList {
    $result = New-Object System.Collections.ArrayList
    if (-not $AllUsers) {
        [void]$result.Add([pscustomobject]@{ Name = $env:USERNAME; Path = $env:USERPROFILE; Sid = $null; Current = $true })
        return $result
    }
    $plKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
    $currentSid = $null
    try { $currentSid = ([Security.Principal.WindowsIdentity]::GetCurrent()).User.Value } catch {}
    $subs = @()
    try { $subs = @(Get-ChildItem -LiteralPath $plKey -ErrorAction SilentlyContinue) } catch {}
    foreach ($s in $subs) {
        $sid = $s.PSChildName
        if ($sid -notmatch '^S-1-5-21-') { continue }
        $pp = $null
        try { $pp = (Get-ItemProperty -LiteralPath $s.PSPath -ErrorAction SilentlyContinue).ProfileImagePath } catch {}
        if (-not (Test-PathSafe $pp)) { continue }
        [void]$result.Add([pscustomobject]@{
            Name = (Split-Path $pp -Leaf); Path = $pp; Sid = $sid; Current = ($sid -eq $currentSid)
        })
    }
    if ($result.Count -eq 0) {
        [void]$result.Add([pscustomobject]@{ Name = $env:USERNAME; Path = $env:USERPROFILE; Sid = $null; Current = $true })
    }
    return $result
}

function Clear-UserRegistryHive {
    param([pscustomobject]$UserProfile)

    if ($UserProfile.Current -or -not $UserProfile.Sid) {
        foreach ($suf in $script:UserRegSuffixes) {
            Remove-RegistryKeySafe -KeyPath ("HKCU\" + $suf) -Label "HKCU\$suf [$($UserProfile.Name)]"
        }
        return
    }
    if (Test-PathSafe "Registry::HKEY_USERS\$($UserProfile.Sid)") {
        foreach ($suf in $script:UserRegSuffixes) {
            Remove-RegistryKeySafe -KeyPath ("HKU\$($UserProfile.Sid)\" + $suf) -Label "$($UserProfile.Name)\$suf"
        }
        return
    }
    $dat = Join-Path $UserProfile.Path 'NTUSER.DAT'
    if (-not (Test-PathSafe $dat)) { return }
    if (-not (Test-IsAdmin)) { Write-Log "Sin admin para montar el registro de $($UserProfile.Name)." 'WARN'; return }
    if ($script:DryRun) { Write-Log "[SIMULACION] Se montaria NTUSER.DAT de $($UserProfile.Name)" 'DRYRUN'; return }

    $mount = 'MitelFix_' + ($UserProfile.Name -replace '[^A-Za-z0-9]', '_')
    $null = Invoke-Native -File 'reg.exe' -Arguments @('load', "HKU\$mount", $dat)
    if ($LASTEXITCODE -ne 0) { Write-Log "Registro de $($UserProfile.Name) en uso: omitido." 'WARN'; return }
    try {
        foreach ($suf in $script:UserRegSuffixes) {
            Remove-RegistryKeySafe -KeyPath ("HKU\$mount\" + $suf) -Label "$($UserProfile.Name)\$suf"
        }
    } finally {
        try { [gc]::Collect(); [gc]::WaitForPendingFinalizers() } catch {}
        $null = Invoke-Native -File 'reg.exe' -Arguments @('unload', "HKU\$mount")
    }
}

# -------------------------------------------------------------------- red / DNS

function Get-ActiveAdapterInfo {
    $list = New-Object System.Collections.ArrayList
    if (Get-Command Get-NetIPConfiguration -ErrorAction SilentlyContinue) {
        $cfgs = @()
        try { $cfgs = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPv4Address }) } catch {}
        foreach ($c in $cfgs) {
            $dns = @()
            try {
                $d = Get-DnsClientServerAddress -InterfaceIndex $c.InterfaceIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue
                if ($d) { $dns = @($d.ServerAddresses) }
            } catch {}
            $static = $false
            $desc   = ''
            try {
                $na = Get-NetAdapter -InterfaceIndex $c.InterfaceIndex -ErrorAction SilentlyContinue
                if ($na) {
                    $desc = [string]$na.InterfaceDescription
                    $rk = "HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters\Interfaces\$($na.InterfaceGuid)"
                    if (Test-PathSafe $rk) {
                        $ns = (Get-ItemProperty -LiteralPath $rk -ErrorAction SilentlyContinue).NameServer
                        if (-not [string]::IsNullOrWhiteSpace($ns)) { $static = $true }
                    }
                }
            } catch {}
            $connSuffix = ''
            try { $connSuffix = (Get-DnsClient -InterfaceIndex $c.InterfaceIndex -ErrorAction SilentlyContinue).ConnectionSpecificSuffix } catch {}
            $gw = $null
            try { $gw = ($c.IPv4DefaultGateway | Select-Object -First 1).NextHop } catch {}
            $ip = $null
            try { $ip = ($c.IPv4Address | Select-Object -First 1).IPAddress } catch {}
            [void]$list.Add([pscustomobject]@{
                Index = $c.InterfaceIndex; Name = $c.InterfaceAlias; Desc = $desc
                IPv4 = $ip; Gateway = $gw; DnsServers = $dns; StaticDns = $static; ConnSuffix = $connSuffix
            })
        }
        return $list
    }
    $adapters = @()
    try { $adapters = @(Get-CimInstance Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPEnabled }) } catch {}
    foreach ($a in $adapters) {
        [void]$list.Add([pscustomobject]@{
            Index = $a.InterfaceIndex; Name = $a.Description; Desc = $a.Description
            IPv4 = ($a.IPAddress | Where-Object { $_ -notmatch ':' } | Select-Object -First 1)
            Gateway = ($a.DefaultIPGateway | Select-Object -First 1)
            DnsServers = @($a.DNSServerSearchOrder); StaticDns = (-not $a.DHCPEnabled)
            ConnSuffix = [string]$a.DNSDomain
        })
    }
    return $list
}

function Get-RelevantAdapters {
    param([array]$Adapters)
    return @($Adapters | Where-Object {
        $_.Gateway -and $_.Name -notmatch $script:VirtualNic -and $_.Desc -notmatch $script:VirtualNic
    })
}

function Test-DnsResolution {
    param([string]$Name, [string]$Server)
    $res = [pscustomobject]@{ Ok = $false; Ips = @() }
    if ([string]::IsNullOrWhiteSpace($Name)) { return $res }
    if (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue) {
        try {
            $p = @{ Name = $Name; Type = 'A'; DnsOnly = $true; ErrorAction = 'SilentlyContinue' }
            if (-not [string]::IsNullOrWhiteSpace($Server)) { $p['Server'] = $Server }
            $ips = @(Resolve-DnsName @p | Where-Object { $_.IPAddress } | Select-Object -ExpandProperty IPAddress -Unique)
            if ($ips.Count -gt 0) { $res.Ok = $true; $res.Ips = $ips; return $res }
        } catch {}
    }
    if ([string]::IsNullOrWhiteSpace($Server)) {
        try {
            $ips = @([System.Net.Dns]::GetHostAddresses($Name) | ForEach-Object { $_.IPAddressToString })
            if ($ips.Count -gt 0) { $res.Ok = $true; $res.Ips = $ips }
        } catch {}
    }
    return $res
}

function Get-DnsSuffixList {
    if ($script:SuffixCache) { return $script:SuffixCache }
    $suffixes = New-Object System.Collections.ArrayList
    $add = {
        param($s)
        if ([string]::IsNullOrWhiteSpace($s)) { return }
        $v = $s.Trim().TrimStart('.')
        if ($v -and -not $suffixes.Contains($v)) { [void]$suffixes.Add($v) }
    }
    try {
        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
        if ($cs -and $cs.PartOfDomain) { & $add $cs.Domain }
    } catch {}
    & $add $env:USERDNSDOMAIN
    try {
        $tcp = Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters' -ErrorAction SilentlyContinue
        if ($tcp) {
            & $add $tcp.'NV Domain'
            & $add $tcp.Domain
            if ($tcp.SearchList) { foreach ($s in ($tcp.SearchList -split ',')) { & $add $s } }
        }
    } catch {}
    foreach ($ad in $script:Adapters) { & $add $ad.ConnSuffix }
    $script:SuffixCache = $suffixes
    return $suffixes
}

function Test-LooksLikeMitelHost {
    param([string]$HostName)
    if ([string]::IsNullOrWhiteSpace($HostName)) { return $false }
    $h = $HostName.Trim().TrimEnd('.').ToLower()
    $blacklist = 'newrelic|instagram|facebook|google|gstatic|akamai|cloudfront|azureedge|' +
                 'microsoft\.com|windows\.com|msftconnecttest|office\.com|office365|live\.com|' +
                 'digicert|verisign|globalsign|sectigo|entrust|godaddy|schemas|w3\.org|localhost|' +
                 'example\.|apple\.com|mozilla|adobe|cloudflare|doubleclick|youtube|twitter|' +
                 'linkedin|amazonaws|sentry\.io|crashlytics|bing\.com'
    if ($h -match $blacklist) { return $false }
    if ($h -notmatch '^[a-z0-9][a-z0-9._-]*[a-z0-9]$') { return $false }
    # webs publicas del fabricante y portales, no servidores de telefonia
    if ($h -match '^(www|support|docs|kb|help|community|status|blog|api|cdn|download|login)\.') { return $false }
    if ($h -match '(^|\.)(mitel|shoretel|micollab)\.(com|net|org|co\.uk|es)$') { return $false }
    if ($h -match $script:VoiceRegex) { return $true }
    foreach ($suf in (Get-DnsSuffixList)) {
        if ($h -like ("*." + $suf.ToLower()) -or $h -eq $suf.ToLower()) { return $true }
    }
    foreach ($ip in (Test-DnsResolution -Name $h).Ips) {
        if ($ip -match '^(10\.|192\.168\.|172\.(1[6-9]|2[0-9]|3[01])\.)') { return $true }
    }
    return $false
}

function Get-MitelCredentialHosts {
    # El cliente guarda credenciales como LegacyGeneric:target=Mitel/<servidor>/<usuario>
    $found = New-Object System.Collections.ArrayList
    foreach ($line in ((Invoke-Native -File 'cmdkey.exe' -Arguments @('/list')) -split "`r?`n")) {
        if ($line -notmatch 'Mitel|ShoreTel|MiCollab') { continue }
        foreach ($m in [regex]::Matches($line, '[A-Za-z0-9][A-Za-z0-9-]*(\.[A-Za-z0-9][A-Za-z0-9-]*)+')) {
            $c = $m.Value.Trim('.', '/', '\', ' ')
            if ($c -match '^(LegacyGeneric|Domain|WindowsLive)') { continue }
            if ($c -notmatch '\.') { continue }
            if (-not $found.Contains($c)) { [void]$found.Add($c) }
        }
    }
    return $found
}

function Get-MitelConfigHosts {
    $found = New-Object System.Collections.ArrayList
    $regRoots = @('HKCU:\Software\Mitel','HKCU:\Software\ShoreTel','HKLM:\SOFTWARE\Mitel','HKLM:\SOFTWARE\WOW6432Node\Mitel')
    foreach ($root in $regRoots) {
        if (-not (Test-PathSafe $root)) { continue }
        $keys = @()
        try {
            $keys = @(Get-Item -LiteralPath $root -ErrorAction SilentlyContinue) +
                    @(Get-ChildItem -LiteralPath $root -Recurse -ErrorAction SilentlyContinue)
        } catch {}
        foreach ($k in $keys) {
            $props = $null
            try { $props = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue } catch {}
            if (-not $props) { continue }
            foreach ($p in $props.PSObject.Properties) {
                if ($p.Name -notmatch 'server|host|hq|url|address|sip|domain') { continue }
                $val = [string]$p.Value
                if ([string]::IsNullOrWhiteSpace($val)) { continue }
                $h = $val
                if ($val -match '^[a-z]+://([^/:\s]+)') { $h = $Matches[1] }
                if ($h -match '^[A-Za-z0-9][A-Za-z0-9._-]{2,}$' -and -not $found.Contains($h)) { [void]$found.Add($h) }
            }
        }
    }
    $cfgRoots = @((Join-Path $env:APPDATA 'Mitel'), (Join-Path $env:LOCALAPPDATA 'Mitel'), (Join-Path $env:APPDATA 'ShoreTel'))
    foreach ($cr in $cfgRoots) {
        if (-not (Test-PathSafe $cr)) { continue }
        $files = @()
        try {
            $files = @(Get-ChildItem -LiteralPath $cr -Recurse -File -Include *.xml,*.config,*.json,*.ini -ErrorAction SilentlyContinue |
                       Select-Object -First 40)
        } catch {}
        foreach ($f in $files) {
            $txt = ''
            try { $txt = Get-Content -LiteralPath $f.FullName -Raw -ErrorAction SilentlyContinue } catch {}
            if (-not $txt) { continue }
            foreach ($m in [regex]::Matches($txt, '(?i)https?://([A-Za-z0-9][A-Za-z0-9._-]{2,})')) {
                $h = $m.Groups[1].Value
                if (-not $found.Contains($h)) { [void]$found.Add($h) }
            }
        }
    }
    return $found
}

function Find-MitelServer {
    param([string[]]$Explicit)
    $cands = New-Object System.Collections.ArrayList
    $seen  = New-Object System.Collections.ArrayList

    $addCand = {
        param($HostName, $Source, $Trusted)
        if ([string]::IsNullOrWhiteSpace($HostName)) { return }
        $h = $HostName.Trim().TrimEnd('.')
        if ($seen.Contains($h.ToLower())) { return }
        if (-not $Trusted -and -not (Test-LooksLikeMitelHost $h)) { return }
        [void]$seen.Add($h.ToLower())
        [void]$cands.Add([pscustomobject]@{
            Host = $h; Source = $Source; Dns = $false; Ips = @(); OpenPorts = @()
        })
    }

    foreach ($e in @($Explicit)) { & $addCand $e '-ServerHost' $true }
    foreach ($c in (Get-MitelCredentialHosts)) { & $addCand $c 'credencial guardada' $false }
    foreach ($c in (Get-MitelConfigHosts))     { & $addCand $c 'configuracion del cliente' $false }

    $suffixes = Get-DnsSuffixList
    if ($suffixes.Count -gt 0) { Write-Log "Sufijos DNS: $($suffixes -join ', ')" 'INFO' }
    if (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue) {
        foreach ($suf in $suffixes) {
            foreach ($srv in $script:SrvRecords) {
                try {
                    $r = Resolve-DnsName -Name "$srv.$suf" -Type SRV -ErrorAction SilentlyContinue
                    foreach ($rec in @($r | Where-Object { $_.NameTarget })) { & $addCand $rec.NameTarget "SRV $srv.$suf" $true }
                } catch {}
            }
            foreach ($cn in $script:CommonNames) {
                $fqdn = "$cn.$suf"
                if ((Test-DnsResolution -Name $fqdn).Ok) { & $addCand $fqdn 'nombre habitual' $true }
            }
        }
    }

    foreach ($c in $cands) {
        $t = Test-DnsResolution -Name $c.Host
        $c.Dns = $t.Ok
        $c.Ips = $t.Ips
        if (-not $t.Ok) { continue }
        $open = New-Object System.Collections.ArrayList
        foreach ($p in $script:MitelPorts) {
            try {
                $cl  = New-Object System.Net.Sockets.TcpClient
                $iar = $cl.BeginConnect($c.Host, $p.Port, $null, $null)
                if ($iar.AsyncWaitHandle.WaitOne(1200, $false) -and $cl.Connected) { [void]$open.Add($p.Port) }
                try { $cl.Close() } catch {}
            } catch {}
        }
        $c.OpenPorts = @($open)
    }

    return @($cands | Sort-Object -Property `
        @{ Expression = { switch -Regex ($_.Source) { '-ServerHost' { 3 } 'credencial|SRV' { 2 } default { 1 } } }; Descending = $true }, `
        @{ Expression = { $_.OpenPorts.Count }; Descending = $true }, `
        @{ Expression = { [int]$_.Dns };        Descending = $true })
}

function Test-MitelConnectivity {
    param([string]$HostName)
    if ([string]::IsNullOrWhiteSpace($HostName)) { return }
    Write-Log "Servidor: $HostName" 'STEP'
    $t = Test-DnsResolution -Name $HostName
    if (-not $t.Ok) {
        Write-Log "  DNS NO RESUELVE" 'ERROR'
        Add-Finding "'$HostName' no resuelve por DNS. Revisa DNS del adaptador, sufijo de busqueda y VPN."
        return
    }
    Write-Log "  DNS OK -> $($t.Ips -join ', ')" 'OK'
    foreach ($p in $script:MitelPorts) {
        $ok = $false
        try {
            $cl  = New-Object System.Net.Sockets.TcpClient
            $iar = $cl.BeginConnect($HostName, $p.Port, $null, $null)
            $ok = $iar.AsyncWaitHandle.WaitOne(2000, $false) -and $cl.Connected
            try { $cl.Close() } catch {}
        } catch {}
        if ($ok) { Write-Log ("  puerto {0,-6} abierto - {1}" -f $p.Port, $p.Desc) 'OK' }
        else     { Write-Log ("  puerto {0,-6} cerrado - {1}" -f $p.Port, $p.Desc) 'INFO' }
    }
}

function Backup-DnsConfig {
    param([array]$Adapters)
    $file  = Join-Path $script:BackupDir 'dns_backup.txt'
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add("Configuracion DNS previa - $env:COMPUTERNAME")
    foreach ($a in $Adapters) {
        [void]$lines.Add("")
        [void]$lines.Add("$($a.Name) (idx $($a.Index)) IP=$($a.IPv4) GW=$($a.Gateway)")
        [void]$lines.Add("  DNS: $($a.DnsServers -join ', ')  origen: " + $(if ($a.StaticDns) { 'FIJO' } else { 'DHCP' }))
        if ($a.StaticDns -and $a.DnsServers.Count -gt 0) {
            [void]$lines.Add("  revertir: Set-DnsClientServerAddress -InterfaceIndex $($a.Index) -ServerAddresses $($a.DnsServers -join ',')")
        } else {
            [void]$lines.Add("  revertir: Set-DnsClientServerAddress -InterfaceIndex $($a.Index) -ResetServerAddresses")
        }
    }
    try {
        Set-Content -LiteralPath $file -Value $lines -Encoding UTF8 -ErrorAction Stop
        Write-Log "DNS previo guardado en: $file" 'OK'
    } catch { Write-Log "No se pudo guardar dns_backup.txt: $($_.Exception.Message)" 'WARN' }
}

function Repair-DnsConfiguration {
    param([array]$Adapters, [string]$TestName)
    if (-not $script:IsAdmin) { Write-Log 'Sin admin: no se cambia el DNS.' 'WARN'; return }
    $targets = Get-RelevantAdapters -Adapters $Adapters
    if ($targets.Count -eq 0) { Write-Log 'No hay adaptadores fisicos activos que ajustar.' 'WARN'; return }
    Backup-DnsConfig -Adapters $targets

    if ($DnsServers -and $DnsServers.Count -gt 0) {
        foreach ($a in $targets) {
            if ($script:DryRun) { Write-Log "[SIMULACION] DNS $($DnsServers -join ', ') en '$($a.Name)'" 'DRYRUN'; continue }
            try {
                Set-DnsClientServerAddress -InterfaceIndex $a.Index -ServerAddresses $DnsServers -ErrorAction Stop
                Write-Log "DNS fijados en '$($a.Name)': $($DnsServers -join ', ')" 'OK'
                $script:Stats.Removed++
            } catch { Write-Log "No se pudieron fijar DNS en '$($a.Name)': $($_.Exception.Message)" 'WARN' }
        }
    } else {
        foreach ($a in $targets) {
            if (-not $a.StaticDns) { Write-Log "'$($a.Name)': DNS por DHCP. No se toca." 'INFO'; continue }
            $probe = $TestName
            if ([string]::IsNullOrWhiteSpace($probe)) { $probe = 'www.microsoft.com' }
            $works = $false
            foreach ($ds in $a.DnsServers) {
                if ((Test-DnsResolution -Name $probe -Server $ds).Ok) { $works = $true; break }
            }
            if ($works) { Write-Log "'$($a.Name)': DNS fijos resuelven '$probe'. No se tocan." 'OK'; continue }
            Write-Log "'$($a.Name)': DNS fijos $($a.DnsServers -join ', ') no resuelven '$probe'. Se devuelve a DHCP." 'WARN'
            Add-Finding "El adaptador '$($a.Name)' tenia DNS fijos que no resuelven el servidor Mitel ($($a.DnsServers -join ', ')). Devuelto a DHCP; revertir con dns_backup.txt."
            if ($script:DryRun) { Write-Log "[SIMULACION] Set-DnsClientServerAddress -InterfaceIndex $($a.Index) -ResetServerAddresses" 'DRYRUN'; continue }
            try {
                Set-DnsClientServerAddress -InterfaceIndex $a.Index -ResetServerAddresses -ErrorAction Stop
                Write-Log "'$($a.Name)': DNS devueltos a DHCP." 'OK'
                $script:Stats.Removed++
            } catch { Write-Log "No se pudo devolver a DHCP '$($a.Name)': $($_.Exception.Message)" 'WARN' }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($DnsSuffix)) {
        $current = @()
        try {
            $sl = (Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters' -ErrorAction SilentlyContinue).SearchList
            if ($sl) { $current = @($sl -split ',' | Where-Object { $_.Trim() }) }
        } catch {}
        if ($current -contains $DnsSuffix) { Write-Log "Sufijo '$DnsSuffix' ya presente." 'OK'; return }
        $newList = @($DnsSuffix) + $current
        if ($script:DryRun) { Write-Log "[SIMULACION] Sufijos DNS: $($newList -join ', ')" 'DRYRUN'; return }
        $done = $false
        if (Get-Command Set-DnsClientGlobalSetting -ErrorAction SilentlyContinue) {
            try { Set-DnsClientGlobalSetting -SuffixSearchList $newList -ErrorAction Stop; $done = $true } catch {}
        }
        if (-not $done) {
            try {
                Set-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters' `
                                 -Name 'SearchList' -Value ($newList -join ',') -ErrorAction Stop
                $done = $true
            } catch { Write-Log "No se pudo escribir SearchList: $($_.Exception.Message)" 'WARN' }
        }
        if ($done) { Write-Log "Sufijos DNS: $($newList -join ', ')" 'OK'; $script:Stats.Removed++ }
    }
}

function Repair-HostsFile {
    param([string]$Path)
    if (-not (Test-PathSafe $Path)) { return }
    $content = @()
    try { $content = @(Get-Content -LiteralPath $Path -ErrorAction Stop) } catch { Write-Log "hosts ilegible: $($_.Exception.Message)" 'WARN'; return }
    $idx = @()
    for ($i = 0; $i -lt $content.Count; $i++) {
        if ($content[$i] -match '^\s*#') { continue }
        if ($content[$i] -match 'mitel|shoretel|micollab') { $idx += $i }
    }
    if ($idx.Count -eq 0) { Write-Log 'hosts: sin entradas Mitel activas.' 'OK'; return }
    if (-not $script:IsAdmin) { Write-Log 'hosts: hay entradas Mitel pero falta admin.' 'WARN'; return }
    try {
        Copy-Item -LiteralPath $Path -Destination (Join-Path $script:BackupDir 'hosts.original') -Force -ErrorAction Stop
    } catch { Write-Log "No se pudo copiar hosts: $($_.Exception.Message)" 'WARN' }

    $changed = 0
    foreach ($i in $idx) {
        $line = $content[$i]
        $ip = ($line -split '\s+' | Where-Object { $_ } | Select-Object -First 1)
        $alive = $false
        if ($ip -match '^\d{1,3}(\.\d{1,3}){3}$') {
            try { $alive = Test-Connection -ComputerName $ip -Count 1 -Quiet -ErrorAction SilentlyContinue } catch {}
            if (-not $alive) {
                try {
                    $cl  = New-Object System.Net.Sockets.TcpClient
                    $iar = $cl.BeginConnect($ip, 443, $null, $null)
                    $alive = $iar.AsyncWaitHandle.WaitOne(1500, $false) -and $cl.Connected
                    try { $cl.Close() } catch {}
                } catch {}
            }
        }
        if ($alive) { Write-Log "hosts: '$($line.Trim())' responde. Se conserva." 'INFO'; continue }
        if ($script:DryRun) { Write-Log "[SIMULACION] Se comentaria: $($line.Trim())" 'DRYRUN'; continue }
        $content[$i] = "# [Repair-MitelClient] " + $line
        $changed++
        Write-Log "hosts: comentada (IP sin respuesta): $($line.Trim())" 'OK'
    }
    if ($changed -gt 0 -and -not $script:DryRun) {
        try {
            Set-Content -LiteralPath $Path -Value $content -Encoding ASCII -ErrorAction Stop
            Write-Log "hosts actualizado ($changed lineas)." 'OK'
            $script:Stats.Removed++
        } catch { Write-Log "No se pudo escribir hosts: $($_.Exception.Message)" 'ERROR' }
    }
}

function Test-ProxyConfig {
    try {
        $ie = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
        if ($ie -and $ie.ProxyEnable -eq 1) {
            Write-Log "Proxy activo: $($ie.ProxyServer) | excepciones: $($ie.ProxyOverride)" 'WARN'
            Add-Finding "Proxy activo ($($ie.ProxyServer)). El servidor Mitel interno debe figurar en las excepciones."
        }
    } catch {}
}

function Repair-FirewallRules {
    param([string]$ExePath)
    if (-not (Test-PathSafe $ExePath)) { return }
    if (-not (Get-Command Get-NetFirewallRule -ErrorAction SilentlyContinue)) { return }
    $blocking = @(); $allowing = @()
    try {
        $apps = @(Get-NetFirewallApplicationFilter -ErrorAction SilentlyContinue | Where-Object { $_.Program -and $_.Program -ieq $ExePath })
        foreach ($ap in $apps) {
            $rules = @()
            try { $rules = @($ap | Get-NetFirewallRule -ErrorAction SilentlyContinue) } catch {}
            foreach ($r in $rules) {
                if ("$($r.Enabled)" -ne 'True') { continue }
                if ("$($r.Action)" -eq 'Block') { $blocking += $r } else { $allowing += $r }
            }
        }
    } catch {}
    foreach ($b in $blocking) {
        Write-Log "Firewall: regla de BLOQUEO '$($b.DisplayName)' ($($b.Direction))" 'ERROR'
        Add-Finding "Firewall bloquea el cliente Mitel con la regla '$($b.DisplayName)'. Revisala (puede venir por GPO)."
    }
    if ($allowing.Count -gt 0) { Write-Log "Firewall: $($allowing.Count) reglas de permiso para el cliente." 'OK'; return }
    Write-Log 'Firewall: sin reglas de permiso para el cliente.' 'WARN'
    if (-not $FixFirewall) { return }
    if (-not $script:IsAdmin) { Write-Log 'Firewall: -FixFirewall requiere admin.' 'WARN'; return }
    foreach ($dir in @('Inbound','Outbound')) {
        $name = "Mitel Connect Client ($dir) - Repair-MitelClient"
        $exists = $null
        try { $exists = Get-NetFirewallRule -DisplayName $name -ErrorAction SilentlyContinue } catch {}
        if ($exists) { continue }
        if ($script:DryRun) { Write-Log "[SIMULACION] Se crearia regla '$name'" 'DRYRUN'; continue }
        try {
            New-NetFirewallRule -DisplayName $name -Direction $dir -Action Allow -Program $ExePath `
                                -Profile Any -Enabled True -ErrorAction Stop | Out-Null
            Write-Log "Firewall: regla creada '$name'." 'OK'
            $script:Stats.Removed++
        } catch { Write-Log "Firewall: no se pudo crear '$name': $($_.Exception.Message)" 'WARN' }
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

Open-Ui 'Reparar Mitel Connect' @('cliente', 'red y dns', 'confirmar', 'cerrar', 'limpiar', 'outlook', 'credenciales', 'red', 'verificar')
try {
Enter-UiStep 'cliente'
try { Clear-Host } catch {}
Write-Section 'REPARACION DEL CLIENTE MITEL CONNECT / MICOLLAB'
Write-Log "Log y backups: $script:BackupDir" 'INFO'
try {
    Start-Transcript -Path (Join-Path $script:BackupDir 'transcript.txt') -Force -ErrorAction Stop | Out-Null
    $script:Transcript = $true
} catch { $script:Transcript = $false }
if ($script:DryRun) { Write-Log 'MODO SIMULACION (-DryRun): no se cambia nada.' 'DRYRUN' }

$script:IsAdmin = Test-IsAdmin
$isAdmin = $script:IsAdmin
$whoami  = $env:USERNAME

if ($AllUsers -and -not $isAdmin) { Write-Log '-AllUsers requiere admin. Solo perfil actual.' 'WARN'; $AllUsers = $false }
if (($DnsServers -and $DnsServers.Count -gt 0) -or -not [string]::IsNullOrWhiteSpace($DnsSuffix)) {
    if (-not $FixDns) { $FixDns = $true; Write-Log '-FixDns activado automaticamente.' 'INFO' }
}
if ($FixDns -and -not $isAdmin)      { Write-Log '-FixDns requiere admin. Solo diagnostico DNS.' 'WARN'; $FixDns = $false }
if ($Reinstall -and -not $isAdmin)   { Write-Log '-Reinstall requiere admin. Omitido.' 'WARN'; $Reinstall = '' }
if ($isAdmin -and -not $AllUsers) {
    Write-Log "Admin como '$whoami': se limpia SOLO ese perfil. Usa -AllUsers si el afectado es otro." 'WARN'
} elseif (-not $isAdmin) {
    Write-Log "Usuario '$whoami' sin elevacion: correcto para su perfil; los pasos de maquina se omiten." 'OK'
}

# ---------------------------------------------------------------- FASE 0 cliente
Enter-UiStep 'cliente'
Write-Section 'FASE 0 - Diagnostico del cliente'

try {
    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
    if ($os) { Write-Log "Sistema: $($os.Caption) build $($os.BuildNumber)" 'INFO' }
} catch {}
Write-Log "PowerShell: $($PSVersionTable.PSVersion)" 'INFO'

$installed = @()
foreach ($ur in @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                  'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall',
                  'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall')) {
    if (-not (Test-PathSafe $ur)) { continue }
    try {
        $installed += Get-ChildItem -LiteralPath $ur -ErrorAction SilentlyContinue |
            ForEach-Object { Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction SilentlyContinue } |
            Where-Object { $_.DisplayName -match 'Mitel|MiCollab|MiVoice|ShoreTel' }
    } catch {}
}
if ($installed.Count -gt 0) {
    foreach ($i in ($installed | Sort-Object DisplayName -Unique)) { Write-Log "Instalado: $($i.DisplayName) $($i.DisplayVersion)" 'OK' }
} else {
    Write-Log 'Sin producto Mitel/ShoreTel en el registro de desinstalacion.' 'WARN'
    Add-Finding 'No se detecta Mitel instalado. Valora -Reinstall <ruta al MitelConnect.exe>.'
}

$exeCandidates = New-Object System.Collections.ArrayList
$pfRoots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
foreach ($root in $pfRoots) {
    foreach ($rel in @('Mitel\Connect Client\ConnectAgent.exe','Mitel\Connect Client\MitelConnect.exe',
                       'Mitel\MiCollab\MiCollab.exe','ShoreTel\ShoreTel Communicator\ShoreTel.exe')) {
        try { [void]$exeCandidates.Add((Join-Path $root $rel)) } catch {}
    }
}
$clientExe = @($exeCandidates | Where-Object { Test-PathSafe $_ } | Select-Object -First 1)
if ($clientExe -is [array]) { $clientExe = $clientExe[0] }
if ($clientExe) { Write-Log "Ejecutable: $clientExe" 'OK' } else { Write-Log 'Ejecutable del cliente no encontrado.' 'WARN' }

$mitelSvcs = @()
try {
    $mitelSvcs = @(Get-Service -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match 'Mitel|ShoreTel|MiCollab' -or $_.DisplayName -match 'Mitel|ShoreTel|MiCollab' })
} catch {}
foreach ($s in $mitelSvcs) { Write-Log "Servicio: $($s.Name) estado=$($s.Status)" 'INFO' }

$profiles = Get-UserProfileList
Write-Log "Perfiles: $((($profiles | Select-Object -ExpandProperty Name) -join ', '))" 'INFO'
$totalMB = 0
foreach ($pf in $profiles) {
    foreach ($rel in $script:UserRelPaths) {
        $full = Join-Path $pf.Path $rel
        if (Test-PathSafe $full) {
            $mb = Get-FolderSizeMB $full
            $totalMB += $mb
            Write-Log ("  cache: {0} ({1} MB)" -f $full, $mb) 'INFO'
        }
    }
}
Write-Log ("Cache total: {0} MB" -f [math]::Round($totalMB,1)) 'INFO'

$addinsFound = New-Object System.Collections.ArrayList
foreach ($ar in $script:AddinRegRoots) {
    $prov = ConvertTo-ProviderPath $ar
    if (-not (Test-PathSafe $prov)) { continue }
    $items = @()
    try { $items = @(Get-ChildItem -LiteralPath $prov -ErrorAction SilentlyContinue) } catch {}
    foreach ($it in $items) {
        $props = $null
        try { $props = Get-ItemProperty -LiteralPath $it.PSPath -ErrorAction SilentlyContinue } catch {}
        $fname = ''
        if ($props) { $fname = [string]$props.FriendlyName }
        $isMitel = $false
        foreach ($pat in $script:MitelAddinPatterns) {
            if ($it.PSChildName -like $pat -or $fname -like $pat) { $isMitel = $true; break }
        }
        if (-not $isMitel) { continue }
        $lb = 'n/d'
        if ($props -and $null -ne $props.LoadBehavior) { $lb = $props.LoadBehavior }
        Write-Log "Complemento Outlook: $($it.PSChildName) | $fname | LoadBehavior=$lb" 'INFO'
        [void]$addinsFound.Add([pscustomobject]@{ KeyPath = ($ar + '\' + $it.PSChildName); Name = $it.PSChildName; Load = $lb })
        if ($lb -eq 2 -or $lb -eq 0) { Add-Finding "Complemento Outlook '$($it.PSChildName)' desactivado (LoadBehavior=$lb)." }
    }
}

$credLines = @()
try {
    $credLines = @((Invoke-Native -File 'cmdkey.exe' -Arguments @('/list')) -split "`r?`n" |
                   Where-Object { $_ -match 'Destino|Target' } | Where-Object { $_ -match 'Mitel|ShoreTel|MiCollab' })
} catch {}
foreach ($cl in $credLines) { Write-Log "Credencial: $($cl.Trim())" 'INFO' }

$hostsFile = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
if (Test-PathSafe $hostsFile) {
    try {
        $badHosts = @(Get-Content -LiteralPath $hostsFile -ErrorAction SilentlyContinue |
                      Where-Object { $_ -notmatch '^\s*#' -and $_ -match 'mitel|shoretel|micollab' })
        foreach ($bh in $badHosts) { Write-Log "hosts: $($bh.Trim())" 'WARN' }
        if ($badHosts.Count -gt 0) { Add-Finding "El hosts tiene entradas Mitel. Revisalas o usa -FixHosts." }
    } catch {}
}

# ------------------------------------------------------------------- FASE 0b red
Enter-UiStep 'red y dns'
Write-Section 'FASE 0b - Diagnostico de red y DNS'

$script:Adapters = @(Get-ActiveAdapterInfo)
$relevant = Get-RelevantAdapters -Adapters $script:Adapters
if ($relevant.Count -eq 0) {
    Write-Log 'Ningun adaptador fisico con puerta de enlace. Sin red util.' 'ERROR'
    Add-Finding 'El equipo no tiene un adaptador fisico con gateway: primero hay que arreglar la conectividad.'
}
foreach ($a in $relevant) {
    $origen = 'DHCP'
    if ($a.StaticDns) { $origen = 'FIJO' }
    Write-Log ("{0} (idx {1}) IP={2} GW={3}" -f $a.Name, $a.Index, $a.IPv4, $a.Gateway) 'INFO'
    Write-Log ("  DNS [{0}]: {1}" -f $origen, ($a.DnsServers -join ', ')) 'INFO'
    if ($a.ConnSuffix) { Write-Log "  sufijo: $($a.ConnSuffix)" 'INFO' }
    if ($a.DnsServers.Count -eq 0) {
        Write-Log "  sin servidores DNS" 'ERROR'
        Add-Finding "El adaptador '$($a.Name)' no tiene servidores DNS. Usa -FixDns o -DnsServers."
    }
}
try {
    $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
    if ($cs) {
        if ($cs.PartOfDomain) { Write-Log "Dominio: $($cs.Domain)" 'OK' } else { Write-Log 'Equipo en grupo de trabajo.' 'INFO' }
    }
} catch {}
try {
    $vpn = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object {
        $_.Status -eq 'Up' -and ($_.InterfaceDescription -match 'VPN|Fortinet|AnyConnect|GlobalProtect|Zscaler|WireGuard|Pulse|SonicWall|OpenVPN' -or $_.Name -match 'VPN')
    })
    if ($vpn.Count -gt 0) { Write-Log "VPN activa: $((($vpn | Select-Object -ExpandProperty Name) -join ', '))" 'OK' }
    else { Write-Log 'Sin VPN activa.' 'INFO' }
} catch {}
Test-ProxyConfig

Write-Log 'Buscando servidor Mitel (credenciales, configuracion, SRV, nombres habituales)...' 'STEP'
$script:ServerCands = @(Find-MitelServer -Explicit @($ServerHost))
if ($script:ServerCands.Count -eq 0) {
    Write-Log 'Sin candidatos a servidor Mitel.' 'WARN'
    Add-Finding 'No se descubrio el servidor Mitel. Indicalo con -ServerHost <nombre_o_ip>.'
} else {
    foreach ($c in $script:ServerCands) {
        if ($c.OpenPorts.Count -gt 0) { Write-Log ("ALCANZABLE {0} [{1}] IP={2} puertos: {3}" -f $c.Host, $c.Source, ($c.Ips -join ','), ($c.OpenPorts -join ',')) 'OK' }
        elseif ($c.Dns)               { Write-Log ("resuelve pero no responde: {0} [{1}] IP={2}" -f $c.Host, $c.Source, ($c.Ips -join ',')) 'WARN' }
        else                          { Write-Log ("no resuelve: {0} [{1}]" -f $c.Host, $c.Source) 'ERROR' }
    }
    $best = $script:ServerCands | Select-Object -First 1
    $script:TestName = $best.Host
    if ($best.OpenPorts.Count -eq 0) {
        if ($best.Dns) { Add-Finding "'$($best.Host)' resuelve a $($best.Ips -join ',') pero no acepta conexiones: firewall, VPN o servicio caido." }
        else           { Add-Finding "Ningun candidato resuelve por DNS: el problema es de DNS, no del cliente. Usa -FixDns (y -DnsSuffix <dominio> si el cliente usa nombre corto)." }
    }
}
foreach ($a in $relevant) {
    foreach ($ds in $a.DnsServers) {
        $probe = $script:TestName
        if ([string]::IsNullOrWhiteSpace($probe)) { $probe = 'www.microsoft.com' }
        if ((Test-DnsResolution -Name $probe -Server $ds).Ok) { Write-Log "DNS $ds resuelve '$probe'." 'OK' }
        else {
            Write-Log "DNS $ds NO resuelve '$probe'." 'ERROR'
            Add-Finding "El servidor DNS $ds no resuelve '$probe'. Es la causa del 'no conecta': usa -FixDns."
        }
    }
}
if ($script:TestName) { Test-MitelConnectivity -HostName $script:TestName }

# ------------------------------------------------------------------ confirmacion
if (-not $script:DryRun -and -not $Force) {
    Enter-UiStep 'confirmar'
    Write-Section 'CONFIRMACION'
    Write-Log 'Se cerrara el cliente Mitel y se borrara su cache, registro de usuario y credenciales.' 'WARN'
    Write-Log 'Habra que volver a iniciar sesion en el cliente. No se reinicia el equipo ni se toca la pila de red.' 'WARN'
    if ($addinsFound.Count -gt 0 -and -not $KeepOutlookAddin) {
        if ($DisableOutlookAddin) { Write-Log "El complemento Mitel de Outlook quedara desactivado ($($addinsFound.Count) entradas)." 'WARN' }
        else { Write-Log "Se retirara el complemento Mitel de Outlook ($($addinsFound.Count) entradas, restaurable desde el .reg)." 'WARN' }
    }
    if ($FixDns) { Write-Log "Ademas se ajustara el DNS de: $((($relevant | Select-Object -ExpandProperty Name) -join ', ')) (copia en dns_backup.txt)." 'WARN' }
    $resp = ''
    try { $resp = Read-Host 'Escribe SI para continuar' } catch { $resp = '' }
    if ($resp -notmatch '^(s|si|y|yes)$') {
        Write-Log 'Cancelado. Nada modificado.' 'INFO'
        try { if ($script:Transcript) { Stop-Transcript | Out-Null } } catch {}
        return
    }
}

# ------------------------------------------------------------------ FASE 1 cerrar
Enter-UiStep 'cerrar'
Write-Section 'FASE 1 - Cerrar cliente y servicios'
Stop-ProcessSafe -Names $script:MitelProcNames
try {
    $extra = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
        $p = $null
        try { $p = $_.Path } catch {}
        $p -and ($p -match '\\Mitel\\|\\ShoreTel\\')
    })
    foreach ($e in $extra) {
        if ($script:DryRun) { Write-Log "[SIMULACION] Se cerraria: $($e.Name) (PID $($e.Id))" 'DRYRUN'; continue }
        try { Stop-Process -Id $e.Id -Force -ErrorAction Stop; Write-Log "Proceso cerrado: $($e.Name)" 'OK' }
        catch { Write-Log "No se pudo cerrar $($e.Name): $($_.Exception.Message)" 'WARN' }
    }
} catch {}
foreach ($s in $mitelSvcs) {
    if ($s.Status -ne 'Running') { continue }
    if (-not $isAdmin) { Write-Log "Sin admin para detener $($s.Name)." 'WARN'; continue }
    if ($script:DryRun) { Write-Log "[SIMULACION] Se detendria: $($s.Name)" 'DRYRUN'; continue }
    try {
        Stop-Service -Name $s.Name -Force -ErrorAction Stop
        [void]$script:StoppedSvcs.Add($s.Name)
        Write-Log "Servicio detenido: $($s.Name)" 'OK'
    } catch { Write-Log "No se pudo detener $($s.Name): $($_.Exception.Message)" 'WARN' }
}
if (-not $script:DryRun) { Start-Sleep -Seconds 2 }

# ------------------------------------------------------------------- FASE 2 cache
Enter-UiStep 'limpiar'
Write-Section 'FASE 2 - Cache y perfil del cliente'
foreach ($pf in $profiles) {
    foreach ($rel in $script:UserRelPaths) {
        Remove-ItemSafe -Path (Join-Path $pf.Path $rel) -Label "$($pf.Name): $rel"
    }
}

Write-Section 'FASE 3 - ProgramData'
if ($isAdmin) { foreach ($mp in $script:MachinePaths) { Remove-ItemSafe -Path $mp -Label $mp } }
else { Write-Log 'Sin admin: ProgramData omitido.' 'WARN' }

Write-Section 'FASE 4 - Registro de usuario'
foreach ($pf in $profiles) { Clear-UserRegistryHive -UserProfile $pf }

# ----------------------------------------------------------------- FASE 5 Outlook
Enter-UiStep 'outlook'
Write-Section 'FASE 5 - Outlook: complemento y resiliencia'
if ($addinsFound.Count -eq 0) {
    Write-Log 'Sin complemento Mitel en Outlook.' 'INFO'
} elseif ($KeepOutlookAddin) {
    foreach ($ai in $addinsFound) {
        if ($ai.Load -ne 2 -and $ai.Load -ne 0) { Write-Log "Complemento conservado: $($ai.Name)" 'INFO'; continue }
        $prov = ConvertTo-ProviderPath $ai.KeyPath
        if ($script:DryRun) { Write-Log "[SIMULACION] LoadBehavior=3 en $($ai.Name)" 'DRYRUN'; continue }
        try {
            Set-ItemProperty -LiteralPath $prov -Name 'LoadBehavior' -Value 3 -Type DWord -ErrorAction Stop
            Write-Log "Complemento reactivado: $($ai.Name)" 'OK'
        } catch { Write-Log "No se pudo reactivar $($ai.Name): $($_.Exception.Message)" 'WARN' }
    }
} elseif ($DisableOutlookAddin) {
    foreach ($ai in $addinsFound) {
        $prov = ConvertTo-ProviderPath $ai.KeyPath
        if ($script:DryRun) { Write-Log "[SIMULACION] LoadBehavior=0 en $($ai.Name)" 'DRYRUN'; continue }
        Backup-RegistryKey -KeyPath $ai.KeyPath | Out-Null
        try {
            Set-ItemProperty -LiteralPath $prov -Name 'LoadBehavior' -Value 0 -Type DWord -ErrorAction Stop
            Write-Log "Complemento desactivado (LoadBehavior=0): $($ai.Name)" 'OK'
            $script:Stats.Removed++
        } catch { Write-Log "No se pudo desactivar $($ai.Name): $($_.Exception.Message)" 'WARN' }
    }
} else {
    foreach ($ai in $addinsFound) {
        Remove-RegistryKeySafe -KeyPath $ai.KeyPath -Label "Complemento Outlook: $($ai.Name)"
    }
    Write-Log 'Complemento Mitel retirado de Outlook. Restaurable desde el .reg de la carpeta de log.' 'INFO'
}
foreach ($ov in @('16.0','15.0','14.0')) {
    foreach ($rk in @('DisabledItems','CrashingAddinList')) {
        $kp = "HKCU\Software\Microsoft\Office\$ov\Outlook\Resiliency\$rk"
        if (Test-PathSafe (ConvertTo-ProviderPath $kp)) { Remove-RegistryKeySafe -KeyPath $kp -Label "Outlook $ov $rk" }
    }
}

# ------------------------------------------------------------- FASE 6 credenciales
Enter-UiStep 'credenciales'
Write-Section 'FASE 6 - Credenciales'
if ($KeepCredentials) {
    Write-Log 'Credenciales conservadas (-KeepCredentials).' 'INFO'
} else {
    foreach ($cl in $credLines) {
        $target = ($cl -replace '^.*?(Destino|Target)\s*:\s*', '').Trim()
        if ([string]::IsNullOrWhiteSpace($target)) { continue }
        if ($script:DryRun) { Write-Log "[SIMULACION] Se eliminaria credencial: $target" 'DRYRUN'; continue }
        $out = Invoke-Native -File 'cmdkey.exe' -Arguments @("/delete:$target")
        if ($LASTEXITCODE -eq 0) { Write-Log "Credencial eliminada: $target" 'OK'; $script:Stats.Removed++ }
        else { Write-Log "No se pudo eliminar '$target': $($out.Trim())" 'WARN' }
    }
}

# ---------------------------------------------------------------------- FASE 7 red
Enter-UiStep 'red'
Write-Section 'FASE 7 - Red: DNS, hosts, firewall, caches'
if ($FixDns) { Repair-DnsConfiguration -Adapters $script:Adapters -TestName $script:TestName }
else { Write-Log 'DNS sin cambios (usa -FixDns).' 'INFO' }

if ($FixHosts) { Repair-HostsFile -Path $hostsFile } else { Write-Log 'hosts sin cambios (usa -FixHosts).' 'INFO' }

Repair-FirewallRules -ExePath $clientExe

if (Get-Command Clear-DnsClientCache -ErrorAction SilentlyContinue) {
    if ($script:DryRun) { Write-Log '[SIMULACION] Clear-DnsClientCache' 'DRYRUN' }
    else {
        try { Clear-DnsClientCache -ErrorAction Stop; Write-Log 'Cache DNS vaciada.' 'OK' }
        catch { Write-Log "Clear-DnsClientCache: $($_.Exception.Message)" 'WARN' }
    }
}
Invoke-NativeStep -File 'ipconfig.exe' -Arguments @('/flushdns')    -Label 'ipconfig /flushdns'
Invoke-NativeStep -File 'ipconfig.exe' -Arguments @('/registerdns') -Label 'ipconfig /registerdns'
if ($isAdmin) {
    Invoke-NativeStep -File 'arp.exe'     -Arguments @('-d','*') -Label 'arp -d *'
    Invoke-NativeStep -File 'nbtstat.exe' -Arguments @('-R')     -Label 'nbtstat -R'
} else {
    Write-Log 'Sin admin: arp/nbtstat omitidos.' 'WARN'
}

# -------------------------------------------------------------- FASE 8 reinstalar
if (-not [string]::IsNullOrWhiteSpace($Reinstall)) {
    Enter-UiStep 'reinstalar'
    Write-Section 'FASE 8 - Reinstalacion'
    if (-not (Test-PathSafe $Reinstall)) { Write-Log "Instalador no encontrado: $Reinstall" 'ERROR' }
    elseif ($script:DryRun) { Write-Log "[SIMULACION] $Reinstall /s /v`"/qn REBOOT=ReallySuppress`"" 'DRYRUN' }
    else {
        try {
            $proc = Start-Process -FilePath $Reinstall -ArgumentList '/s','/v"/qn REBOOT=ReallySuppress"' -Wait -PassThru -ErrorAction Stop
            if ($proc.ExitCode -eq 0 -or $proc.ExitCode -eq 3010) {
                Write-Log "Instalacion terminada (codigo $($proc.ExitCode))." 'OK'
                if ($proc.ExitCode -eq 3010) { Add-Finding 'El instalador pide reinicio (3010). El script no reinicia: hazlo cuando puedas.' }
            } else { Write-Log "Instalador codigo $($proc.ExitCode)." 'WARN' }
        } catch { Write-Log "Fallo la instalacion: $($_.Exception.Message)" 'ERROR' }
    }
}

# -------------------------------------------------------------- FASE 9 verificar
Enter-UiStep 'verificar'
Write-Section 'FASE 9 - Verificacion'
foreach ($svcName in $script:StoppedSvcs) {
    if ($script:DryRun) { continue }
    try { Start-Service -Name $svcName -ErrorAction Stop; Write-Log "Servicio reiniciado: $svcName" 'OK' }
    catch { Write-Log "No se pudo reiniciar $svcName : $($_.Exception.Message)" 'WARN' }
}
$dnsProblema = $false
if ($script:TestName) {
    Test-MitelConnectivity -HostName $script:TestName
    if (-not (Test-DnsResolution -Name $script:TestName).Ok) {
        $dnsProblema = $true
        Add-Finding "'$($script:TestName)' sigue sin resolver. Pide al equipo de red el DNS y el dominio correctos y aplica: -DnsServers <ip1>,<ip2> -DnsSuffix <dominio>"
    }
} elseif ($script:ServerCands -and @($script:ServerCands | Where-Object { $_.Dns }).Count -eq 0) {
    $dnsProblema = $true
}
if (-not $script:DryRun) {
    $leftovers = New-Object System.Collections.ArrayList
    foreach ($pf in $profiles) {
        foreach ($rel in $script:UserRelPaths) {
            $full = Join-Path $pf.Path $rel
            if (Test-PathSafe $full) { [void]$leftovers.Add($full) }
        }
    }
    if ($leftovers.Count -eq 0) { Write-Log 'Cache eliminada por completo.' 'OK' }
    else {
        foreach ($l in $leftovers) { Write-Log "Queda (en uso): $l" 'WARN' }
        Add-Finding 'Quedan carpetas en uso: cierra la sesion del usuario y repite.'
    }
}

# ------------------------------------------------------------------------ resumen
Enter-UiEnd
Write-Section 'RESUMEN'
Write-Log ("Eliminados/ajustados: {0}" -f $script:Stats.Removed)  'INFO'
Write-Log ("Omitidos            : {0}" -f $script:Stats.Skipped)  'INFO'
Write-Log ("Avisos              : {0}" -f $script:Stats.Warnings) 'INFO'
Write-Log ("Errores             : {0}" -f $script:Stats.Errors)   'INFO'
Write-Log "Log y backups: $script:BackupDir" 'INFO'

if ($script:Findings.Count -gt 0) {
    Write-Log '' 'INFO'
    Write-Log 'PUNTOS DE ATENCION:' 'STEP'
    $i = 1
    foreach ($f in $script:Findings) { Write-Log ("  {0}. {1}" -f $i, $f) 'WARN'; $i++ }
}

Write-Log '' 'INFO'
Write-Log 'SIGUIENTES PASOS:' 'STEP'
$n = 1
if ($script:DryRun) {
    Write-Log ("  {0}. Simulacion: nada cambiado. Repite sin -DryRun." -f $n) 'DRYRUN'; $n++
} else {
    Write-Log ("  {0}. Abre el cliente Mitel e inicia sesion (pedira credenciales)." -f $n) 'INFO'; $n++
    if ($addinsFound.Count -gt 0) { Write-Log ("  {0}. Cierra y abre Outlook por completo." -f $n) 'INFO'; $n++ }
}
if (-not $isAdmin -and ($dnsProblema -or $FixDns -or $FixHosts -or $FixFirewall)) {
    Write-Log ("  {0}. Falta la pasada de MAQUINA (admin):" -f $n) 'WARN'; $n++
    Write-Log '     powershell -NoProfile -ExecutionPolicy Bypass -File ".\06-repair-mitel-client.ps1" -AllUsers -FixDns -FixHosts -FixFirewall -Force' 'WARN'
}
if ($dnsProblema -and -not $FixDns) {
    Write-Log ("  {0}. El diagnostico apunta al DNS. Como administrador:" -f $n) 'WARN'; $n++
    Write-Log '     .\06-repair-mitel-client.ps1 -FixDns -FixHosts -FixFirewall -Force' 'WARN'
    Write-Log '     .\06-repair-mitel-client.ps1 -DnsServers <ip1>,<ip2> -DnsSuffix <dominio> -Force' 'WARN'
}
Write-Log ("  {0}. Revertir DNS: comandos exactos en $script:BackupDir\dns_backup.txt" -f $n) 'INFO'

try { if ($script:Transcript) { Stop-Transcript | Out-Null } } catch {}
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
