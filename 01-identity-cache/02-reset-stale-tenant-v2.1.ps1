<#
.SYNOPSIS
    [ES] Quita la cuenta que sobrevive de un tenant antiguo. Detecta sola el UPN y el tenant. Borra OneAuth del usuario objetivo.
    [EN] Removes the account left over from an old tenant. Auto-detects the UPN and the tenant. Deletes the target user's OneAuth cache.
.DESCRIPTION
    La limpieza elimina por completo OneAuth del usuario objetivo. OneAuth se regenera
    al volver a iniciar sesion.

    Version 2.0 de Reset-CachedWorkAccount.ps1. Misma limpieza, pero ya no hay que
    saberse de memoria ni el UPN ni el dominio inicial del tenant de origen: el
    script los descubre leyendo lo que hay cacheado en el equipo y los contrasta
    contra los endpoints publicos de login de Microsoft.

    Caso de uso: un dominio (p.ej. invabpo.com) se movio de un tenant a otro. Entra
    reescribio el UPN de la cuenta que quedaba en el tenant de origen a
    <objectId>@<dominioInicial>, y el equipo del usuario sigue ofreciendo ese tile
    GUID al iniciar sesion.

    Que aporta la 2.0
      - Inventario de identidades cacheadas con su procedencia (registro de Office,
        OneDrive, TokenBroker/WAM, Administrador de credenciales, dsregcmd).
      - Resolucion en linea de cada dominio candidato: tenantId real y marca del
        tenant (federationBrandName), para distinguir el tenant bueno del obsoleto.
      - Deteccion del patron exacto del incidente: identidades cuyo nombre local es
        un GUID en vez de un alias legible. Son las que generan el tile zombie.
      - Menu de seleccion con flechas, con numero directo o con entrada manual. En
        consolas sin teclado disponible (ISE, salida redirigida) cae a modo numerico.

    Se ejecuta EN EL EQUIPO DEL USUARIO AFECTADO, con su sesion de Windows y SIN
    admin. NO toca el tenant ni usa lib\AndersenLab.psm1 (el equipo destino no tiene
    ni el modulo ni el certificado): solo consulta endpoints publicos de login.

    Para los demas cambios, se exportan las claves de registro a .reg y se mueven
    las carpetas de cache al respaldo.

    Lo que NO hace por defecto:
      - dsregcmd /leave  -> tras -QuitarWorkplaceJoin, y aborta si AzureAdJoined = YES.
      - borrar cookies del navegador -> tras -BorrarCookiesEdge (borra TODAS las de Edge).

.PARAMETER Upn
    UPN correcto del usuario en el tenant destino. Si se omite, se detecta y se
    ofrece elegir entre los candidatos encontrados en el equipo.

.PARAMETER TenantOrigen
    Dominio inicial del tenant del que procede la identidad obsoleta
    (p.ej. contoso.onmicrosoft.com). Si se omite, se detecta y se ofrece elegir.
    Alias -TenantViejo por compatibilidad con la version 1.

.PARAMETER TenantEsperado
    federationBrandName que debe devolver getUserRealm para el UPN. Por defecto 'Andersen'.

.PARAMETER RutaRespaldo
    Carpeta donde dejar el respaldo y el log. Por defecto el Escritorio; si no es
    escribible (tipico cuando esta redirigido a un OneDrive averiado) se cae solo a
    %USERPROFILE%\Desktop, luego %LOCALAPPDATA%\LimpiezaCuenta y por ultimo %TEMP%.

.PARAMETER SoloDetectar
    Inventario y resolucion en linea, sin menu y sin tocar nada. Util para el ticket.

.PARAMETER NoInteractivo
    No muestra menus. Exige que -Upn y -TenantOrigen vengan por parametro.

.PARAMETER DryRun
    Simula: enumera todo lo que tocaria sin cambiar nada.

.EXAMPLE
    # Solo ver que hay cacheado y de que tenant viene cada cosa
    .\Reset-StaleTenantAccount.ps1 -SoloDetectar

.EXAMPLE
    # Deteccion + menu de seleccion + simulacion
    .\Reset-StaleTenantAccount.ps1 -DryRun

.EXAMPLE
    # Todo por parametro, desatendido
    .\Reset-StaleTenantAccount.ps1 -Upn usuario@invabpo.com `
        -TenantOrigen invataxlegal.onmicrosoft.com -NoInteractivo -Force
.PARAMETER TargetUser
    Usuario de Windows para OneAuth (DOMINIO\usuario o usuario). Si se omite,
    detecta la sesion interactiva. Las demas operaciones conservan su propio contexto.

.NOTES
    Contexto: usuario
#>
[CmdletBinding()]
param(
    [string]$Upn,
    [Alias('TenantViejo')]
    [string]$TenantOrigen,
    [string]$TenantEsperado = 'Andersen',
    [string]$RutaRespaldo,
    [switch]$SoloDetectar,
    [switch]$NoInteractivo,
    [switch]$DryRun,
    [switch]$NoCerrarApps,
    [switch]$BorrarCookiesEdge,
    [switch]$QuitarWorkplaceJoin,
    [switch]$IgnorarPerfil,
    [switch]$Force,
    [string]$TargetUser
)

$ErrorActionPreference = 'Continue'

# Windows PowerShell 5.1 negocia TLS 1.0 por defecto; login.microsoftonline.com exige 1.2.
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }

$sello = Get-Date -Format 'yyyyMMdd-HHmm'

# ===========================================================================
#  RAIZ DE RESPALDO
# ===========================================================================
# El Escritorio suele estar redirigido a OneDrive (Known Folder Move). Si OneDrive
# esta en mal estado -que es justo el sintoma que trae aqui al usuario- la carpeta
# no admite escritura. Se prueban varias raices y se usa la primera donde se pueda
# crear un fichero de verdad.
function Test-RaizEscribible([string]$raiz) {
    if ([string]::IsNullOrWhiteSpace($raiz)) { return $false }
    try {
        if (-not (Test-Path $raiz)) { New-Item -ItemType Directory -Path $raiz -Force -ErrorAction Stop | Out-Null }
        $sonda = Join-Path $raiz ".w$([Guid]::NewGuid().ToString('N').Substring(0,8))"
        Set-Content -Path $sonda -Value 'x' -ErrorAction Stop
        Remove-Item $sonda -Force -ErrorAction SilentlyContinue
        return $true
    } catch { return $false }
}

$candidatasRaiz = @()
if ($RutaRespaldo) { $candidatasRaiz += $RutaRespaldo }
$candidatasRaiz += @(
    [Environment]::GetFolderPath('Desktop')
    (Join-Path $env:USERPROFILE 'Desktop')
    (Join-Path $env:LOCALAPPDATA 'LimpiezaCuenta')
    $env:TEMP
)

$raizElegida = $null
foreach ($c in $candidatasRaiz) {
    if (Test-RaizEscribible $c) { $raizElegida = $c; break }
    if ($c) { Write-Host "  raiz no escribible, se descarta: $c" -ForegroundColor DarkYellow }
}

if (-not $raizElegida) {
    Write-Host 'ABORTADO: no hay ninguna carpeta donde escribir el respaldo.' -ForegroundColor Red
    Write-Host 'Relanza indicando una ruta valida, p.ej. -RutaRespaldo C:\Temp' -ForegroundColor Yellow
    return
}
if ($RutaRespaldo -and $raizElegida -ne $RutaRespaldo) {
    Write-Host "AVISO: -RutaRespaldo '$RutaRespaldo' no es escribible. Se usa: $raizElegida" -ForegroundColor Yellow
}

$backup = Join-Path $raizElegida "limpieza-cuenta-$sello"
$log    = Join-Path $backup 'limpieza.log'
$soloLectura = $DryRun -or $SoloDetectar
if (-not $soloLectura) { New-Item -ItemType Directory -Path $backup -Force | Out-Null }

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

function Reg([string]$m, [string]$c = 'Gray') {
    Write-Host $m -ForegroundColor $c
    if (-not $soloLectura) {
        Add-Content -Path $log -Value ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m) -Encoding utf8 -ErrorAction SilentlyContinue
    }
}

# ===========================================================================
#  MENU DE SELECCION
# ===========================================================================
# Tres formas de elegir sobre la misma lista: flechas + Enter, tecla numerica
# directa, o 'M' para escribir el valor a mano. Si la consola no admite ReadKey
# (ISE, entrada redirigida, sesion remota sin tty) se degrada a Read-Host.
function Test-ConsolaInteractiva {
    if ($Host.Name -eq 'Windows PowerShell ISE Host') { return $false }
    try { if ([Console]::IsInputRedirected) { return $false } } catch { return $false }
    try { $null = $Host.UI.RawUI.KeyAvailable; return $true } catch { return $false }
}

function Show-MenuSeleccion {
    param(
        [Parameter(Mandatory)][string]$Titulo,
        [Parameter(Mandatory)][array]$Opciones,   # objetos con .Valor y .Etiqueta
        [string]$TextoManual = 'Escribir el valor a mano',
        [string]$PromptManual = 'Valor'
    )

    Enter-UiStep 'elegir'
    if (-not $Opciones -or $Opciones.Count -eq 0) {
        Write-Host ""
        Write-Host $Titulo -ForegroundColor Cyan
        Write-Host '  no se ha detectado ningun candidato; hay que escribirlo a mano' -ForegroundColor Yellow
        $m = Read-Host $PromptManual
        if ([string]::IsNullOrWhiteSpace($m)) { return $null }
        return $m.Trim()
    }

    if ($Script:Ui.Live) {
        $n = Select-UiRow $Titulo (@($Opciones | ForEach-Object { $_.Etiqueta }) + $TextoManual)
        if ($n -lt 0) { return $null }
        if ($n -lt $Opciones.Count) { return $Opciones[$n].Valor }
        $m = Read-Host $PromptManual
        if ([string]::IsNullOrWhiteSpace($m)) { return $null }
        return $m.Trim()
    }

    # --- Modo degradado: sin teclado disponible, lista numerada y Read-Host -----
    if (-not (Test-ConsolaInteractiva)) {
        Write-Host ""
        Write-Host $Titulo -ForegroundColor Cyan
        for ($i = 0; $i -lt $Opciones.Count; $i++) {
            Write-Host ("  [{0}] {1}" -f ($i + 1), $Opciones[$i].Etiqueta)
        }
        Write-Host ("  [M] {0}" -f $TextoManual)
        $r = Read-Host 'Numero de opcion (o M)'
        if ($r -match '^[Mm]$') {
            $m = Read-Host $PromptManual
            if ([string]::IsNullOrWhiteSpace($m)) { return $null }
            return $m.Trim()
        }
        $n = 0
        if ([int]::TryParse($r, [ref]$n) -and $n -ge 1 -and $n -le $Opciones.Count) {
            return $Opciones[$n - 1].Valor
        }
        return $null
    }

    # --- Modo interactivo: flechas, numero directo, M, Esc ---------------------
    $sel = 0
    $primeraVez = $true
    $filaInicio = $null

    while ($true) {
        if ($primeraVez) {
            Write-Host ""
            Write-Host $Titulo -ForegroundColor Cyan
            Write-Host '  flechas para moverse, Enter para elegir, numero para ir directo, M manual, Esc cancela' -ForegroundColor DarkGray
            try { $filaInicio = $Host.UI.RawUI.CursorPosition } catch { $filaInicio = $null }
            $primeraVez = $false
        } elseif ($filaInicio) {
            try { $Host.UI.RawUI.CursorPosition = $filaInicio } catch { }
        }

        for ($i = 0; $i -lt $Opciones.Count; $i++) {
            $marca  = if ($i -eq $sel) { '>' } else { ' ' }
            $color  = if ($i -eq $sel) { 'Green' } else { 'Gray' }
            $linea  = ("{0} [{1}] {2}" -f $marca, ($i + 1), $Opciones[$i].Etiqueta)
            # Se rellena a lo ancho para borrar restos de la linea anterior al redibujar.
            $ancho = 100
            try { $ancho = [Math]::Max(40, $Host.UI.RawUI.WindowSize.Width - 1) } catch { }
            if ($linea.Length -gt $ancho) { $linea = $linea.Substring(0, $ancho) }
            Write-Host $linea.PadRight($ancho) -ForegroundColor $color
        }
        $marcaM = if ($sel -eq $Opciones.Count) { '>' } else { ' ' }
        $colorM = if ($sel -eq $Opciones.Count) { 'Green' } else { 'Gray' }
        Write-Host ("{0} [M] {1}" -f $marcaM, $TextoManual).PadRight(60) -ForegroundColor $colorM

        $tecla = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
        switch ($tecla.VirtualKeyCode) {
            38 { $sel = if ($sel -le 0) { $Opciones.Count } else { $sel - 1 } }              # flecha arriba
            40 { $sel = if ($sel -ge $Opciones.Count) { 0 } else { $sel + 1 } }              # flecha abajo
            27 { Write-Host ''; return $null }                                              # Esc
            13 {                                                                            # Enter
                Write-Host ''
                if ($sel -eq $Opciones.Count) {
                    $m = Read-Host $PromptManual
                    if ([string]::IsNullOrWhiteSpace($m)) { return $null }
                    return $m.Trim()
                }
                return $Opciones[$sel].Valor
            }
            default {
                $ch = $tecla.Character
                if ($ch -match '^[1-9]$') {
                    $n = [int]::Parse($ch)
                    if ($n -le $Opciones.Count) {
                        Write-Host ''
                        return $Opciones[$n - 1].Valor
                    }
                } elseif ($ch -match '^[Mm]$') {
                    Write-Host ''
                    $m = Read-Host $PromptManual
                    if ([string]::IsNullOrWhiteSpace($m)) { return $null }
                    return $m.Trim()
                }
            }
        }
    }
}

# ===========================================================================
#  DETECCION
# ===========================================================================
$rxUpn  = '(?i)^[^@\s"'']+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$'
$rxGuid = '(?i)^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$'

# Identidades encontradas: cada entrada lleva de donde ha salido, para poder
# explicarle al usuario por que el script propone lo que propone.
$hallazgos = New-Object System.Collections.ArrayList

function Add-Hallazgo([string]$identidad, [string]$origen) {
    if ([string]::IsNullOrWhiteSpace($identidad)) { return }
    $v = $identidad.Trim().Trim('"')
    if ($v -notmatch $rxUpn) { return }
    $null = $hallazgos.Add([pscustomobject]@{
        Identidad = $v
        Local     = $v.Split('@')[0]
        Dominio   = $v.Split('@')[1].ToLower()
        Origen    = $origen
    })
}

function Get-ValorRegistro([string]$clave, [string]$nombre) {
    try {
        $p = Get-ItemProperty -Path ('Registry::' + $clave) -Name $nombre -ErrorAction Stop
        return $p.$nombre
    } catch { return $null }
}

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

if (-not $SoloDetectar) { Open-Ui 'Purgar tenant antiguo' @('revisar', 'elegir', 'confirmar', 'cerrar', 'limpiar', 'dispositivo') }
try {
Enter-UiStep 'revisar'
Reg "=== Limpieza de identidad de tenant obsoleto - $(Get-Date -Format 'yyyy-MM-dd HH:mm') ===" Cyan
Reg "Perfil que se inspecciona: $env:USERPROFILE"
Reg "Respaldo ................: $(if ($soloLectura) { '(no se escribe: modo lectura)' } else { $backup })"
Reg ''
Reg '--- A. Inventario de identidades cacheadas ---' Cyan

# --- A1. Identidades de Office en el registro -------------------------------
$rutaIdentidades = 'HKCU\Software\Microsoft\Office\16.0\Common\Identity\Identities'
if (Test-Path ('Registry::' + $rutaIdentidades)) {
    foreach ($k in (Get-ChildItem ('Registry::' + $rutaIdentidades) -ErrorAction SilentlyContinue)) {
        $hoja = Split-Path $k.Name -Leaf
        # Office guarda el UPN con el '@' sustituido por '_' en el nombre de la clave.
        Add-Hallazgo ($hoja -replace '_(?=[^_]+\.[^_]+$)', '@') 'registro Office\Identity\Identities'
        foreach ($n in 'EmailAddress', 'SignInName', 'FriendlyName') {
            Add-Hallazgo (Get-ValorRegistro $k.Name.Replace('HKEY_CURRENT_USER', 'HKCU') $n) "registro Office\Identities\$hoja"
        }
    }
}
foreach ($n in 'ADUserName', 'SignedOutADUserName') {
    Add-Hallazgo (Get-ValorRegistro 'HKCU\Software\Microsoft\Office\16.0\Common\Identity' $n) "registro Office\Identity ($n)"
}

# --- A2. IdentityCRL --------------------------------------------------------
$crl = 'HKCU\Software\Microsoft\IdentityCRL\UserExtendedProperties'
if (Test-Path ('Registry::' + $crl)) {
    foreach ($k in (Get-ChildItem ('Registry::' + $crl) -ErrorAction SilentlyContinue)) {
        Add-Hallazgo (Split-Path $k.Name -Leaf) 'registro IdentityCRL'
    }
}

# --- A3. OneDrive -----------------------------------------------------------
# Cada Business<n> es una cuenta de trabajo vinculada. Ademas del correo guarda el
# tenantId configurado y la URL de SharePoint, de la que sale el nombre del tenant.
$tenantIdsOneDrive = @{}
$cuentasOneDrive   = 'HKCU\Software\Microsoft\OneDrive\Accounts'
if (Test-Path ('Registry::' + $cuentasOneDrive)) {
    foreach ($k in (Get-ChildItem ('Registry::' + $cuentasOneDrive) -ErrorAction SilentlyContinue)) {
        $hoja  = Split-Path $k.Name -Leaf
        $clave = $k.Name.Replace('HKEY_CURRENT_USER', 'HKCU')
        Add-Hallazgo (Get-ValorRegistro $clave 'UserEmail') "registro OneDrive\$hoja"
        $tid = Get-ValorRegistro $clave 'ConfiguredTenantId'
        $spo = Get-ValorRegistro $clave 'SPOResourceId'
        if ($tid -and $spo -and $spo -match '(?i)https://([a-z0-9-]+?)(-my)?\.sharepoint\.com') {
            $tenantIdsOneDrive[("{0}.onmicrosoft.com" -f $Matches[1].ToLower())] = $tid
        }
    }
}

# --- A4. Administrador de credenciales --------------------------------------
$lineasCmdkey = (cmdkey /list) 2>$null
foreach ($l in $lineasCmdkey) {
    if ($l -match '(?i)([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})') {
        Add-Hallazgo $Matches[1] 'Administrador de credenciales'
    }
}

# --- A5. Cuentas del broker WAM ---------------------------------------------
$wam = "$env:LOCALAPPDATA\Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy\AC\TokenBroker\Accounts"
if (Test-Path $wam) {
    foreach ($f in (Get-ChildItem $wam -File -ErrorAction SilentlyContinue)) {
        try {
            $txt = Get-Content $f.FullName -Raw -Encoding Byte -ErrorAction Stop
            $s = [Text.Encoding]::Unicode.GetString($txt) + [Text.Encoding]::UTF8.GetString($txt)
            foreach ($m in [regex]::Matches($s, '(?i)[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')) {
                Add-Hallazgo $m.Value 'TokenBroker (WAM)'
            }
        } catch { }
    }
}

# --- A6. Estado del dispositivo ---------------------------------------------
$dsreg  = (dsregcmd /status) 2>$null
$estado = @{}
foreach ($k in 'AzureAdJoined', 'EnterpriseJoined', 'DomainJoined', 'WorkplaceJoined', 'TenantId', 'TenantName', 'Executing Account Name', 'UserPrincipalName') {
    $m = $dsreg | Select-String -Pattern ("^\s*{0}\s*:\s*(.+)$" -f [regex]::Escape($k)) | Select-Object -First 1
    if ($m) { $estado[$k] = $m.Matches[0].Groups[1].Value.Trim() }
}
Add-Hallazgo $estado['UserPrincipalName'] 'dsregcmd (cuenta registrada)'
Add-Hallazgo $estado['Executing Account Name'] 'dsregcmd (sesion)'
# whoami /upn devuelve 1 y escribe en stderr si el equipo no esta unido a Entra ni
# a un dominio. Es un caso normal aqui, asi que se traga el error y se restaura el
# codigo de salida para no dejar $LASTEXITCODE contaminado al terminar el script.
$exitPrevio = $global:LASTEXITCODE
try { Add-Hallazgo ((whoami /upn) 2>$null) 'whoami /upn' } catch { }
$global:LASTEXITCODE = $exitPrevio

# --- Consolidado ------------------------------------------------------------
$identidades = $hallazgos | Group-Object Identidad | ForEach-Object {
    [pscustomobject]@{
        Identidad = $_.Group[0].Identidad
        Local     = $_.Group[0].Local
        Dominio   = $_.Group[0].Dominio
        Origenes  = ($_.Group.Origen | Select-Object -Unique)
        EsGuid    = ($_.Group[0].Local -match $rxGuid)
    }
}

if (-not $identidades) {
    Reg '  no se ha encontrado ninguna identidad cacheada en este perfil' Yellow
} else {
    foreach ($i in ($identidades | Sort-Object -Property @{E={-not $_.EsGuid}}, Identidad)) {
        $etq = if ($i.EsGuid) { '  [GUID zombie] ' } else { '  ' }
        $col = if ($i.EsGuid) { 'Red' } else { 'Gray' }
        Reg ("{0}{1}" -f $etq, $i.Identidad) $col
        Reg ("      origen: {0}" -f ($i.Origenes -join '; ')) DarkGray
    }
}

# --- B. Resolucion en linea de cada dominio ---------------------------------
Reg ''
Reg '--- B. A que tenant pertenece cada dominio ---' Cyan

$dominios = @()
if ($identidades) { $dominios += ($identidades.Dominio | Select-Object -Unique) }
$dominios += ($tenantIdsOneDrive.Keys)
$dominios = $dominios | Where-Object { $_ } | Select-Object -Unique

$infoDominios = @{}
foreach ($d in $dominios) {
    $info = [pscustomobject]@{
        Dominio  = $d
        TenantId = $null
        Marca    = $null
        Tipo     = $null
        Vivo     = $false
    }
    try {
        $oid = Invoke-RestMethod "https://login.microsoftonline.com/$d/v2.0/.well-known/openid-configuration" -TimeoutSec 15 -ErrorAction Stop
        # El issuer tiene la forma https://login.microsoftonline.com/<tenantId>/v2.0
        if ($oid.issuer -match '(?i)([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})') { $info.TenantId = $Matches[1] }
        $info.Vivo = $true
    } catch { }
    try {
        $realm = Invoke-RestMethod "https://login.microsoftonline.com/getuserrealm.srf?login=probe@$d&json=1" -TimeoutSec 15 -ErrorAction Stop
        $info.Marca = $realm.FederationBrandName
        $info.Tipo  = $realm.NameSpaceType
    } catch { }
    $infoDominios[$d] = $info

    $col = if (-not $info.Vivo) { 'Green' } elseif ($info.Marca -eq $TenantEsperado) { 'Cyan' } else { 'Yellow' }
    $txt = if (-not $info.Vivo) { 'ya no resuelve (tenant eliminado)' }
           else { "tenantId={0}  marca={1}  tipo={2}" -f ($info.TenantId, $info.Marca, $info.Tipo) }
    Reg ("  {0,-38} {1}" -f $d, $txt) $col
}

if ($SoloDetectar) {
    Reg ''
    Reg '=== Modo -SoloDetectar: no se ha tocado nada. ===' Cyan
    return
}

# ===========================================================================
#  SELECCION DE UPN Y DE TENANT DE ORIGEN
# ===========================================================================

# --- UPN --------------------------------------------------------------------
if (-not $Upn) {
    if ($NoInteractivo) {
        Reg 'ABORTADO: -NoInteractivo exige -Upn explicito.' Red
        return
    }
    # El UPN bueno es una identidad legible (no GUID) cuyo dominio resuelve al
    # tenant esperado. Esas van primero en la lista.
    $opcUpn = @()
    foreach ($i in ($identidades | Where-Object { -not $_.EsGuid })) {
        $inf   = $infoDominios[$i.Dominio]
        $marca = if ($inf -and $inf.Marca) { $inf.Marca } else { 'desconocida' }
        $bueno = ($inf -and $inf.Marca -eq $TenantEsperado)
        $opcUpn += [pscustomobject]@{
            Valor    = $i.Identidad
            Bueno    = $bueno
            Etiqueta = ("{0,-42} marca: {1}{2}" -f $i.Identidad, $marca, $(if ($bueno) { '  <- coincide con el tenant esperado' } else { '' }))
        }
    }
    $opcUpn = $opcUpn | Sort-Object -Property @{E={-not $_.Bueno}}, Valor
    $Upn = Show-MenuSeleccion -Titulo 'UPN correcto del usuario en el tenant destino:' `
                              -Opciones $opcUpn -TextoManual 'Escribir el UPN a mano' -PromptManual 'UPN'
    if (-not $Upn) { Reg 'Cancelado: sin UPN no se puede continuar.' Yellow; return }
}
if ($Upn -notmatch $rxUpn) { Reg "ABORTADO: '$Upn' no tiene forma de UPN." Red; return }

# --- Tenant de origen -------------------------------------------------------
if (-not $TenantOrigen) {
    if ($NoInteractivo) {
        Reg 'ABORTADO: -NoInteractivo exige -TenantOrigen explicito.' Red
        return
    }
    $dominioUpn = $Upn.Split('@')[1].ToLower()
    $tenantUpn  = if ($infoDominios.ContainsKey($dominioUpn)) { $infoDominios[$dominioUpn].TenantId } else { $null }

    # Candidato = dominio distinto del que usa el UPN bueno y que no pertenece al
    # mismo tenantId. Los que vienen de una identidad GUID van los primeros: son
    # el patron exacto del incidente.
    $opcTen = @()
    foreach ($d in $dominios) {
        if ($d -eq $dominioUpn) { continue }
        $inf = $infoDominios[$d]
        if ($inf -and $tenantUpn -and $inf.TenantId -eq $tenantUpn) { continue }
        $conGuid = [bool]($identidades | Where-Object { $_.Dominio -eq $d -and $_.EsGuid })
        $desc = if (-not $inf -or -not $inf.Vivo) { 'ya no resuelve' }
                else { "marca: {0}" -f $(if ($inf.Marca) { $inf.Marca } else { 'desconocida' }) }
        $opcTen += [pscustomobject]@{
            Valor    = $d
            Zombie   = $conGuid
            Etiqueta = ("{0,-38} {1}{2}" -f $d, $desc, $(if ($conGuid) { '  <- tiene identidad GUID cacheada' } else { '' }))
        }
    }
    $opcTen = $opcTen | Sort-Object -Property @{E={-not $_.Zombie}}, Valor
    $TenantOrigen = Show-MenuSeleccion -Titulo 'Tenant de origen a purgar (dominio inicial *.onmicrosoft.com):' `
                                       -Opciones $opcTen -TextoManual 'Escribir el dominio a mano' -PromptManual 'Dominio del tenant de origen'
    if (-not $TenantOrigen) { Reg 'Cancelado: sin tenant de origen no se puede continuar.' Yellow; return }
}

Enter-UiStep 'confirmar'
Reg ''
Reg "UPN destino .......: $Upn" Green
Reg "Tenant a purgar ...: $TenantOrigen" Yellow
Reg "Modo ..............: $(if($DryRun){'SIMULACION (no cambia nada)'}else{'APLICAR'})" $(if ($DryRun) { 'Yellow' } else { 'Green' })
Reg ''

# --- 0. Comprobacion de perfil ----------------------------------------------
# Si la consola se abrio con "Ejecutar como administrador" usando OTRA cuenta,
# HKCU y %LOCALAPPDATA% apuntan al perfil del administrador y el script limpia
# el perfil equivocado: sale todo "no existe" y el problema sigue igual.
$yo = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$duenoSesion = $null
try {
    $expl = Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction Stop | Select-Object -First 1
    if ($expl) {
        $o = Invoke-CimMethod -InputObject $expl -MethodName GetOwner -ErrorAction Stop
        if ($o.User) { $duenoSesion = "$($o.Domain)\$($o.User)" }
    }
} catch { }

Reg '--- 0. Perfil sobre el que se va a actuar ---' Cyan
Reg "  ejecutando como ....: $yo"
Reg "  sesion interactiva ..: $(if ($duenoSesion) { $duenoSesion } else { 'no detectada' })"

if ($duenoSesion -and $yo -ne $duenoSesion) {
    Reg ''
    Reg "  ABORTADO: se esta ejecutando como '$yo' pero la sesion de Windows es de '$duenoSesion'." Red
    Reg "  HKCU y %LOCALAPPDATA% son los de '$yo', no los del usuario afectado." Red
    Reg '  Cierra esta consola y abre PowerShell SIN "Ejecutar como administrador",' Red
    Reg '  con la sesion del usuario afectado. Este script no necesita permisos de admin.' Red
    Reg "  Si aun asi quieres limpiar el perfil '$yo', relanza con -IgnorarPerfil." Yellow
    if (-not $IgnorarPerfil) { return }
    Reg '  -IgnorarPerfil indicado: se continua bajo tu responsabilidad.' Yellow
}
Reg ''

# --- 0b. Confirmacion -------------------------------------------------------
if (-not $DryRun -and -not $Force) {
    $ok = Read-Host 'Se cerraran Office/Teams/OneDrive/navegadores y se limpiaran credenciales cacheadas. Escribe SI para continuar'
    if ($ok -notmatch '^(SI|S|YES|Y)$') { Reg 'Cancelado por el usuario.' Yellow; return }
}

# --- 1. Estado previo -------------------------------------------------------
Enter-UiStep 'cerrar'
Reg '--- 1. Estado previo del dispositivo ---' Cyan
foreach ($k in 'AzureAdJoined', 'EnterpriseJoined', 'DomainJoined', 'WorkplaceJoined', 'TenantId', 'TenantName') {
    if ($estado.ContainsKey($k)) { Reg ("  {0,-18}: {1}" -f $k, $estado[$k]) }
}

# --- 2. Cerrar aplicaciones -------------------------------------------------
Reg ''
Reg '--- 2. Cerrando aplicaciones que retienen el token ---' Cyan
$procs = 'OUTLOOK', 'olk', 'ms-teams', 'Teams', 'OneDrive', 'WINWORD', 'EXCEL', 'POWERPNT',
         'ONENOTE', 'MSACCESS', 'MSPUB', 'lync', 'msedge', 'chrome', 'firefox', 'MSOSYNC', 'ONEDRIVEUPDATER'
if (-not $NoCerrarApps) {
    foreach ($p in $procs) {
        $vivos = Get-Process -Name $p -ErrorAction SilentlyContinue
        if ($vivos) {
            Reg "  cerrando $p ($($vivos.Count) proceso/s)" Yellow
            if (-not $DryRun) { $vivos | Stop-Process -Force -ErrorAction SilentlyContinue }
        }
    }
    if (-not $DryRun) { Start-Sleep -Seconds 3 }
} else { Reg '  omitido (-NoCerrarApps)' }

# --- 3. Identidades de Office en el registro --------------------------------
Enter-UiStep 'limpiar'
Reg ''
Reg '--- 3. Identidades de Office en el registro ---' Cyan
$claves = @(
    'HKCU\Software\Microsoft\Office\16.0\Common\Identity',
    'HKCU\Software\Microsoft\Office\Common\Identity',
    'HKCU\Software\Microsoft\Office\16.0\Common\Roaming\Identities',
    'HKCU\Software\Microsoft\Office\16.0\Common\ServicesManagerCache',
    'HKCU\Software\Microsoft\Office\16.0\Common\Internet\WebServiceCache',
    'HKCU\Software\Microsoft\Office\16.0\Common\Licensing',
    'HKCU\Software\Microsoft\IdentityCRL',
    'HKCU\Software\Microsoft\OneDrive\Accounts\Business1'
)

foreach ($c in $claves) {
    $ps = 'Registry::' + $c
    if (Test-Path $ps) {
        $file = Join-Path $backup (($c -replace '[\\:]', '_') + '.reg')
        Reg "  respaldando y borrando: $c" Yellow
        if (-not $DryRun) {
            & reg.exe export $c $file /y | Out-Null
            Remove-Item -Path $ps -Recurse -Force -ErrorAction SilentlyContinue
        }
    } else { Reg "  no existe: $c" }
}

# --- 4. Administrador de credenciales de Windows ----------------------------
Reg ''
Reg '--- 4. Credenciales cacheadas (cmdkey) ---' Cyan
$patrones = 'MicrosoftOffice', 'msteams', 'OneDrive', 'MicrosoftAccount', 'virtualapp/didlogical',
            'SSO_POP_Device', 'login.microsoftonline', 'login.windows.net', 'office', 'WindowsLive'
$lineas  = (cmdkey /list) 2>$null
$targets = foreach ($l in $lineas) { if ($l -match '^\s*(Target|Destino)\s*:\s*(.+?)\s*$') { $Matches[2] } }
$aBorrar = $targets | Where-Object { $t = $_; $patrones | Where-Object { $t -like "*$_*" } } | Select-Object -Unique
if (-not $aBorrar) { Reg '  nada que borrar' }
else {
    if (-not $DryRun) {
        ($aBorrar | Out-String).Trim() | Set-Content (Join-Path $backup 'credenciales-borradas.txt') -Encoding utf8 -ErrorAction SilentlyContinue
    }
    foreach ($t in $aBorrar) {
        Reg "  borrando credencial: $t" Yellow
        if (-not $DryRun) { & cmdkey.exe /delete:"$t" | Out-Null }
    }
}

# --- 5. Caches de token (WAM / OneAuth / IdentityCache) ---------------------
Reg ''
Reg '--- 5. Caches de token ---' Cyan
try {
    $oneAuthTarget = Get-TargetUserProfile -TargetUser $TargetUser
    Remove-OneAuthCache -Target $oneAuthTarget -DryRun:$DryRun -SkipProcessStop:$NoCerrarApps -LogMessage { param($message, $level); Reg $message $(switch ($level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } default { 'Gray' } }) }
} catch {
    Reg "OneAuth FAIL: $($_.Exception.Message)" Yellow
}

$carpetas = @(
    "$env:LOCALAPPDATA\Microsoft\IdentityCache",
    "$env:LOCALAPPDATA\Microsoft\TokenBroker\Cache",
    "$env:LOCALAPPDATA\Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy\AC\TokenBroker\Accounts",
    "$env:LOCALAPPDATA\Microsoft\Office\16.0\Licensing",
    "$env:LOCALAPPDATA\Microsoft\Office\Licenses",
    "$env:LOCALAPPDATA\Microsoft\OneDrive\settings\Business1",
    "$env:LOCALAPPDATA\Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\PerfCache",
    "$env:LOCALAPPDATA\Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\EBWebView"
)
foreach ($f in $carpetas) {
    if (Test-Path $f) {
        $dest = Join-Path $backup (Split-Path (Split-Path $f -Parent) -Leaf)
        Reg "  moviendo a respaldo: $f" Yellow
        if (-not $DryRun) {
            New-Item -ItemType Directory -Path $dest -Force | Out-Null
            try { Move-Item -Path $f -Destination (Join-Path $dest (Split-Path $f -Leaf)) -Force -ErrorAction Stop }
            catch {
                Copy-Item $f (Join-Path $dest (Split-Path $f -Leaf)) -Recurse -Force -ErrorAction SilentlyContinue
                Remove-Item $f -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    } else { Reg "  no existe: $f" }
}

# --- 6. Navegador -----------------------------------------------------------
Reg ''
Reg '--- 6. Navegador ---' Cyan
if ($BorrarCookiesEdge) {
    $cookies = "$env:LOCALAPPDATA\Microsoft\Edge\User Data\Default\Network\Cookies"
    if (Test-Path $cookies) {
        Reg '  ATENCION: borrando TODAS las cookies de Edge (perfil Default)' Red
        if (-not $DryRun) {
            Copy-Item $cookies (Join-Path $backup 'Edge-Cookies.bak') -Force -ErrorAction SilentlyContinue
            Remove-Item $cookies -Force -ErrorAction SilentlyContinue
        }
    } else { Reg '  no se encontro el fichero de cookies de Edge' }
} else { Reg '  cookies intactas. Se abrira el logout de Microsoft en InPrivate al final.' }

# --- 7. Registro del dispositivo (opcional) --------------------------------
Enter-UiStep 'dispositivo'
Reg ''
Reg '--- 7. Registro del dispositivo ---' Cyan
if ($QuitarWorkplaceJoin) {
    if ($estado['AzureAdJoined'] -eq 'YES') {
        Reg '  ABORTADO: el equipo esta unido a Entra (AzureAdJoined = YES).' Red
        Reg '  dsregcmd /leave lo sacaria del dominio. No se ejecuta.' Red
    } elseif ($estado['WorkplaceJoined'] -eq 'YES') {
        Reg '  ejecutando dsregcmd /leave (quita solo el registro de usuario)' Yellow
        if (-not $DryRun) { & dsregcmd.exe /leave | Out-Null }
    } else { Reg '  no hay WorkplaceJoin que quitar' }
} else {
    Reg "  omitido. WorkplaceJoined = $($estado['WorkplaceJoined']); AzureAdJoined = $($estado['AzureAdJoined'])"
    if ($estado['WorkplaceJoined'] -eq 'YES' -and $estado['AzureAdJoined'] -ne 'YES') {
        Reg '  HAY una cuenta de trabajo registrada. Quitarla a mano en:' Yellow
        Reg '  Configuracion > Cuentas > Acceso a trabajo o escuela > Desconectar' Yellow
    }
}

# ============================ VERIFICACION =================================
Enter-UiEnd
Reg ''
Reg '=== VERIFICACION ===' Cyan

Reg '--- Identidades de Office restantes ---'
$rest = $claves | Where-Object { Test-Path ('Registry::' + $_) }
if ($rest) { $rest | ForEach-Object { Reg "  QUEDA: $_" Red } } else { Reg '  OK: ninguna' Green }

Reg '--- Credenciales restantes ---'
$lineas2 = (cmdkey /list) 2>$null
$t2 = foreach ($l in $lineas2) { if ($l -match '^\s*(Target|Destino)\s*:\s*(.+?)\s*$') { $Matches[2] } }
$q  = $t2 | Where-Object { $x = $_; $patrones | Where-Object { $x -like "*$_*" } } | Select-Object -Unique
if ($q) { $q | ForEach-Object { Reg "  QUEDA: $_" Red } } else { Reg '  OK: ninguna de Office/Teams/OneDrive' Green }

Reg '--- Caches de token restantes ---'
$c2 = $carpetas | Where-Object { Test-Path $_ }
if ($c2) { $c2 | ForEach-Object { Reg "  QUEDA: $_" Yellow } } else { Reg '  OK: todas movidas' Green }

Reg '--- Resolucion del UPN en el servicio (getUserRealm) ---'
try {
    $realm = Invoke-RestMethod "https://login.microsoftonline.com/getuserrealm.srf?login=$Upn&json=1" -TimeoutSec 20
    Reg ("  Login .............: {0}" -f $realm.Login)
    Reg ("  DomainName ........: {0}" -f $realm.DomainName)
    Reg ("  NameSpaceType .....: {0}" -f $realm.NameSpaceType)
    Reg ("  FederationBrandName: {0}" -f $realm.FederationBrandName) $(if ($realm.FederationBrandName -eq $TenantEsperado) { 'Green' } else { 'Red' })
    if ($realm.FederationBrandName -eq $TenantEsperado) { Reg "  OK: el UPN resuelve al tenant $TenantEsperado." Green }
    else { Reg "  AVISO: no resuelve a $TenantEsperado. Revisar el dominio en el tenant." Red }
} catch { Reg "  no se pudo consultar: $($_.Exception.Message)" Red }

Reg '--- Tenant de origen ---'
try {
    $old = Invoke-RestMethod "https://login.microsoftonline.com/$TenantOrigen/v2.0/.well-known/openid-configuration" -TimeoutSec 20
    Reg ("  {0} sigue existiendo como tenant independiente: {1}" -f $TenantOrigen, $old.issuer) Yellow
    Reg '  La cuenta GUID vive alli. Si reaparece el tile, hay que deshabilitarla en ESE tenant.' Yellow
} catch { Reg "  $TenantOrigen ya no resuelve." Green }

# --- Cierre de sesion web + prueba -----------------------------------------
Reg ''
Reg '--- Abriendo logout y login limpio en InPrivate ---' Cyan
if (-not $DryRun) {
    $edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
    if (-not (Test-Path $edge)) { $edge = "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe" }
    if (Test-Path $edge) {
        Start-Process $edge -ArgumentList '--inprivate', 'https://login.microsoftonline.com/logout.srf'
        Start-Sleep -Seconds 4
        Start-Process $edge -ArgumentList '--inprivate', "https://outlook.office.com/mail/?login_hint=$Upn"
    } else {
        Start-Process 'https://login.microsoftonline.com/logout.srf'
        Start-Process "https://outlook.office.com/mail/?login_hint=$Upn"
    }
}

Reg ''
Reg "=== FIN. Log y respaldo en: $backup ===" Cyan
Reg "Siguiente paso manual: entrar escribiendo el UPN completo -> $Upn" Green
Reg "Si el tile GUID vuelve a aparecer: la cuenta sigue activa en el tenant $TenantOrigen." Yellow
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
