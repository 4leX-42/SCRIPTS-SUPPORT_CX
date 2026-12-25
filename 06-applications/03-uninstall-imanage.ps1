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

# Solo se ejecuta lo que esta en rutas donde unicamente escriben los administradores.
function Test-TrustedPath {
    param([string]$Path)
    try { $full = [IO.Path]::GetFullPath($Path) } catch { return $false }
    foreach ($r in $env:ProgramFiles, ${env:ProgramFiles(x86)}, "$env:ProgramData\Package Cache") {
        if ($r -and $full.StartsWith("$r\", [StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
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
    # Work Desktop registra su desinstalador en ProgramData, donde un usuario puede dejar una DLL
    # al lado. Se usa la copia identica que el producto tiene en Program Files.
    if ($exe -like "$env:ProgramData\iManage\*") {
        $hoja = Split-Path $exe -Leaf
        $copia = Get-Item -Path "$env:ProgramFiles\iManage\Work*\*\cleanup\$hoja", "${env:ProgramFiles(x86)}\iManage\Work*\*\cleanup\$hoja" -ErrorAction SilentlyContinue |
            Sort-Object { $_.FullName -notlike "*$($Entry.DisplayVersion)*" } | Select-Object -First 1
        if (-not $copia) { return $null }
        # Desde su carpeta no puede borrarse a si mismo y falla a medias: se lanza una copia.
        $dir = Join-Path $script:TmpDir 'work-desktop'
        if (-not (Test-Path -LiteralPath $dir)) { Copy-Item -LiteralPath $copia.DirectoryName -Destination $dir -Recurse -Force -WhatIf:$false }
        $exe = Join-Path $dir $hoja
    }
    if (-not (Test-Path -LiteralPath $exe)) { return $null }
    if (-not (Test-TrustedPath $exe)) { Write-Log "Ruta no fiable, no se ejecuta: $exe" 'ERR'; return $null }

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

# Borra un arbol sin salir de el. Cada elemento se abre sin seguir enlaces, se comprueba que su
# ruta real es la esperada y se borra ese mismo objeto abierto. Si un usuario cambia una carpeta
# por un enlace a mitad del borrado, la ruta real deja de coincidir y no se toca.
# De los enlaces que haya dentro se quita el enlace, nunca su destino.
$CodigoBorrado = @'
using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;
public static class BorradoSeguro {
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFileW(string n, uint acc, uint share, IntPtr sec, uint disp, uint flags, IntPtr tpl);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle h, byte[] info);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern uint GetFinalPathNameByHandleW(SafeFileHandle h, StringBuilder b, uint n, uint flags);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(SafeFileHandle h, int clase, byte[] info, uint n);

    static string Error(string ruta) { return ruta + ": " + new Win32Exception(Marshal.GetLastWin32Error()).Message; }

    public static void Borrar(string ruta) {
        string error = null;
        Elemento(ruta.TrimEnd('\\'), true, ref error);
        if (error != null) throw new IOException(error);
    }
    static void Elemento(string ruta, bool raiz, ref string error) {
        // DELETE | FILE_READ_ATTRIBUTES; comparte todo; OPEN_EXISTING;
        // FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT.
        using (SafeFileHandle h = CreateFileW(@"\\?\" + ruta, 0x10080, 7, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero)) {
            if (h.IsInvalid) { if (error == null) error = Error(ruta); return; }
            StringBuilder real = new StringBuilder(32768);
            if (GetFinalPathNameByHandleW(h, real, 32768, 0) == 0) { if (error == null) error = Error(ruta); return; }
            if (!String.Equals(real.ToString(), @"\\?\" + ruta, StringComparison.OrdinalIgnoreCase)) {
                error = "Es un enlace o pasa por uno, no se borra: " + ruta; return;
            }
            byte[] b = new byte[52];
            if (!GetFileInformationByHandle(h, b)) { if (error == null) error = Error(ruta); return; }
            uint attr = BitConverter.ToUInt32(b, 0);
            bool enlace = (attr & 0x400) != 0;
            if (enlace && raiz) { error = "Es un enlace o pasa por uno, no se borra: " + ruta; return; }
            if (!enlace && (attr & 0x10) != 0) {
                string[] hijos;
                try { hijos = Directory.GetFileSystemEntries(ruta); }
                catch (Exception e) { if (error == null) error = e.Message; return; }
                foreach (string x in hijos) Elemento(ruta + "\\" + Path.GetFileName(x), false, ref error);
            }
            // FileDispositionInfoEx: DELETE | POSIX_SEMANTICS | IGNORE_READONLY_ATTRIBUTE.
            // En un Windows sin esa clase, FileDispositionInfo.
            if (!SetFileInformationByHandle(h, 21, BitConverter.GetBytes(0x13), 4) &&
                !SetFileInformationByHandle(h, 4, new byte[] { 1 }, 1) && error == null) error = Error(ruta);
        }
    }
}
'@

function Remove-Resto {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    if (-not $PSCmdlet.ShouldProcess($Path, 'Eliminar')) { return }
    try {
        if ($Path -match '^[A-Za-z]:\\') { [BorradoSeguro]::Borrar($Path) }
        else { Remove-Item -LiteralPath $Path -Recurse -Force -Confirm:$false -ErrorAction Stop }
        Write-Log "Eliminado: $Path" 'OK'
    } catch {
        $motivo = $_.Exception.GetBaseException().Message
        if ($motivo -match 'Es un enlace') { Write-Log $motivo 'WARN'; return }
        # Suele ser una DLL cargada en el Explorador o en Office: se suelta al reiniciar.
        $script:Reinicio = $true
        Write-Log "En uso, queda parte: $Path | $motivo" 'WARN'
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

if (-not $WhatIfPreference) { Open-Ui 'Desinstalar iManage' @('preparar', 'cerrar', 'desinstalar', 'restos') }
try {
Enter-UiStep 'preparar'
Write-Log "INICIO desinstalacion de iManage | equipo $env:COMPUTERNAME | usuario $env:USERNAME"

# En Program Files: hereda permisos que solo dejan escribir a administradores.
$script:TmpDir = Join-Path $env:ProgramFiles ('rm-imanage-{0}' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
[void][IO.Directory]::CreateDirectory($script:TmpDir)

# Add-Type compila en TEMP: se apunta a la carpeta protegida mientras dura.
$tempPrevio = $env:TEMP, $env:TMP
try {
    $env:TEMP = $env:TMP = $script:TmpDir
    if (-not ('BorradoSeguro' -as [type])) { Add-Type -TypeDefinition $CodigoBorrado -ErrorAction Stop }
} catch { Write-Log "No se podran borrar las carpetas residuales: $($_.Exception.Message)" 'WARN' }
finally { $env:TEMP, $env:TMP = $tempPrevio }

Enter-UiStep 'cerrar'
if (-not (Close-Office)) {
    Remove-Item -LiteralPath $script:TmpDir -Recurse -Force -Confirm:$false -ErrorAction SilentlyContinue
    Write-Log 'FIN sin cambios. Guarda y cierra esas aplicaciones, o lanzalo con -CloseOffice' 'ERR'
    exit 2
}

$entradas = @(Get-IManageEntry | Sort-Object { Get-IManageOrder $_ }, { Get-IManagePriority $_ })
if (-not $entradas) { Write-Log 'No hay productos de iManage registrados; se revisan restos' 'WARN' }

Stop-IManage

Enter-UiStep 'desinstalar'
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
    Enter-UiStep 'restos'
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

Enter-UiEnd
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
} finally { Close-Ui }   # tambien con return, exit, error o Ctrl+C
