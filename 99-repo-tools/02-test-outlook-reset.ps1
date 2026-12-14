#Requires -Version 5.1

<#
.SYNOPSIS
    [ES] Prueba en sandbox la logica de borrado de los scripts de Outlook. No toca Outlook.
    [EN] Sandbox-tests the deletion logic behind the Outlook scripts. Never touches Outlook.

.DESCRIPTION
    NO toca la configuracion real de Outlook. Crea un arbol de registro
    de usar y tirar bajo HKCU:\Software\CodexTest y una carpeta
    temporal con perfiles, XML de Autodiscover y archivos .pst/.ost FALSOS,
    ejecuta la MISMA logica de borrado/backup que el script real contra ese
    sandbox, y comprueba con aserciones que:
      - Se eliminan Profiles, AutoDiscover, DefaultProfile y ruta heredada.
      - Una version basura (8.0 sin Profiles) se omite sin error.
      - Se borran los XML de Autodiscover.
      - Se CONSERVAN los .pst y .ost (y otros datos).
      - Se crean copias .reg de backup antes de borrar.
      - Ambos resets leen el correo del perfil predeterminado.
      - El reset completo selecciona correo explicito, perfil, Office o UPN
        y conserva el valor capturado despues del borrado del perfil.
    Al terminar elimina TODO el sandbox (registro + carpeta).

    Simula Windows 11 + Outlook Classic (Office 16.0).
.NOTES
    Contexto: usuario
#>

[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$script:fail = 0
$script:pass = 0
$script:backupNumber = 0

function Assert {
    param([string]$Name, [bool]$Condition)
    if ($Condition) { $script:pass++; Write-Host "  [PASS] $Name" -ForegroundColor Green }
    else            { $script:fail++; Write-Host "  [FAIL] $Name" -ForegroundColor Red }
}

# --- Helpers COPIADOS del script real (misma logica) -----------------------
$testParent = 'HKCU:\Software\CodexTest'
$testId = 'OutlookReset_' + [guid]::NewGuid().ToString('N')
$TestRoot = Join-Path $testParent $testId
$sandbox = Join-Path $env:TEMP $testId
$parentExisted = Test-Path -LiteralPath $testParent
$backupDir  = Join-Path $sandbox 'registry-backup'

function Backup-RegKey {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return }
    $regPath = $Path.Replace(':', '')
    $script:backupNumber++
    $out = Join-Path $backupDir "backup-$script:backupNumber.reg"
    & reg.exe export "$regPath" "$out" /y *> $null
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $out -PathType Leaf)) {
        throw 'No se pudo exportar la clave del sandbox.'
    }
}
function Remove-RegKey {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return 'skip' }
    Backup-RegKey -Path $Path
    Remove-Item -Path $Path -Recurse -Force -ErrorAction Stop
    return 'deleted'
}
function Remove-RegValue {
    param([string]$Path, [string]$Name)
    if (-not (Test-Path $Path)) { return 'skip' }
    if ($null -eq (Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue)) { return 'skip' }
    Backup-RegKey -Path $Path
    Remove-ItemProperty -Path $Path -Name $Name -Force -ErrorAction Stop
    return 'deleted'
}

try {
    Write-Host ''
    Write-Host '=== TEST AISLADO: Reset-OutlookClassic (W11 / Outlook Classic 16.0) ===' -ForegroundColor Cyan
    Write-Host "Sandbox registro: $TestRoot" -ForegroundColor DarkGray
    Write-Host "Sandbox disco   : $sandbox" -ForegroundColor DarkGray
    Write-Host ''

    # --- 1. Montar el sandbox (reg add crea rutas intermedias) -------------
    New-Item -ItemType Directory -Path $backupDir -Force | Out-Null
    $o16 = "$TestRoot\Office\16.0\Outlook"
    $o8  = "$TestRoot\Office\8.0\Outlook"        # version basura sin Profiles
    $leg = "$TestRoot\WinMsgSubsys\Profiles"     # equivalente a la ruta heredada

    & reg.exe add ($o16.Replace(':','') + '\Profiles\Outlook\9375CFF0413111d3B88A00104B2A6676') /f *> $null
    & reg.exe add ($o16.Replace(':','') + '\AutoDiscover') /v 'user@example.test' /d 'cache' /f *> $null
    & reg.exe add  $o16.Replace(':','') /v 'DefaultProfile' /t REG_SZ /d 'Outlook' /f *> $null
    & reg.exe add ($o8.Replace(':','')) /v 'Dummy' /d 'x' /f *> $null
    & reg.exe add  $leg.Replace(':','') /v 'p' /d 'x' /f *> $null

    # Carpeta de datos: XML de autodiscover + datos a conservar (mismo dir)
    $dataDir = Join-Path $sandbox 'Microsoft\Outlook'
    New-Item -ItemType Directory -Path $dataDir -Force | Out-Null
    Set-Content (Join-Path $dataDir '1A2B3C4DAutodiscover.xml') 'x'   # debe borrarse
    Set-Content (Join-Path $dataDir 'autodiscover.xml')         'x'   # debe borrarse
    Set-Content (Join-Path $dataDir 'fixture.ost')     'data' # CONSERVAR
    Set-Content (Join-Path $dataDir 'archivo-local.pst')        'data' # CONSERVAR
    Set-Content (Join-Path $dataDir 'extend.dat')               'data' # CONSERVAR (no match)

    # Verificacion del montaje
    Assert 'Sandbox: Profiles creado'      (Test-Path "$o16\Profiles")
    Assert 'Sandbox: AutoDiscover creado'  (Test-Path "$o16\AutoDiscover")
    Assert 'Sandbox: 5 archivos de datos'  ((Get-ChildItem $dataDir -File).Count -eq 5)

    # --- 2. Deteccion de versiones (misma regex que el script) -------------
    $officeRoots = @()
    Get-ChildItem "$TestRoot\Office" |
        Where-Object { $_.PSChildName -match '^\d+\.\d+$' } |
        ForEach-Object {
            $ok = "$TestRoot\Office\$($_.PSChildName)\Outlook"
            if (Test-Path $ok) { $officeRoots += $ok }
        }
    Assert 'Deteccion: encuentra 16.0 y 8.0' ($officeRoots.Count -eq 2)

    # --- 2b. Lectura de cuentas: funciones REALES extraidas del script ------
    $real = Join-Path (Split-Path $PSScriptRoot -Parent) '02-outlook\01-reset-outlook-profile.ps1'
    $ast  = [Management.Automation.Language.Parser]::ParseFile($real, [ref]$null, [ref]$null)
    $ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -in 'ConvertFrom-RegText', 'Get-OutlookAccounts' }, $true) |
        ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
    $mailRx = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

    $exAcc = "$o16\Profiles\Outlook\9375CFF0413111d3B88A00104B2A6676\00000002"
    $imAcc = "$o16\Profiles\Viejo\9375CFF0413111d3B88A00104B2A6676\00000001"
    New-Item -Path $exAcc -Force | Out-Null
    New-Item -Path $imAcc -Force | Out-Null
    $bin = { param($s) [Text.Encoding]::Unicode.GetBytes($s + [char]0) }
    New-ItemProperty -Path $exAcc -Name 'Account Name' -Value (& $bin 'User@example.test') -PropertyType Binary | Out-Null
    New-ItemProperty -Path $exAcc -Name 'clsid' -Value '{ED475418-B0D6-11D2-8C3B-00104B2A6676}' -PropertyType String | Out-Null
    New-ItemProperty -Path $imAcc -Name 'Account Name' -Value (& $bin 'Correo personal') -PropertyType Binary | Out-Null
    New-ItemProperty -Path $imAcc -Name 'Email' -Value (& $bin 'other@example.test') -PropertyType Binary | Out-Null

    $acc = @(Get-OutlookAccounts -Roots $officeRoots)
    Assert 'Cuentas: detecta 2 cuentas'                ($acc.Count -eq 2)
    Assert 'Cuentas: principal = Exchange por defecto' ($acc[0].Email -eq 'user@example.test' -and $acc[0].Default)
    Assert 'Cuentas: IMAP leida de Email, no del nombre' ($acc[1].Email -eq 'other@example.test')

    # Cargar solo las funciones de lectura del reset completo.
    $full = Join-Path (Split-Path $PSScriptRoot -Parent) '02-outlook\02-full-outlook-reset.ps1'
    $fullAst = [Management.Automation.Language.Parser]::ParseFile($full, [ref]$null, [ref]$null)
    foreach ($fn in $fullAst.FindAll({
        param($n)
        $n -is [Management.Automation.Language.FunctionDefinitionAst] -and
            $n.Name -in 'ConvertFrom-RegText', 'Get-OutlookAccounts', 'Get-OutlookRoots', 'Get-OutlookAccountSelection'
    }, $false)) {
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    $fullRoots = @(Get-OutlookRoots -OfficeBase "$TestRoot\Office")
    Assert 'Reset completo: version 16.0 antes de 8.0' ($fullRoots.Count -eq 2 -and $fullRoots[0] -eq $o16)
    $captured = Get-OutlookAccountSelection -Roots $fullRoots -OfficeBase "$TestRoot\Office" -Version '16.0' -WindowsUpn 'windows@example.test'
    Assert 'Reset completo: perfil predeterminado antes que el UPN' ($captured.Email -eq 'user@example.test' -and $captured.Source -eq "perfil 'Outlook'")
    $explicit = Get-OutlookAccountSelection -Roots $fullRoots -OfficeBase "$TestRoot\Office" -Version '16.0' -Email 'Explicit@Example.Test'
    Assert 'Reset completo: -Email tiene prioridad' ($explicit.Email -eq 'explicit@example.test' -and $explicit.Source -eq 'parametro -Email')

    # --- 3. Ejecutar la logica de borrado ----------------------------------
    $r8profiles = 'skip'
    foreach ($root in $officeRoots) {
        Remove-RegKey   -Path "$root\Profiles"     | Out-Null
        Remove-RegKey   -Path "$root\AutoDiscover" | Out-Null
        Remove-RegValue -Path $root -Name 'DefaultProfile' | Out-Null
    }
    # ruta heredada
    Remove-RegKey -Path $leg | Out-Null

    # XML de autodiscover en disco (mismo filtro que el script)
    Get-ChildItem -Path $dataDir -Filter '*autodiscover*.xml' -File |
        ForEach-Object { Remove-Item $_.FullName -Force }

    Assert 'Reset completo: el correo capturado sobrevive al borrado' ($captured.Email -eq 'user@example.test')
    $identity = "$TestRoot\Office\16.0\Common\Identity\Identities\fixture"
    New-Item -Path $identity -Force | Out-Null
    New-ItemProperty -LiteralPath $identity -Name EmailAddress -Value 'Office@Example.Test' -PropertyType String | Out-Null
    $officeAccount = Get-OutlookAccountSelection -Roots $fullRoots -OfficeBase "$TestRoot\Office" -Version '16.0' -WindowsUpn 'windows@example.test'
    Assert 'Reset completo: identidad de Office antes que el UPN' ($officeAccount.Email -eq 'office@example.test')
    Remove-Item -LiteralPath $identity -ErrorAction Stop
    $windowsAccount = Get-OutlookAccountSelection -Roots $fullRoots -OfficeBase "$TestRoot\Office" -Version '16.0' -WindowsUpn 'Windows@Example.Test'
    Assert 'Reset completo: UPN como ultimo recurso' ($windowsAccount.Email -eq 'windows@example.test')
    $empty = Get-OutlookAccountSelection -Roots $fullRoots -OfficeBase "$TestRoot\Office" -Version '16.0'
    Assert 'Reset completo: perfil vacio si no hay cuenta' ($empty.Email -eq '')

    # --- 4. ASERCIONES de resultado ----------------------------------------
    Write-Host ''
    Write-Host 'Resultados:' -ForegroundColor Cyan
    Assert 'Borrado: 16.0\Profiles eliminado'        (-not (Test-Path "$o16\Profiles"))
    Assert 'Borrado: 16.0\AutoDiscover eliminado'    (-not (Test-Path "$o16\AutoDiscover"))
    Assert 'Borrado: DefaultProfile eliminado'       ($null -eq (Get-ItemProperty -Path $o16 -Name 'DefaultProfile' -ErrorAction SilentlyContinue))
    Assert 'Conservado: clave 16.0\Outlook sigue'    (Test-Path $o16)
    Assert 'Omitido sin error: 8.0 (sin Profiles)'   (Test-Path $o8)
    Assert 'Borrado: ruta heredada eliminada'        (-not (Test-Path $leg))

    Assert 'Borrado: XML autodiscover (hash) fuera'  (-not (Test-Path (Join-Path $dataDir '1A2B3C4DAutodiscover.xml')))
    Assert 'Borrado: autodiscover.xml fuera'         (-not (Test-Path (Join-Path $dataDir 'autodiscover.xml')))

    Assert 'CONSERVADO: .ost intacto'                (Test-Path (Join-Path $dataDir 'fixture.ost'))
    Assert 'CONSERVADO: .pst intacto'                (Test-Path (Join-Path $dataDir 'archivo-local.pst'))
    Assert 'CONSERVADO: .dat intacto'                (Test-Path (Join-Path $dataDir 'extend.dat'))

    $backups = Get-ChildItem $backupDir -Filter '*.reg' -ErrorAction SilentlyContinue
    Assert 'Backup: se generaron copias .reg'        ($backups.Count -ge 3)
}
finally {
    # --- 5. Limpieza TOTAL del sandbox -------------------------------------
    if (Test-Path -LiteralPath $TestRoot) { Remove-Item -LiteralPath $TestRoot -Recurse -Force -ErrorAction Stop }
    if (-not $parentExisted -and (Test-Path -LiteralPath $testParent) -and
        -not (Get-ChildItem -LiteralPath $testParent -ErrorAction Stop) -and
        -not ((Get-Item -LiteralPath $testParent -ErrorAction Stop).Property)) {
        Remove-Item -LiteralPath $testParent -ErrorAction Stop
    }
    if (Test-Path -LiteralPath $sandbox) { Remove-Item -LiteralPath $sandbox -Recurse -Force -ErrorAction Stop }
    Write-Host ''
    Write-Host 'Sandbox eliminado (registro + carpeta).' -ForegroundColor DarkGray
}

Write-Host ''
if ($script:fail -eq 0) {
    Write-Host "RESULTADO: TODO OK  ($script:pass aserciones pasadas)" -ForegroundColor Green
    exit 0
} else {
    Write-Host "RESULTADO: $script:fail FALLOS, $script:pass OK" -ForegroundColor Red
    exit 1
}
