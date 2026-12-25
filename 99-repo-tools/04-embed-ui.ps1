<#
.SYNOPSIS
    [ES] Copia la interfaz de consola (console-ui.psm1) dentro de los scripts que la usan.
    [EN] Copies the console interface (console-ui.psm1) into the scripts that use it.

.DESCRIPTION
    Cada script se descarga suelto, asi que la interfaz tiene que ir dentro. La fuente es
    console-ui.psm1; este script la pone entre las marcas '#region Interfaz de consola' y
    '#endregion Interfaz de consola' de los .ps1 que las tengan. Lo demas no se toca.
.PARAMETER Comprobar
    No escribe: falla si algun script lleva una copia distinta de la fuente.
.EXAMPLE
    .\04-embed-ui.ps1
.EXAMPLE
    .\04-embed-ui.ps1 -Comprobar
.NOTES
    Contexto: usuario
    PowerShell 5.1 y 7.
#>
[CmdletBinding()]
param([switch]$Comprobar)

$ErrorActionPreference = 'Stop'
$raiz  = Split-Path $PSScriptRoot -Parent
$motor = ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'console-ui.psm1')) -replace "`r`n", "`n").TrimEnd() -replace "`n", "`r`n"
$rx    = [regex]'(?s)(#region Interfaz de consola[^\r\n]*\r?\n).*?(\r?\n#endregion Interfaz de consola)'
$mal   = 0

foreach ($f in (Get-ChildItem $raiz -Filter *.ps1 -Recurse -File | Where-Object { $_.FullName -ne $PSCommandPath } | Sort-Object FullName)) {
    $texto = [IO.File]::ReadAllText($f.FullName)
    if (-not $rx.IsMatch($texto)) { continue }
    $nuevo = $rx.Replace($texto, { param($m) $m.Groups[1].Value + $motor + $m.Groups[2].Value }, 1)
    if (($nuevo -replace "`r`n", "`n") -ceq ($texto -replace "`r`n", "`n")) { Write-Host "  [ OK  ] $($f.Name)" -ForegroundColor Green; continue }
    if ($Comprobar) { $mal++; Write-Host "  [FALLO] $($f.Name): copia distinta de console-ui.psm1" -ForegroundColor Red; continue }
    [IO.File]::WriteAllText($f.FullName, $nuevo, (New-Object Text.UTF8Encoding $true))
    Write-Host "  [ACTUA] $($f.Name)" -ForegroundColor Yellow
}
if ($mal) { exit 1 }
