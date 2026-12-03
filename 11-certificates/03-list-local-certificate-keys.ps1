#Requires -Version 5.1
<#
.SYNOPSIS
    [ES] Lista los certificados de Equipo local > Personal e indica si tienen clave privada.
    [EN] Lists certificates in Local Computer > Personal and reports whether they have a private key.
.NOTES
    Contexto: usuario
#>
[CmdletBinding()]
param()

$store = 'Cert:\LocalMachine\My'
$certificates = @(Get-ChildItem -LiteralPath $store -ErrorAction Stop)
if ($certificates.Count -eq 0) {
    Write-Host 'No hay certificados en Equipo local > Personal en este equipo.'
    return
}

$certificates | Sort-Object Subject, Thumbprint | ForEach-Object {
    [pscustomobject]@{
        Certificado = $_.GetNameInfo('SimpleName', $false)
        ClavePrivada = if ($_.HasPrivateKey) { 'Si' } else { 'No' }
        Caduca = $_.NotAfter.ToString('yyyy-MM-dd')
        Huella = $_.Thumbprint
    }
}
