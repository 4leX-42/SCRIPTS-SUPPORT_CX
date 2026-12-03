#Requires -Version 5.1
<#
.SYNOPSIS
    [ES] Exporta o importa en lote los certificados del almacen Personal de Windows.
    [EN] Exports or imports certificates from the Windows Personal store in bulk.
.DESCRIPTION
CurrentUser usa la cuenta que ejecuta el script. LocalMachine usa Equipo local.
Para LocalMachine, abre PowerShell como administrador en cada equipo.
Path indica una carpeta nueva al exportar y la carpeta de la copia al importar.
WhatIf muestra el plan. Si hace falta una contrasena, se solicita de forma oculta.
.NOTES
    Contexto: mixto
.EXAMPLE
.\04-move-personal-certificates.ps1 -Path "$env:LOCALAPPDATA\Certificados-Migracion" -WhatIf
.EXAMPLE
.\04-move-personal-certificates.ps1 -Path "$env:LOCALAPPDATA\Certificados-Migracion"
.EXAMPLE
.\04-move-personal-certificates.ps1 -Import -Path "$env:LOCALAPPDATA\Certificados-Migracion"
.EXAMPLE
.\04-move-personal-certificates.ps1 -Scope LocalMachine -Path "$env:LOCALAPPDATA\Certificados-Equipo"
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$Path,
    [ValidateSet('CurrentUser', 'LocalMachine')]
    [string]$Scope = 'CurrentUser',
    [switch]$Import,
    [securestring]$Password
)

$ErrorActionPreference = 'Stop'
$store = "Cert:\$Scope\My"
$provider = $null
$drive = $null
$folder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
    $Path, [ref]$provider, [ref]$drive
)
if ($provider.Name -ne 'FileSystem') {
    throw 'Path debe apuntar a una carpeta del sistema de archivos.'
}

if ($Import) {
    $items = @(Get-ChildItem -LiteralPath $folder -File | Where-Object {
        $_.Name -match '^[0-9A-F]{40}\.(pfx|cer)$'
    } | Sort-Object Extension -Descending)
    $needsPassword = $items.Extension -contains '.pfx'
    $action = "Importar $($items.Count) archivos en $store"
} else {
    if (Test-Path -LiteralPath $folder) {
        throw 'La carpeta de exportacion ya existe. Indica una carpeta nueva.'
    }
    $items = @(Get-ChildItem -LiteralPath $store)
    $needsPassword = $items.HasPrivateKey -contains $true
    $action = "Exportar $($items.Count) certificados de $store"
}

if ($items.Count -eq 0) {
    if ($Import) {
        Write-Host "No hay archivos de la copia para importar en $folder."
    } else {
        Write-Host "No hay certificados en $store en este equipo."
    }
    return
}
if (-not $PSCmdlet.ShouldProcess($folder, $action)) { return }

if ($needsPassword) {
    if (-not $Password) {
        $prompt = if ($Import) { 'Contrasena que elegiste al exportar los PFX' } else { 'Elige una contrasena nueva para proteger los PFX' }
        $Password = Read-Host $prompt -AsSecureString
    }
    if ($Password.Length -eq 0) { throw 'La contrasena de los archivos PFX no puede estar vacia.' }
}

$pfxCount = 0
$cerCount = 0
$skipped = 0
$missingKeys = 0
$failed = 0

if ($Import) {
    foreach ($file in $items) {
        try {
            $thumbprint = $file.BaseName
            $certPath = Join-Path $store $thumbprint
            $hasKey = $file.Extension -ieq '.pfx'
            if (Test-Path -LiteralPath $certPath) {
                $existing = Get-Item -LiteralPath $certPath
                if ($existing.HasPrivateKey -or -not $hasKey) {
                    $skipped++
                    continue
                }
            }

            if ($hasKey) {
                $pfxData = Get-PfxData -FilePath $file.FullName -Password $Password
                $leaf = @($pfxData.EndEntityCertificates)
                if ($leaf.Count -ne 1 -or $leaf[0].Thumbprint -ne $thumbprint) {
                    throw 'El contenido del PFX no coincide con su nombre.'
                }
                Import-PfxCertificate -FilePath $file.FullName -Password $Password -CertStoreLocation $store | Out-Null
            } else {
                if ([System.Security.Cryptography.X509Certificates.X509Certificate2]::GetCertContentType($file.FullName) -ne 'Cert') {
                    throw 'El archivo CER debe contener un solo certificado publico.'
                }
                $publicCert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($file.FullName)
                try {
                    if ($publicCert.Thumbprint -ne $thumbprint) {
                        throw 'El contenido del CER no coincide con el certificado publico esperado.'
                    }
                } finally {
                    $publicCert.Dispose()
                }
                Import-Certificate -FilePath $file.FullName -CertStoreLocation $store | Out-Null
            }

            $installed = Get-Item -LiteralPath $certPath
            if ($hasKey -and -not $installed.HasPrivateKey) { throw 'Falta la clave privada en el destino.' }
            if ($hasKey) { $pfxCount++ } else { $cerCount++ }
        } catch {
            $failed++
            Write-Warning "$($file.Name) - $($_.Exception.Message)"
        }
    }
} else {
    New-Item -ItemType Directory -Path $folder | Out-Null
    foreach ($cert in $items) {
        $base = Join-Path $folder $cert.Thumbprint
        if ($cert.HasPrivateKey) {
            $pending = "$base.pending.pfx"
            try {
                Export-PfxCertificate -Cert $cert -FilePath $pending -Password $Password `
                    -ChainOption EndEntityCertOnly -CryptoAlgorithmOption AES256_SHA256 -NoClobber | Out-Null
                $pfxData = Get-PfxData -FilePath $pending -Password $Password
                if ($pfxData.EndEntityCertificates.Thumbprint -ne $cert.Thumbprint) {
                    throw 'No se pudo verificar el certificado exportado.'
                }
                [IO.File]::Move($pending, "$base.pfx")
                $pfxCount++
                continue
            } catch {
                $missingKeys++
                Write-Warning "$($cert.Thumbprint) sin copia de la clave privada - $($_.Exception.Message)"
            } finally {
                if ([IO.File]::Exists($pending)) { [IO.File]::Delete($pending) }
            }
        }

        try {
            Export-Certificate -Cert $cert -FilePath "$base.cer" -Type CERT -NoClobber | Out-Null
            $publicCert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new("$base.cer")
            try {
                if ($publicCert.Thumbprint -ne $cert.Thumbprint) { throw 'No se pudo verificar el CER.' }
            } finally {
                $publicCert.Dispose()
            }
            $cerCount++
        } catch {
            $failed++
            Write-Warning "$($cert.Thumbprint) - $($_.Exception.Message)"
        }
    }
}

Write-Host "PFX con clave: $pfxCount | CER publicos: $cerCount | Ya presentes: $skipped | Claves sin copiar: $missingKeys | Fallos: $failed"
Write-Host "Carpeta: $folder"
if ($failed) { throw "La operacion termino con $failed fallos. Revisa los avisos." }
