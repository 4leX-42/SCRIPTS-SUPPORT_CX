#Requires -RunAsAdministrator

<#
.SYNOPSIS
    [ES] Quita el ahorro de energia de la tarjeta Wi-Fi o de cable, pone el plan de alto rendimiento y avisa si el cable enlaza a 100 Mbps.
    [EN] Disables Wi-Fi and Ethernet adapter power saving, switches to high performance and warns when a cable links at 100 Mbps.

.DESCRIPTION
    [ES]
    Para el caso tipico de "se me corta el wifi cada dos por tres" en portatiles y de "el
    cable va a 100 megas con fibra de 1 Gb" en sobremesas. Actua sobre cuatro frentes:

      1. Plan de energia del sistema -> Alto rendimiento. Si el plan no existe en el equipo
         (algunos OEM lo quitan), lo duplica desde la plantilla de Windows; si tampoco puede,
         se queda en Equilibrado y avisa.
      2. Wi-Fi: apaga el ahorro de energia, desactiva el modo de suspension, sube la
         agresividad de roaming y la potencia de transmision al maximo que declare el
         driver, y activa el refuerzo de rendimiento si existe.
      3. Cable: devuelve la velocidad a negociacion automatica si estaba forzada (un valor
         fijo que el router no admite deja el enlace a 100 Mbps o sin enlace) y apaga
         Ethernet ecologico (EEE), Green Ethernet, Gigabit Lite, el modo de ahorro y la
         bajada de velocidad al apagar o sin actividad. Los drivers de Realtek vuelven a
         activar todo esto en cada actualizacion, por eso conviene repetir el script.
      4. En los dos: quita "Permitir que el equipo apague este dispositivo".

    Al final mide el enlace. Si una tarjeta de cable que admite 1 Gbps o mas sigue a 100
    Mbps, el problema es fisico: gigabit necesita los 4 pares del cable y con 2 solo
    negocia 100. Hay que cambiar el cable o probar otra boca; si con otro cable sigue
    igual, el conector de la placa esta mal (tarjeta PCIe o adaptador USB 3.0 gigabit).

    Los nombres visibles de las propiedades avanzadas cambian con el fabricante y con el
    idioma de Windows, asi que el script busca primero por la clave de registro del driver
    (*SpeedDuplex, *EEE, ...), que no se traduce, y si no por el nombre en ingles. Solo
    toca las que el adaptador declara y admiten el valor buscado. No actualiza drivers.

    Cambiar una propiedad reinicia el adaptador: la conexion se corta unos segundos. Si se
    trabaja en remoto por esa misma tarjeta, la sesion vuelve sola al reconectar.

    [EN]
    For the classic "my wifi drops every few minutes" on laptops and "the cable runs at 100
    Mbps on a 1 Gb line" on desktops. It works on four fronts:

      1. System power plan -> High performance. If that plan is missing (some OEMs strip it),
         it is duplicated from the Windows template; if that also fails, the machine stays on
         Balanced and the script says so.
      2. Wi-Fi: turn off power saving, disable selective suspend, raise roaming
         aggressiveness and transmit power to the highest value the driver declares, and
         enable throughput boost where present.
      3. Ethernet: put speed back to auto negotiation if it was forced (a fixed value the
         router does not support leaves the link at 100 Mbps or down) and turn off Energy
         Efficient Ethernet, Green Ethernet, Gigabit Lite, power saving mode and the speed
         drop on shutdown or idle. Realtek drivers turn all of this back on with every
         update, so rerun the script after one.
      4. Both: clear "Allow the computer to turn off this device".

    It then checks the link. If a wired adapter that supports 1 Gbps or more is still at
    100 Mbps, the fault is physical: gigabit needs all 4 cable pairs and with 2 it only
    negotiates 100. Swap the cable or try another port; if another cable behaves the same,
    the board connector is bad (PCIe card or USB 3.0 gigabit adapter).

    Display names of advanced properties change with the vendor and the Windows language,
    so the script matches the driver registry keyword first (*SpeedDuplex, *EEE, ...),
    which is never translated, then the English display name. It only touches properties
    the adapter declares that accept the target value. It does not update drivers.

    Changing a property resets the adapter: the link drops for a few seconds. A remote
    session over that same adapter comes back on its own when it reconnects.

.PARAMETER Adaptador
    [ES] Nombre del adaptador. Por defecto, todas las tarjetas fisicas Wi-Fi y de cable conectadas.
    [EN] Adapter name. Defaults to every connected physical Wi-Fi and Ethernet adapter.

.PARAMETER DryRun
    [ES] Enumera lo que cambiaria sin tocar nada.
    [EN] Lists what would change without touching anything.

.EXAMPLE
    .\01-optimize-wifi-adapter.ps1 -DryRun

.EXAMPLE
    .\01-optimize-wifi-adapter.ps1 -Adaptador 'Ethernet'

.NOTES
    Contexto: admin
    [ES] Requiere admin (toca el plan de energia y el driver). Reiniciar para aplicarlo todo.
         Sube el consumo de bateria: es el precio de que no se corte.
    [EN] Requires admin (touches the power plan and the driver). Reboot to apply everything.
         Battery drain goes up: that is the trade-off for a stable link.

    PowerShell 5.1 y 7. Windows 10 y 11.
#>
[CmdletBinding()]
param(
    [string]$Adaptador,
    [switch]$DryRun
)

$ErrorActionPreference = 'Continue'

# GUID de los planes de energia de Windows. Son fijos en todas las instalaciones.
$PLAN_ALTO_RENDIMIENTO = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c'
$PLAN_EQUILIBRADO      = 'e9a42b02-d5df-448d-aa00-03f14749eb61'

function Escribir([string]$texto, [string]$color = 'Gray') { Write-Host $texto -ForegroundColor $color }

# Tipo de medio NDIS: 802.3 es cable; Wi-Fi aparece como 802.3 (adaptado) o Native 802.11,
# asi que la distincion fiable es el tipo fisico.
function Es-WiFi($a) { return ($a.PhysicalMediaType -like '*802.11*' -or $a.InterfaceDescription -match 'Wireless|Wi-?Fi|WLAN') }

# Velocidad maxima declarada por *SpeedDuplex, en Mbps. 0 si no se puede saber.
function Velocidad-Maxima($nombreAdaptador) {
    $sd = Get-NetAdapterAdvancedProperty -Name $nombreAdaptador -RegistryKeyword '*SpeedDuplex' -ErrorAction SilentlyContinue
    if (-not $sd) { return 0 }
    $max = 0
    foreach ($v in $sd.ValidDisplayValues) {
        if ($v -match '(\d+(?:[.,]\d+)?)\s*(G|M)') {
            $n = [double]($matches[1] -replace ',', '.')
            if ($matches[2] -eq 'G') { $n = $n * 1000 }
            if ($n -gt $max) { $max = $n }
        }
    }
    return $max
}

Escribir ''
Escribir '=== Optimizacion de la tarjeta de red (Wi-Fi y cable) ===' Cyan
if ($DryRun) { Escribir '    modo simulacion: no se cambia nada' Yellow }
Escribir ''

# --- 1. Plan de energia -----------------------------------------------------
Escribir '--- Plan de energia ---' Cyan
$planPrevio = (powercfg /getactivescheme) -replace '.*:\s*', ''
Escribir "  plan actual: $planPrevio"

if ($DryRun) {
    Escribir '  [SIM] se activaria Alto rendimiento' Yellow
}
else {
    powercfg /setactive $PLAN_ALTO_RENDIMIENTO 2>$null
    if (-not $?) {
        # Algunos OEM eliminan el plan; se recrea desde la plantilla de Windows.
        Escribir '  Alto rendimiento no existe, duplicandolo desde la plantilla' Yellow
        powercfg /duplicatescheme $PLAN_ALTO_RENDIMIENTO 2>$null
        powercfg /setactive $PLAN_ALTO_RENDIMIENTO 2>$null
    }
    if ($?) {
        Escribir '  [OK] Alto rendimiento activado' Green
    }
    else {
        powercfg /setactive $PLAN_EQUILIBRADO 2>$null
        Escribir '  [AVISO] no se pudo activar Alto rendimiento; se deja Equilibrado' Red
    }
}

# --- 2. Localizar los adaptadores ------------------------------------------
Escribir ''
Escribir '--- Adaptadores ---' Cyan
if ($Adaptador) {
    $adaptadores = @(Get-NetAdapter -Name $Adaptador -ErrorAction SilentlyContinue)
}
else {
    # Solo hardware real conectado: fuera VPN, VirtualBox, VMware, Hyper-V y Bluetooth.
    $adaptadores = @(Get-NetAdapter -Physical -ErrorAction SilentlyContinue | Where-Object {
        $_.Status -eq 'Up' -and $_.InterfaceDescription -notmatch 'Bluetooth|Virtual|VPN|TAP-|Hyper-V'
    })
}

if ($adaptadores.Count -eq 0) {
    Escribir '  ABORTADO: no se ha encontrado ninguna tarjeta de red conectada.' Red
    Escribir '  Indicala a mano con -Adaptador "<nombre>". Lista con: Get-NetAdapter' Yellow
    return
}
foreach ($a in $adaptadores) {
    $tipo = if (Es-WiFi $a) { 'Wi-Fi' } else { 'cable' }
    Escribir ("  usando: {0} ({1}, {2}, {3})" -f $a.Name, $tipo, $a.InterfaceDescription, $a.LinkSpeed) Green
}

# --- 3. Reglas de propiedades avanzadas ------------------------------------
# Clave = palabra de registro del driver (no se traduce). Patron = nombre visible en ingles,
# para drivers que no usan las claves estandar. Valor = valor de registro buscado; Valores =
# nombres visibles buscados; Maximo = el ultimo valor que declara el driver.
$reglasWiFi = @(
    @{ Patron = '*Power*Save*';     Valores = @('Off', 'Disabled') }
    @{ Patron = '*Sleep*';          Valores = @('Disabled', 'Off') }
    @{ Patron = '*MIMO*';           Valores = @('No SMPS') }
    @{ Patron = '*Throughput*';     Valores = @('Enabled') }
    @{ Patron = '*Roaming*';        Maximo  = $true }
    @{ Patron = '*Transmit Power*'; Maximo  = $true }
    @{ Patron = '*Tx Power*';       Maximo  = $true }
)

$reglasCable = @(
    # 0 = negociacion automatica. Forzado a 2.5G o 1G con un router que no lo admite, el
    # enlace baja a 100 Mbps o no levanta.
    @{ Clave = '*SpeedDuplex';         Valor = '0'; Patron = '*Speed*Duplex*';          Valores = @('Auto Negotiation') }
    @{ Clave = '*EEE';                 Valor = '0'; Patron = '*Energy*Efficient*';      Valores = @('Disabled', 'Off') }
    @{ Clave = 'AdvancedEEE';          Valor = '0'; Patron = '*Advanced EEE*';          Valores = @('Disabled', 'Off') }
    @{ Clave = 'EnableGreenEthernet';  Valor = '0'; Patron = '*Green Ethernet*';        Valores = @('Disabled', 'Off') }
    @{ Clave = 'GigaLite';             Valor = '0'; Patron = '*Gigabit Lite*';          Valores = @('Disabled', 'Off') }
    @{ Clave = 'PowerSavingMode';      Valor = '0'; Patron = '*Power Saving Mode*';     Valores = @('Disabled', 'Off') }
    @{ Clave = 'AutoDisableGigabit';   Valor = '0'; Patron = '*Auto Disable Gigabit*';  Valores = @('Disabled', 'Off') }
    @{ Clave = 'ReduceSpeedOnPowerDown'; Valor = '0'; Patron = '*Reduce Speed*';        Valores = @('Disabled', 'Off') }
    @{ Clave = 'SipsEnabled';          Valor = '0'; Patron = '*System Idle Power*';     Valores = @('Disabled', 'Off') }
    @{ Clave = 'ULPMode';              Valor = '0'; Patron = '*Ultra Low Power*';       Valores = @('Disabled', 'Off') }
)

function Ajustar-Adaptador($nombre, $reglas) {
    $props = @(Get-NetAdapterAdvancedProperty -Name $nombre -ErrorAction SilentlyContinue)
    if ($props.Count -eq 0) {
        Escribir '  el driver no expone propiedades avanzadas: nada que ajustar' Yellow
        return
    }

    $tocadas = 0
    foreach ($p in $props) {
        foreach ($regla in $reglas) {
            $porClave  = $regla.Clave -and $p.RegistryKeyword -eq $regla.Clave
            $porNombre = $regla.Patron -and $p.DisplayName -like $regla.Patron
            if (-not ($porClave -or $porNombre)) { continue }

            $destinoReg = $null
            $destino    = $null
            if ($porClave -and $null -ne $regla.Valor -and $p.ValidRegistryValues -contains $regla.Valor) {
                $destinoReg = $regla.Valor
            }
            elseif ($regla.Maximo) {
                # El driver lista los valores de menor a mayor: el ultimo es el maximo.
                $destino = $p.ValidDisplayValues | Select-Object -Last 1
            }
            elseif ($regla.Valores) {
                foreach ($v in $regla.Valores) {
                    if ($p.ValidDisplayValues -contains $v) { $destino = $v; break }
                }
            }

            if ($null -ne $destinoReg) {
                if (@($p.RegistryValue) -contains $destinoReg) { break }
                $i = [array]::IndexOf(@($p.ValidRegistryValues), $destinoReg)
                $visible = if ($i -ge 0 -and $i -lt @($p.ValidDisplayValues).Count) { @($p.ValidDisplayValues)[$i] } else { "valor $destinoReg" }
                $texto = '{0}: {1} -> {2}' -f $p.DisplayName, $p.DisplayValue, $visible
            }
            elseif ($destino) {
                if ($p.DisplayValue -eq $destino) { break }
                $texto = '{0}: {1} -> {2}' -f $p.DisplayName, $p.DisplayValue, $destino
            }
            else { continue }   # esta regla no aplica a este driver: probar la siguiente

            if ($DryRun) {
                Escribir "  [SIM] $texto" Yellow
            }
            else {
                try {
                    if ($null -ne $destinoReg) {
                        Set-NetAdapterAdvancedProperty -Name $nombre -RegistryKeyword $p.RegistryKeyword -RegistryValue $destinoReg -NoRestart -ErrorAction Stop
                    }
                    else {
                        Set-NetAdapterAdvancedProperty -Name $nombre -DisplayName $p.DisplayName -DisplayValue $destino -NoRestart -ErrorAction Stop
                    }
                    Escribir "  [OK] $texto" Green
                }
                catch {
                    Escribir ("  [ERROR] {0}: {1}" -f $p.DisplayName, $_.Exception.Message) Red
                }
            }
            $tocadas++
            break
        }
    }
    if ($tocadas -eq 0) { Escribir '  propiedades avanzadas ya en el valor correcto' Green }
    return $tocadas
}

$reiniciar = @()
foreach ($a in $adaptadores) {
    $wifi = Es-WiFi $a
    Escribir ''
    Escribir ("--- {0} ({1}) ---" -f $a.Name, $(if ($wifi) { 'Wi-Fi' } else { 'cable' })) Cyan

    $reglas = if ($wifi) { $reglasWiFi } else { $reglasCable }
    $n = Ajustar-Adaptador $a.Name $reglas

    # "Permitir que el equipo apague este dispositivo para ahorrar energia".
    $pm = Get-NetAdapterPowerManagement -Name $a.Name -ErrorAction SilentlyContinue
    if ($pm -and $pm.AllowComputerToTurnOffDevice -eq 'Enabled') {
        if ($DryRun) {
            Escribir '  [SIM] Permitir que el equipo apague el dispositivo: Enabled -> Disabled' Yellow
        }
        else {
            try {
                $pm.AllowComputerToTurnOffDevice = 'Disabled'
                $pm | Set-NetAdapterPowerManagement -NoRestart -ErrorAction Stop
                Escribir '  [OK] Permitir que el equipo apague el dispositivo: Enabled -> Disabled' Green
                $n++
            }
            catch {
                Escribir ("  [ERROR] gestion de energia: {0}" -f $_.Exception.Message) Red
            }
        }
    }

    if (-not $DryRun -and $n -gt 0) { $reiniciar += $a.Name }
}

# --- 4. Aplicar: un solo reinicio por adaptador -----------------------------
if ($reiniciar.Count -gt 0) {
    Escribir ''
    Escribir '--- Aplicando (la red se corta unos segundos) ---' Cyan
    foreach ($nombre in $reiniciar) {
        Restart-NetAdapter -Name $nombre -ErrorAction SilentlyContinue
        Escribir "  reiniciado: $nombre" Gray
    }
    # Esperar a que el enlace vuelva a negociar antes de medirlo.
    $limite = (Get-Date).AddSeconds(30)
    do {
        Start-Sleep -Seconds 2
        $pendientes = @(Get-NetAdapter -Name $reiniciar -ErrorAction SilentlyContinue | Where-Object { $_.Status -ne 'Up' })
    } while ($pendientes.Count -gt 0 -and (Get-Date) -lt $limite)
}

# --- 5. Comprobar el enlace de cable ----------------------------------------
Escribir ''
Escribir '--- Enlace ---' Cyan
foreach ($a in $adaptadores) {
    $actual = Get-NetAdapter -Name $a.Name -ErrorAction SilentlyContinue
    if (-not $actual) { continue }
    if ($actual.Status -ne 'Up') {
        Escribir ("  [AVISO] {0}: sin enlace ({1}). Revisar cable y boca, y reiniciar el equipo." -f $actual.Name, $actual.Status) Red
        continue
    }
    $mbps = [math]::Round($actual.ReceiveLinkSpeed / 1e6)
    Escribir ("  {0}: {1}" -f $actual.Name, $actual.LinkSpeed)
    if (Es-WiFi $actual) { continue }

    $max = Velocidad-Maxima $actual.Name
    if ($mbps -le 100 -and $max -ge 1000) {
        Escribir ("  [AVISO] la tarjeta admite {0} Mbps pero enlaza a {1} Mbps." -f $max, $mbps) Red
        Escribir '          Gigabit necesita los 4 pares del cable: con 2 solo negocia 100 Mbps.' Yellow
        Escribir '          1) Cambiar el cable (Cat5e o superior) y probar otra boca del router o switch.' Yellow
        Escribir '          2) Si con otro cable sigue igual, el conector de la placa esta mal:' Yellow
        Escribir '             tarjeta PCIe o adaptador USB 3.0 gigabit.' Yellow
    }
}

Escribir ''
Escribir '=== Terminado. Reinicia el equipo para aplicarlo todo. ===' Cyan
