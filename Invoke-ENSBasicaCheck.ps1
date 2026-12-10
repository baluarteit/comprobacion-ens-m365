<#
.SYNOPSIS
    Comprobación rápida (10 controles) de Microsoft 365 frente a medidas del ENS de categoría BÁSICA.

.DESCRIPTION
    Script de SOLO LECTURA. No modifica ninguna configuración del tenant.
    Se conecta a Microsoft Graph y a Exchange Online con permisos de lectura,
    ejecuta 10 comprobaciones y genera un informe HTML y un CSV en español.

    Cada comprobación indica la medida del Real Decreto 311/2022 (anexo II) con la
    que se relaciona. El informe es una ayuda para la autoevaluación, no una
    certificación ni una auditoría.

.PARAMETER OutputPath
    Carpeta donde se guardan el informe HTML y el CSV. Por defecto, la carpeta actual.

.PARAMETER DiasInactividad
    Días sin inicio de sesión a partir de los cuales una cuenta se considera inactiva. Por defecto, 90.

.PARAMETER UserPrincipalName
    Cuenta con la que iniciar sesión (por ejemplo, lector@empresa.es). Si se indica, se usa para
    Graph y Exchange y evita que se pida el usuario varias veces.

.PARAMETER SinExchange
    No conectar a Exchange Online. Las comprobaciones de correo quedan como "No evaluado".

.EXAMPLE
    ./Invoke-ENSBasicaCheck.ps1

.EXAMPLE
    ./Invoke-ENSBasicaCheck.ps1 -OutputPath C:\Informes -DiasInactividad 60

.NOTES
    Requisitos: PowerShell 7.2 o superior, módulos Microsoft.Graph.Authentication,
    Microsoft.Graph.Users, Microsoft.Graph.Identity.SignIns,
    Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Reports,
    Microsoft.Graph.Security y ExchangeOnlineManagement.
    Rol recomendado para ejecutarlo: Lector global (Global Reader).
    Versión: 0.3.2 (probada en un tenant real de unos 650 usuarios).
    Autor: Baluarte IT. Licencia MIT. https://github.com/baluarteit/comprobacion-ens-m365
#>

[CmdletBinding()]
param(
    [string]$OutputPath = (Get-Location).Path,
    [ValidateRange(1, 3650)]
    [int]$DiasInactividad = 90,
    [switch]$SinExchange,
    [string]$UserPrincipalName
)

$ErrorActionPreference = 'Stop'

$Version = '0.3.2'
$UrlProyecto = 'https://github.com/baluarteit/comprobacion-ens-m365'
$GlobalAdminRoleTemplateId = '62e90394-69f5-4237-9190-012177145e10'

# Permisos de Microsoft Graph: todos de solo lectura.
$GraphScopes = @(
    'User.Read.All',
    'Directory.Read.All',
    'Policy.Read.All',
    'AuditLog.Read.All',
    'RoleManagement.Read.Directory',
    'Reports.Read.All',
    'SecurityEvents.Read.All',
    'Organization.Read.All'
)

$Resultados = [System.Collections.Generic.List[object]]::new()
$script:DetallesInforme = [ordered]@{}      # Id de comprobación -> lista completa de elementos afectados
$MaxEnInforme = 10            # Elementos que se citan en el informe; el resto va al CSV de detalle
$script:Usuarios = $null       # Caché de cuentas internas
$script:UsuariosSinActividad = $false

function Add-Detalle {
    param([Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Elementos)
    if ($Elementos.Count -gt 0) { $script:DetallesInforme[$Id] = $Elementos }
}

function Format-Lista {
    # Devuelve los primeros elementos y, si hay más, indica dónde está la lista completa.
    param([string[]]$Elementos, [string]$Id)
    if (-not $Elementos -or $Elementos.Count -eq 0) { return '' }
    $texto = ($Elementos | Select-Object -First $MaxEnInforme) -join ', '
    if ($Elementos.Count -gt $MaxEnInforme) {
        $texto += " y $($Elementos.Count - $MaxEnInforme) más (lista completa en detalle-$Id.csv)"
    }
    return $texto + '.'
}

function Get-UsuariosInternos {
    # Lee una sola vez las cuentas internas (miembros), con actividad de inicio de sesión si la licencia lo permite.
    if ($null -ne $script:Usuarios) { return $script:Usuarios }
    $props = 'id,userPrincipalName,displayName,accountEnabled,createdDateTime,assignedLicenses'
    try {
        $script:Usuarios = @(Get-MgUser -All -Filter "userType eq 'Member'" -Property "$props,signInActivity" -ConsistencyLevel eventual -CountVariable total)
    }
    catch {
        $script:UsuariosSinActividad = $true
        $script:Usuarios = @(Get-MgUser -All -Filter "userType eq 'Member'" -Property $props -ConsistencyLevel eventual -CountVariable total)
    }
    return $script:Usuarios
}

function Format-Fecha {
    param($Fecha)
    if ($Fecha -is [datetime]) { return $Fecha.ToString('yyyy-MM-dd') }
    return $Fecha
}

function Format-Num {
    # "1 usuario" / "3 usuarios"
    param([int]$N, [string]$Singular, [string]$Plural)
    if ($N -eq 1) { return "1 $Singular" }
    return "$N $Plural"
}

$script:TiposBuzon = $null
function Get-TipoCuenta {
    # Clasifica una cuenta como persona, buzón compartido o sala/recurso usando Exchange Online.
    param([string]$Upn)
    if ($SinExchange) { return 'Sin datos' }
    if ($null -eq $script:TiposBuzon) {
        $script:TiposBuzon = @{}
        try {
            foreach ($m in @(Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails SharedMailbox, RoomMailbox, EquipmentMailbox -Properties RecipientTypeDetails)) {
                $script:TiposBuzon[$m.UserPrincipalName.ToLowerInvariant()] = if ($m.RecipientTypeDetails -eq 'SharedMailbox') { 'Buzón compartido' } else { 'Sala o recurso' }
            }
        }
        catch { }
    }
    $k = $Upn.ToLowerInvariant()
    if ($script:TiposBuzon.ContainsKey($k)) { return $script:TiposBuzon[$k] }
    return 'Persona o servicio'
}

function Get-UltimoInicio {
    param($Usuario)
    $ultimo = $null
    if ($Usuario.PSObject.Properties['SignInActivity'] -and $Usuario.SignInActivity) {
        $ultimo = $Usuario.SignInActivity.LastSignInDateTime
        $noInt = $Usuario.SignInActivity.LastNonInteractiveSignInDateTime
        if ($noInt -and (-not $ultimo -or $noInt -gt $ultimo)) { $ultimo = $noInt }
    }
    return $ultimo
}

function Test-TieneLicencia {
    param($Usuario)
    return (@($Usuario.AssignedLicenses).Count -gt 0)
}

function Add-Resultado {
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$Medida,
        [Parameter(Mandatory)][string]$Control,
        [Parameter(Mandatory)]
        [ValidateSet('Cumple', 'Parcial', 'No cumple', 'No disponible', 'No evaluado', 'Error')]
        [string]$Estado,
        [Parameter(Mandatory)][string]$Evidencia,
        [string]$Recomendacion = ''
    )
    $Resultados.Add([pscustomobject]@{
        Id            = $Id
        Medida        = $Medida
        Control       = $Control
        Estado        = $Estado
        Evidencia     = $Evidencia
        Recomendacion = $Recomendacion
    })
}

function Get-MensajeError {
    param($ErrorRecord)
    $msg = $ErrorRecord.Exception.Message
    if ($msg -match 'Premium|P1|P2|license|licen') {
        return 'La licencia del tenant no incluye esta información (suele requerir Microsoft Entra ID P1, incluido en Business Premium).'
    }
    if ($msg -match 'Authorization_RequestDenied|Forbidden|403|Insufficient privileges') {
        return 'Permisos insuficientes. Ejecuta el script con el rol Lector global y acepta los permisos de lectura.'
    }
    return "Error al consultar: $msg"
}

function Test-Modulos {
    $necesarios = @(
        'Microsoft.Graph.Authentication',
        'Microsoft.Graph.Users',
        'Microsoft.Graph.Identity.SignIns',
        'Microsoft.Graph.Identity.DirectoryManagement',
        'Microsoft.Graph.Reports',
        'Microsoft.Graph.Security'
    )
    if (-not $SinExchange) { $necesarios += 'ExchangeOnlineManagement' }

    $faltan = @($necesarios | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if ($faltan.Count -gt 0) {
        Write-Host ''
        Write-Host 'Faltan estos módulos de PowerShell:' -ForegroundColor Yellow
        $faltan | ForEach-Object { Write-Host "  - $_" }
        Write-Host ''
        Write-Host 'Instálalos con:' -ForegroundColor Yellow
        Write-Host "  Install-Module $($faltan -join ', ') -Scope CurrentUser"
        throw 'Módulos no instalados.'
    }
}

# ---------------------------------------------------------------------------
# Comprobaciones
# ---------------------------------------------------------------------------

function Test-ValoresPredeterminadosYAccesoCondicional {
    # Devuelve un objeto con el estado de valores de seguridad predeterminados y de las
    # directivas de acceso condicional, que usan las comprobaciones 1 y 2.
    $info = [pscustomobject]@{
        SecurityDefaults = $null
        CaDisponible     = $false
        CaMfaTodos       = @()
        CaBloqueoLegacy  = @()
        CaError          = $null
    }

    $sd = Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy
    $info.SecurityDefaults = [bool]$sd.IsEnabled

    try {
        $politicas = @(Get-MgIdentityConditionalAccessPolicy -All | Where-Object { $_.State -eq 'enabled' })
        $info.CaDisponible = $true

        foreach ($p in $politicas) {
            $usuarios = @($p.Conditions.Users.IncludeUsers)
            $apps = @($p.Conditions.Applications.IncludeApplications)
            $controles = @($p.GrantControls.BuiltInControls)
            $clientes = @($p.Conditions.ClientAppTypes)

            $todosUsuarios = $usuarios -contains 'All'
            $todasApps = $apps -contains 'All'

            $pideMfa = ($controles -contains 'mfa') -or ($null -ne $p.GrantControls.AuthenticationStrength -and $null -ne $p.GrantControls.AuthenticationStrength.Id)
            if ($todosUsuarios -and $todasApps -and $pideMfa) {
                $exU = @($p.Conditions.Users.ExcludeUsers | Where-Object { $_ }).Count
                $exG = @($p.Conditions.Users.ExcludeGroups | Where-Object { $_ }).Count
                $exR = @($p.Conditions.Users.ExcludeRoles | Where-Object { $_ }).Count
                $exGA = @($p.Conditions.Users.ExcludeRoles) -contains $GlobalAdminRoleTemplateId
                $incLoc = @()
                $exLoc = @()
                if ($p.Conditions.PSObject.Properties['Locations'] -and $p.Conditions.Locations) {
                    $incLoc = @($p.Conditions.Locations.IncludeLocations | Where-Object { $_ })
                    $exLoc = @($p.Conditions.Locations.ExcludeLocations | Where-Object { $_ })
                }
                $porUbicacion = ($exLoc.Count -gt 0) -or ($incLoc.Count -gt 0 -and $incLoc -notcontains 'All')
                $info.CaMfaTodos += [pscustomobject]@{
                    Nombre       = $p.DisplayName
                    ExUsuarios   = $exU
                    ExGrupos     = $exG
                    ExRoles      = $exR
                    ExcluyeGA    = $exGA
                    PorUbicacion = $porUbicacion
                }
            }

            $bloquea = $controles -contains 'block'
            $legacy = ($clientes -contains 'exchangeActiveSync') -or ($clientes -contains 'other')
            if ($todosUsuarios -and $bloquea -and $legacy) {
                $info.CaBloqueoLegacy += $p.DisplayName
            }
        }
    }
    catch {
        $info.CaError = Get-MensajeError $_
    }
    return $info
}

function Test-01-MfaObligatorio {
    param($Politicas)
    $id = '01'; $medida = 'op.acc.6'; $control = 'MFA obligatorio para todos los usuarios'
    try {
        if ($Politicas.SecurityDefaults) {
            Add-Resultado $id $medida $control 'Cumple' 'Los valores de seguridad predeterminados están activados: exigen MFA a todos los usuarios.'
            return
        }
        if ($Politicas.CaMfaTodos.Count -gt 0) {
            $textos = foreach ($c in $Politicas.CaMfaTodos) {
                $t = "$($c.Nombre): excluye " + (Format-Num $c.ExUsuarios 'usuario' 'usuarios') + ', ' + (Format-Num $c.ExGrupos 'grupo' 'grupos') + ' y ' + (Format-Num $c.ExRoles 'rol' 'roles')
                if ($c.ExcluyeGA) { $t += ' (entre ellos, Administrador global)' }
                if ($c.PorUbicacion) { $t += '; solo se aplica fuera de las ubicaciones de confianza' }
                $t
            }
            $evidencia = 'Directivas que exigen MFA a todos los usuarios: ' + ($textos -join ' | ') + '.'
            # Basta con una directiva sin huecos: sin ubicaciones excluidas y sin roles excluidos.
            $completa = @($Politicas.CaMfaTodos | Where-Object { -not $_.PorUbicacion -and $_.ExRoles -eq 0 })
            if ($completa.Count -gt 0) {
                Add-Resultado $id $medida $control 'Cumple' $evidencia 'Comprueba que los usuarios y grupos excluidos sean solo las cuentas de emergencia y que la exclusión esté documentada.'
            }
            else {
                $recs = @()
                if (@($Politicas.CaMfaTodos | Where-Object { $_.PorUbicacion }).Count -gt 0) {
                    $recs += 'Desde las ubicaciones de confianza (normalmente la oficina) se entra sin MFA: con una contraseña robada y acceso a esa red, o un equipo comprometido dentro, no hay segundo factor. Valora exigir MFA en todas las ubicaciones o documenta el riesgo aceptado'
                }
                if (@($Politicas.CaMfaTodos | Where-Object { $_.ExRoles -gt 0 }).Count -gt 0) {
                    if (@($Politicas.CaMfaTodos | Where-Object { $_.ExcluyeGA }).Count -gt 0) {
                        $recs += 'El rol Administrador global está excluido: es la exclusión más grave. Si los administradores tienen otra directiva que les exige MFA, documéntalo; si no, quítalos de la exclusión cuanto antes'
                    }
                    else {
                        $recs += 'Hay roles de directorio excluidos: comprueba que ningún rol de administración quede sin MFA, porque son las cuentas más atacadas'
                    }
                }
                Add-Resultado $id $medida $control 'Parcial' $evidencia (($recs -join '. ') + '.')
            }
        }
        elseif ($Politicas.CaDisponible) {
            Add-Resultado $id $medida $control 'No cumple' 'Los valores de seguridad predeterminados están desactivados y ninguna directiva de acceso condicional activa exige MFA a todos los usuarios y aplicaciones.' 'Crea una directiva de acceso condicional que exija MFA a todos los usuarios (excluyendo solo las cuentas de emergencia) o activa los valores de seguridad predeterminados.'
        }
        else {
            Add-Resultado $id $medida $control 'No cumple' "Los valores de seguridad predeterminados están desactivados y no se pudo leer el acceso condicional. $($Politicas.CaError)" 'Sin licencia Entra ID P1, la forma de exigir MFA a todos es activar los valores de seguridad predeterminados (Entra ID > Propiedades > Administrar valores de seguridad predeterminados).'
        }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-02-AutenticacionHeredada {
    param($Politicas)
    $id = '02'; $medida = 'op.acc.6'; $control = 'Autenticación heredada bloqueada'
    try {
        if ($Politicas.SecurityDefaults) {
            Add-Resultado $id $medida $control 'Cumple' 'Los valores de seguridad predeterminados bloquean la autenticación heredada.'
            return
        }
        if ($Politicas.CaBloqueoLegacy.Count -gt 0) {
            Add-Resultado $id $medida $control 'Cumple' ("Directivas que bloquean la autenticación heredada: " + ($Politicas.CaBloqueoLegacy -join '; ') + '.')
            return
        }

        # Microsoft desactivó la autenticación básica en Exchange Online en 2022-2023, salvo SMTP AUTH.
        $smtp = $null
        if (-not $SinExchange) {
            try { $smtp = [bool](Get-TransportConfig).SmtpClientAuthenticationDisabled } catch { $smtp = $null }
        }
        $base = 'No hay ninguna directiva de acceso condicional que bloquee Exchange ActiveSync y "Otros clientes". Microsoft ya desactivó la autenticación básica en Exchange Online, salvo SMTP AUTH.'
        if ($smtp -eq $true) {
            Add-Resultado $id $medida $control 'Parcial' "$base SMTP AUTH está desactivado a nivel de organización." 'Crea igualmente una directiva que bloquee la autenticación heredada: cubre otros servicios y deja la medida documentada para el ENS.'
        }
        elseif ($smtp -eq $false) {
            Add-Resultado $id $medida $control 'No cumple' "$base SMTP AUTH sigue activado a nivel de organización." 'Desactiva SMTP AUTH (Set-TransportConfig -SmtpClientAuthenticationDisabled $true) y actívalo solo en los buzones que lo necesiten (impresoras, aplicaciones). Después, crea la directiva de bloqueo.'
        }
        else {
            Add-Resultado $id $medida $control 'No cumple' $base 'Crea una directiva de acceso condicional que bloquee "Exchange ActiveSync" y "Otros clientes" para todos los usuarios, o activa los valores de seguridad predeterminados.'
        }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-03-RegistroMfa {
    $id = '03'; $medida = 'op.acc.6'; $control = 'Cuentas habilitadas con MFA registrado'
    try {
        $usuarios = Get-UsuariosInternos
        $habilitadas = @{}
        foreach ($u in $usuarios) { if ($u.AccountEnabled) { $habilitadas[$u.Id] = $u } }

        $registros = @(Get-MgReportAuthenticationMethodUserRegistrationDetail -All |
            Where-Object { $_.UserType -ne 'guest' -and $habilitadas.ContainsKey($_.Id) })
        if ($registros.Count -eq 0) {
            Add-Resultado $id $medida $control 'No disponible' 'El informe de registro de métodos de autenticación no devolvió datos.'
            return
        }
        $debiles = @('mobilePhone', 'alternateMobilePhone', 'officePhone', 'email')
        $filas = foreach ($d in $registros) {
            $m = @($d.MethodsRegistered)
            $soloDebil = $d.IsMfaRegistered -and $m.Count -gt 0 -and (@($m | Where-Object { $_ -notin $debiles }).Count -eq 0)
            [pscustomobject]@{
                Usuario       = $d.UserPrincipalName
                Tipo          = Get-TipoCuenta $d.UserPrincipalName
                MfaRegistrado = [bool]$d.IsMfaRegistered
                SoloSmsOVoz   = [bool]$soloDebil
                Metodos       = ($m -join ', ')
                ConLicencia   = Test-TieneLicencia $habilitadas[$d.Id]
                UltimoInicio  = Format-Fecha (Get-UltimoInicio $habilitadas[$d.Id])
            }
        }
        $sinMfa = @($filas | Where-Object { -not $_.MfaRegistrado })
        $buzones = @($sinMfa | Where-Object { $_.Tipo -in @('Buzón compartido', 'Sala o recurso') })
        $sinMfaLic = @($sinMfa | Where-Object { $_.ConLicencia -and $_.Tipo -notin @('Buzón compartido', 'Sala o recurso') })
        $soloSms = @($filas | Where-Object { $_.SoloSmsOVoz })
        Add-Detalle $id @($sinMfa + $soloSms | Sort-Object Tipo, ConLicencia, Usuario -Descending)

        $total = $filas.Count
        $evidencia = "$($total - $sinMfa.Count) de $total cuentas habilitadas tienen MFA registrado. Sin MFA: $($sinMfa.Count), de las que $($sinMfaLic.Count) son personas o servicios con licencia, $($buzones.Count) son buzones compartidos o salas con el inicio de sesión habilitado y el resto cuentas sin licencia."
        if ($sinMfaLic.Count -gt 0) { $evidencia += ' Con licencia y sin MFA: ' + (Format-Lista @($sinMfaLic.Usuario) $id) }
        if ($soloSms.Count -gt 0) { $evidencia += " $($soloSms.Count) cuentas solo tienen SMS, llamada o correo como segundo factor." }

        if ($sinMfa.Count -eq 0 -and $soloSms.Count -eq 0) {
            Add-Resultado $id $medida $control 'Cumple' $evidencia
        }
        elseif ($sinMfaLic.Count -eq 0) {
            Add-Resultado $id $medida $control 'Parcial' $evidencia 'Las cuentas sin MFA no tienen licencia: si no se usan para iniciar sesión, deshabilítalas o bloquea su inicio de sesión. Pide a quien solo usa SMS que registre Microsoft Authenticator.'
        }
        else {
            Add-Resultado $id $medida $control 'No cumple' $evidencia 'Pide a las personas con licencia y sin MFA que lo registren en https://aka.ms/mysecurityinfo. Bloquea el inicio de sesión de los buzones compartidos (Microsoft lo recomienda) y de las cuentas sin licencia que no se usen. Las salas de Teams Rooms necesitan iniciar sesión: protégelas con acceso condicional por dispositivo o ubicación.'
        }
    }
    catch {
        $msg = Get-MensajeError $_
        $estado = if ($msg -like 'La licencia*') { 'No disponible' } else { 'Error' }
        Add-Resultado $id $medida $control $estado $msg 'Sin Entra ID P1, revisa el registro de MFA a mano en Entra ID > Métodos de autenticación > Detalles de registro de usuario.'
    }
}

function Test-04-AdministradoresGlobales {
    $id = '04'; $medida = 'op.acc.4'; $control = 'Número de administradores globales (entre 2 y 4)'
    try {
        $rol = Get-MgDirectoryRole -Filter "roleTemplateId eq '$GlobalAdminRoleTemplateId'"
        if (-not $rol) {
            Add-Resultado $id $medida $control 'Error' 'No se encontró el rol de Administrador global activado en el directorio.'
            return
        }
        $miembros = @(Get-MgDirectoryRoleMember -DirectoryRoleId $rol.Id -All)
        $nombres = $miembros | ForEach-Object {
            $p = $_.AdditionalProperties
            if ($p.ContainsKey('userPrincipalName')) { $p['userPrincipalName'] }
            elseif ($p.ContainsKey('displayName')) { $p['displayName'] }
            else { $_.Id }
        }
        $n = $miembros.Count
        $evidencia = "$n administradores globales: " + ($nombres -join ', ')
        if ($n -ge 2 -and $n -le 4) {
            Add-Resultado $id $medida $control 'Cumple' $evidencia
        }
        elseif ($n -lt 2) {
            Add-Resultado $id $medida $control 'No cumple' $evidencia 'Ten al menos dos administradores globales, uno de ellos una cuenta de emergencia protegida, para no perder el acceso al tenant.'
        }
        else {
            Add-Resultado $id $medida $control 'No cumple' $evidencia 'Reduce los administradores globales a un máximo de 4 y asigna roles con menos privilegios (Administrador de usuarios, de Exchange, etc.) según el principio de mínimo privilegio.'
        }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-05-CuentasInactivas {
    $id = '05'; $medida = 'op.acc.1'; $control = "Cuentas habilitadas sin uso en $DiasInactividad días"
    try {
        $usuarios = @(Get-UsuariosInternos | Where-Object { $_.AccountEnabled })
        if ($script:UsuariosSinActividad) {
            Add-Resultado $id $medida $control 'No disponible' 'La licencia del tenant no incluye la actividad de inicio de sesión (requiere Microsoft Entra ID P1).' 'Revisa los últimos inicios de sesión en el Centro de administración > Informes > Uso.'
            return
        }
        $limite = (Get-Date).ToUniversalTime().AddDays(-$DiasInactividad)
        $filas = foreach ($u in $usuarios) {
            $ultimo = Get-UltimoInicio $u
            $inactiva = if ($ultimo) { $ultimo -lt $limite } else { $u.CreatedDateTime -and $u.CreatedDateTime -lt $limite }
            if ($inactiva) {
                [pscustomobject]@{
                    Usuario      = $u.UserPrincipalName
                    Nombre       = $u.DisplayName
                    Tipo         = Get-TipoCuenta $u.UserPrincipalName
                    ConLicencia  = Test-TieneLicencia $u
                    UltimoInicio = if ($ultimo) { Format-Fecha $ultimo } else { 'Nunca' }
                    Creada       = Format-Fecha $u.CreatedDateTime
                }
            }
        }
        $inactivas = @($filas)
        $conLic = @($inactivas | Where-Object { $_.ConLicencia -and $_.Tipo -notin @('Buzón compartido', 'Sala o recurso') })
        $buzonesInact = @($inactivas | Where-Object { $_.Tipo -in @('Buzón compartido', 'Sala o recurso') })
        Add-Detalle $id @($inactivas | Sort-Object ConLicencia, Usuario -Descending)

        $evidencia = "$($inactivas.Count) de $($usuarios.Count) cuentas habilitadas no han iniciado sesión en $DiasInactividad días: $($conLic.Count) con licencia, $($buzonesInact.Count) buzones compartidos o salas con el inicio de sesión habilitado y el resto cuentas sin licencia."
        if ($inactivas.Count -eq 0) {
            Add-Resultado $id $medida $control 'Cumple' $evidencia
            return
        }
        $lista = if ($conLic.Count -gt 0) { @($conLic.Usuario) } else { @($inactivas.Usuario) }
        $evidencia += ' ' + (Format-Lista $lista $id)
        Add-Resultado $id $medida $control 'No cumple' $evidencia 'Deshabilita las cuentas que ya no se usan (empieza por las que tienen licencia: además ahorras costes) o documenta por qué se mantienen: buzones compartidos, cuentas de servicio o de emergencia.'
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-06-Invitados {
    $id = '06'; $medida = 'op.acc.1'; $control = 'Usuarios invitados (externos)'
    try {
        $props = 'id,userPrincipalName,mail,createdDateTime,accountEnabled'
        $sinActividad = $false
        try { $invitados = @(Get-MgUser -All -Filter "userType eq 'Guest'" -Property "$props,signInActivity" -ConsistencyLevel eventual -CountVariable total) }
        catch { $sinActividad = $true; $invitados = @(Get-MgUser -All -Filter "userType eq 'Guest'" -Property $props -ConsistencyLevel eventual -CountVariable total) }

        if ($invitados.Count -eq 0) {
            Add-Resultado $id $medida $control 'Cumple' 'No hay usuarios invitados en el tenant.'
            return
        }
        $limite = (Get-Date).ToUniversalTime().AddDays(-$DiasInactividad)
        $filas = foreach ($g in $invitados) {
            $ultimo = if ($sinActividad) { $null } else { Get-UltimoInicio $g }
            [pscustomobject]@{
                Correo       = if ($g.Mail) { $g.Mail } else { $g.UserPrincipalName }
                Creado       = Format-Fecha $g.CreatedDateTime
                UltimoInicio = if ($sinActividad) { 'No disponible' } elseif ($ultimo) { Format-Fecha $ultimo } else { 'Nunca' }
                Inactivo     = (-not $sinActividad) -and ((-not $ultimo -and $g.CreatedDateTime -lt $limite) -or ($ultimo -and $ultimo -lt $limite))
            }
        }
        $filas = @($filas)
        $inactivos = @($filas | Where-Object { $_.Inactivo })
        Add-Detalle $id @($filas | Sort-Object Inactivo, Creado -Descending)

        if ($sinActividad) {
            $evidencia = "$($filas.Count) invitados. Sin licencia Entra ID P1 no se puede saber cuáles siguen usando su acceso."
        }
        else {
            $evidencia = "$($filas.Count) invitados; $($inactivos.Count) no han iniciado sesión en $DiasInactividad días."
            if ($inactivos.Count -gt 0) { $evidencia += ' ' + (Format-Lista @($inactivos.Correo) $id) }
        }
        $estado = if ($inactivos.Count -eq 0 -and -not $sinActividad) { 'Cumple' } else { 'Parcial' }
        Add-Resultado $id $medida $control $estado $evidencia 'Elimina los invitados que no usan su acceso y programa una revisión periódica (las revisiones de acceso de Entra ID lo automatizan). El ENS pide que cada acceso esté identificado y justificado.'
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-07-RegistroAuditoria {
    $id = '07'; $medida = 'op.exp.8'; $control = 'Registro de auditoría unificado activado'
    if ($SinExchange) { Add-Resultado $id $medida $control 'No evaluado' 'Se ejecutó con -SinExchange.'; return }
    try {
        $cfg = Get-AdminAuditLogConfig
        if ($cfg.UnifiedAuditLogIngestionEnabled) {
            Add-Resultado $id $medida $control 'Cumple' 'El registro de auditoría unificado está activado (UnifiedAuditLogIngestionEnabled = True).' 'Comprueba en Microsoft Purview cuántos días conserva tu licencia los registros y si cubren el periodo que exige tu política.'
        }
        else {
            Add-Resultado $id $medida $control 'No cumple' 'El registro de auditoría unificado está desactivado.' 'Actívalo en Microsoft Purview > Auditoría > Iniciar grabación de la actividad del usuario y del administrador.'
        }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-08-ReenvioExterno {
    $id = '08'; $medida = 'mp.s.1'; $control = 'Reenvío automático de correo a dominios externos'
    if ($SinExchange) { Add-Resultado $id $medida $control 'No evaluado' 'Se ejecutó con -SinExchange.'; return }
    try {
        $politicas = @(Get-HostedOutboundSpamFilterPolicy)
        $reglas = @(Get-HostedOutboundSpamFilterRule -ErrorAction SilentlyContinue)
        $predeterminada = $politicas | Where-Object { $_.IsDefault } | Select-Object -First 1
        $predPermite = $predeterminada -and $predeterminada.AutoForwardingMode -eq 'On'

        $acotadas = foreach ($p in @($politicas | Where-Object { -not $_.IsDefault -and $_.AutoForwardingMode -eq 'On' })) {
            $r = $reglas | Where-Object { $_.HostedOutboundSpamFilterPolicy -eq $p.Name } | Select-Object -First 1
            $ambito = @()
            if ($r) {
                if ($r.From) { $ambito += Format-Num @($r.From).Count 'usuario' 'usuarios' }
                if ($r.FromMemberOf) { $ambito += Format-Num @($r.FromMemberOf).Count 'grupo' 'grupos' }
                if ($r.SenderDomainIs) { $ambito += 'dominios: ' + (@($r.SenderDomainIs) -join ', ') }
                if ($r.State -ne 'Enabled') { $ambito += 'regla deshabilitada' }
            }
            $txt = if ($ambito.Count -gt 0) { $ambito -join ', ' } else { 'ámbito no encontrado' }
            "$($p.Name) ($txt)"
        }
        $acotadas = @($acotadas)

        $dominios = @(Get-AcceptedDomain | ForEach-Object { $_.DomainName.ToString().ToLowerInvariant() })
        $buzones = @(Get-EXOMailbox -ResultSize Unlimited -Properties ForwardingSmtpAddress, ForwardingAddress |
            Where-Object { $_.ForwardingSmtpAddress })
        $externos = @($buzones | ForEach-Object {
                $dest = $_.ForwardingSmtpAddress.ToString() -replace '^smtp:', ''
                $dom = ($dest -split '@')[-1].ToLowerInvariant()
                if ($dom -notin $dominios) { [pscustomobject]@{ Buzon = $_.UserPrincipalName; ReenviaA = $dest } }
            })
        Add-Detalle $id $externos

        $evidencia = if ($predPermite) { 'La directiva de correo saliente predeterminada PERMITE el reenvío automático a todos.' } else { 'La directiva predeterminada no permite el reenvío automático externo.' }
        if ($acotadas.Count -gt 0) { $evidencia += ' Directivas personalizadas que lo permiten: ' + ($acotadas -join '; ') + '.' }
        $evidencia += " Buzones que reenvían fuera: $($externos.Count)."
        if ($externos.Count -gt 0) { $evidencia += ' ' + (Format-Lista @($externos | ForEach-Object { "$($_.Buzon) -> $($_.ReenviaA)" }) $id) }

        if ($predPermite) {
            Add-Resultado $id $medida $control 'No cumple' $evidencia 'Pon AutoForwardingMode en Off en la directiva predeterminada y crea una directiva aparte, limitada a quien lo necesite y documentada, para las excepciones.'
        }
        elseif ($acotadas.Count -gt 0 -or $externos.Count -gt 0) {
            Add-Resultado $id $medida $control 'Parcial' $evidencia 'El reenvío está limitado a excepciones. Documenta quién las tiene y por qué, y revisa los buzones que reenvían fuera: es una técnica habitual tras robar una cuenta.'
        }
        else {
            Add-Resultado $id $medida $control 'Cumple' $evidencia
        }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Resolve-Txt {
    # Devuelve un objeto con Ok (si se pudo consultar DNS) y Valores (registros TXT).
    param([string]$Nombre)
    if (Get-Command -Name Resolve-DnsName -ErrorAction SilentlyContinue) {
        try {
            $v = @(Resolve-DnsName -Name $Nombre -Type TXT -DnsOnly -ErrorAction Stop |
                Where-Object { $_.Type -eq 'TXT' } | ForEach-Object { $_.Strings -join '' })
            return [pscustomobject]@{ Ok = $true; Valores = $v }
        }
        catch {
            # NXDOMAIN o sin registros: la consulta funcionó, pero no hay TXT.
            return [pscustomobject]@{ Ok = $true; Valores = @() }
        }
    }
    if (Get-Command -Name nslookup -ErrorAction SilentlyContinue) {
        $salida = (& nslookup -type=TXT $Nombre 2>$null) -join "`n"
        $v = @([regex]::Matches($salida, '"([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
        return [pscustomobject]@{ Ok = $true; Valores = $v }
    }
    return [pscustomobject]@{ Ok = $false; Valores = @() }
}

function Test-09-SpfDkimDmarc {
    $id = '09'; $medida = 'mp.s.1'; $control = 'SPF, DKIM y DMARC en los dominios de correo'
    if ($SinExchange) { Add-Resultado $id $medida $control 'No evaluado' 'Se ejecutó con -SinExchange.'; return }
    try {
        $dominios = @(Get-AcceptedDomain | Where-Object { $_.DomainName -notlike '*.onmicrosoft.com' } |
            ForEach-Object { $_.DomainName.ToString() })
        if ($dominios.Count -eq 0) {
            Add-Resultado $id $medida $control 'No disponible' 'El tenant solo usa el dominio onmicrosoft.com.'
            return
        }
        $dkim = @{}
        foreach ($d in @(Get-DkimSigningConfig)) { $dkim[$d.Domain.ToString().ToLowerInvariant()] = [bool]$d.Enabled }

        $filas = @(); $sinDns = $false; $recs = [System.Collections.Generic.List[string]]::new()
        foreach ($dom in $dominios) {
            $spfTxt = Resolve-Txt $dom
            $dmarcTxt = Resolve-Txt "_dmarc.$dom"
            if (-not $spfTxt.Ok -or -not $dmarcTxt.Ok) { $sinDns = $true }

            $spf = @($spfTxt.Valores | Where-Object { $_ -like 'v=spf1*' })
            $dmarc = @($dmarcTxt.Valores | Where-Object { $_ -like 'v=DMARC1*' })
            $dkimOk = $dkim.ContainsKey($dom.ToLowerInvariant()) -and $dkim[$dom.ToLowerInvariant()]

            $spfEstado = if (-not $spfTxt.Ok) { 'no comprobado' } elseif ($spf.Count -eq 1) { 'ok' } elseif ($spf.Count -gt 1) { 'duplicado' } else { 'falta' }
            $dmarcEstado = if (-not $dmarcTxt.Ok) { 'no comprobado' } elseif ($dmarc.Count -eq 0) { 'falta' } elseif ($dmarc[0] -match 'p=(reject|quarantine)') { $Matches[1] } else { 'none' }

            if ($spfEstado -eq 'falta') { $recs.Add("publica un registro SPF en $dom (si no envía correo: v=spf1 -all)") }
            if ($spfEstado -eq 'duplicado') { $recs.Add("deja un único registro SPF en $dom") }
            if (-not $dkimOk) { $recs.Add("activa DKIM para $dom en Defender > Directivas > Autenticación de correo") }
            if ($dmarcEstado -eq 'falta') { $recs.Add("publica DMARC en $dom (si no envía correo: v=DMARC1; p=reject)") }
            if ($dmarcEstado -eq 'none') { $recs.Add("sube DMARC de p=none a quarantine o reject en $dom tras revisar los informes") }

            $filas += [pscustomobject]@{ Dominio = $dom; SPF = $spfEstado; DKIM = $(if ($dkimOk) { 'ok' } else { 'desactivado' }); DMARC = $dmarcEstado }
        }
        Add-Detalle $id $filas

        $evidencia = ($filas | ForEach-Object { "$($_.Dominio): SPF $($_.SPF), DKIM $($_.DKIM), DMARC $($_.DMARC)" }) -join ' | '
        if ($sinDns) { $evidencia += ' (No se pudo consultar DNS en este equipo; comprueba SPF y DMARC a mano.)' }
        $malos = @($filas | Where-Object { $_.SPF -in @('falta', 'duplicado') -or $_.DKIM -ne 'ok' -or $_.DMARC -in @('falta', 'none') }).Count
        $recomendacion = ''
        if ($recs.Count -gt 0) {
            $recomendacion = ($recs -join '; ') + '.'
            $recomendacion = $recomendacion.Substring(0, 1).ToUpper() + $recomendacion.Substring(1)
        }

        if ($malos -eq 0 -and -not $sinDns) { Add-Resultado $id $medida $control 'Cumple' $evidencia }
        elseif ($malos -lt $filas.Count) { Add-Resultado $id $medida $control 'Parcial' $evidencia $recomendacion }
        else { Add-Resultado $id $medida $control 'No cumple' $evidencia $recomendacion }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

function Test-10-SecureScore {
    $id = '10'; $medida = 'op.exp.2'; $control = 'Puntuación de seguridad de Microsoft (Secure Score)'
    try {
        $score = Get-MgSecuritySecureScore -Top 1 | Select-Object -First 1
        if (-not $score -or -not $score.MaxScore) {
            Add-Resultado $id $medida $control 'No disponible' 'Microsoft no devolvió puntuación de seguridad para este tenant.'
            return
        }
        $pct = [math]::Round(($score.CurrentScore / $score.MaxScore) * 100, 1)
                $es = [System.Globalization.CultureInfo]::GetCultureInfo('es-ES')
        $evidencia = 'Secure Score: {0} de {1} puntos ({2} %), fecha {3}.' -f $score.CurrentScore.ToString('N1', $es), $score.MaxScore.ToString('N0', $es), $pct.ToString('N1', $es), $score.CreatedDateTime.ToString('dd/MM/yyyy')
        if ($pct -ge 60) {
            Add-Resultado $id $medida $control 'Cumple' $evidencia 'Revisa las acciones recomendadas pendientes en Microsoft Defender > Puntuación de seguridad.'
        }
        elseif ($pct -ge 40) {
            Add-Resultado $id $medida $control 'Parcial' $evidencia 'Revisa las acciones recomendadas de mayor impacto en Microsoft Defender > Puntuación de seguridad.'
        }
        else {
            Add-Resultado $id $medida $control 'No cumple' $evidencia 'La configuración está lejos de las recomendaciones de Microsoft. Empieza por las acciones de identidad (MFA, administradores, autenticación heredada).'
        }
    }
    catch { Add-Resultado $id $medida $control 'Error' (Get-MensajeError $_) }
}

# ---------------------------------------------------------------------------
# Informe
# ---------------------------------------------------------------------------

function ConvertTo-Html-Seguro {
    param([string]$Texto)
    return [System.Net.WebUtility]::HtmlEncode($Texto)
}

function New-InformeHtml {
    param($Datos, [string]$Tenant, [string]$Dominio, [string]$Organizacion, [string]$Ruta)

    $colores = @{
        'Cumple'        = '#2E7D32'
        'Parcial'       = '#E0A100'
        'No cumple'     = '#C62828'
        'No disponible' = '#6B7280'
        'No evaluado'   = '#6B7280'
        'Error'         = '#6B7280'
    }
    $cuenta = @{}
    foreach ($e in $colores.Keys) { $cuenta[$e] = @($Datos | Where-Object { $_.Estado -eq $e }).Count }

    $filas = foreach ($r in $Datos) {
        $c = $colores[$r.Estado]
        @"
<tr>
  <td>$($r.Id)</td>
  <td><code>$(ConvertTo-Html-Seguro $r.Medida)</code></td>
  <td>$(ConvertTo-Html-Seguro $r.Control)</td>
  <td><span class="estado" style="background:$c">$(ConvertTo-Html-Seguro $r.Estado)</span></td>
  <td>$(ConvertTo-Html-Seguro $r.Evidencia)</td>
  <td>$(ConvertTo-Html-Seguro $r.Recomendacion)</td>
</tr>
"@
    }

    $fecha = Get-Date -Format 'dd/MM/yyyy HH:mm'
    $html = @"
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Comprobación ENS Básica - Microsoft 365 - $(ConvertTo-Html-Seguro $Organizacion)</title>
<style>
  body { font-family: Segoe UI, Arial, sans-serif; margin: 32px; color: #1f2933; }
  h1 { font-size: 22px; margin-bottom: 4px; }
  .meta { color: #52606d; font-size: 13px; margin-bottom: 20px; }
  .resumen { display: flex; gap: 12px; margin: 16px 0 24px; flex-wrap: wrap; }
  .caja { border-radius: 8px; padding: 10px 16px; color: #fff; font-weight: 600; }
  table { border-collapse: collapse; width: 100%; font-size: 13px; }
  th { background: #1F4E5F; color: #fff; text-align: left; padding: 8px; }
  td { border-bottom: 1px solid #e4e7eb; padding: 8px; vertical-align: top; }
  .estado { color: #fff; border-radius: 4px; padding: 2px 8px; white-space: nowrap; font-weight: 600; }
  .aviso { margin-top: 24px; font-size: 12px; color: #52606d; border-left: 3px solid #E0A387; padding-left: 10px; }
  code { background: #f1f5f9; padding: 1px 4px; border-radius: 3px; }
</style>
</head>
<body>
<h1>Comprobación de Microsoft 365 frente al ENS (categoría Básica)</h1>
<div class="meta">Organización: $(ConvertTo-Html-Seguro $Organizacion) &middot; Tenant: $(ConvertTo-Html-Seguro $Dominio) ($(ConvertTo-Html-Seguro $Tenant)) &middot; Fecha: $fecha &middot; Versión del script: $Version</div>
<div class="resumen">
  <div class="caja" style="background:#2E7D32">Cumple: $($cuenta['Cumple'])</div>
  <div class="caja" style="background:#E0A100">Parcial: $($cuenta['Parcial'])</div>
  <div class="caja" style="background:#C62828">No cumple: $($cuenta['No cumple'])</div>
  <div class="caja" style="background:#6B7280">Sin evaluar: $($cuenta['No disponible'] + $cuenta['No evaluado'] + $cuenta['Error'])</div>
</div>
<table>
<thead><tr><th>#</th><th>Medida ENS</th><th>Comprobación</th><th>Estado</th><th>Evidencia</th><th>Qué hacer</th></tr></thead>
<tbody>
$($filas -join "`n")
</tbody>
</table>
<div class="aviso">
Este informe revisa 10 configuraciones técnicas de Microsoft 365 relacionadas con medidas del anexo II del
Real Decreto 311/2022 (Esquema Nacional de Seguridad). No es una auditoría ni una certificación, y no cubre las
medidas organizativas (política de seguridad, análisis de riesgos, roles, formación) ni otros sistemas de la
empresa. Puede usarse como evidencia parcial dentro de la autoevaluación de categoría Básica (anexo III, 2.1).
El script solo lee la configuración y no ha modificado nada en el tenant. Las listas completas de cuentas y
elementos afectados están en los archivos detalle-XX.csv de esta misma carpeta.
</div>
<div class="aviso" style="border-left-color:#1F4E5F">Generado con la comprobación gratuita de <strong>Baluarte IT</strong> &middot; <a href="$UrlProyecto">$UrlProyecto</a></div>
</body>
</html>
"@
    Set-Content -Path $Ruta -Value $html -Encoding utf8
}

# ---------------------------------------------------------------------------
# Ejecución
# ---------------------------------------------------------------------------

Write-Host ''
Write-Host "Comprobación ENS Básica para Microsoft 365 - versión $Version" -ForegroundColor Cyan
Write-Host 'Este script SOLO LEE la configuración. No cambia nada en tu tenant.' -ForegroundColor Cyan
Write-Host ''

if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host 'Este script necesita PowerShell 7.2 o superior y estás usando Windows PowerShell 5.1.' -ForegroundColor Yellow
    Write-Host 'Instálalo con:  winget install --id Microsoft.PowerShell --source winget' -ForegroundColor Yellow
    Write-Host ('Después abre "PowerShell 7" desde el menú Inicio y vuelve a ejecutar el script. Más detalles en el README: ' + $UrlProyecto) -ForegroundColor Yellow
    throw 'Versión de PowerShell no compatible.'
}
if (-not (Test-Path -Path $OutputPath -PathType Container)) {
    throw "La carpeta de salida no existe: $OutputPath"
}

Test-Modulos

Write-Host 'Paso 1 de 2: inicio de sesión en Microsoft Graph.' -ForegroundColor Cyan
Write-Host '  La primera vez, Microsoft pedirá aceptar los permisos de lectura (es normal).'
Connect-MgGraph -Scopes $GraphScopes -NoWelcome
$cuenta = if ($UserPrincipalName) { $UserPrincipalName } else { (Get-MgContext).Account }
$org = Get-MgOrganization | Select-Object -First 1
$dominioPrincipal = ($org.VerifiedDomains | Where-Object { $_.IsDefault } | Select-Object -First 1).Name
$nombreOrg = $org.DisplayName
$tenantId = $org.Id

if (-not $SinExchange) {
    Write-Host "Paso 2 de 2: inicio de sesión en Exchange Online con $cuenta." -ForegroundColor Cyan
    if ($cuenta) { Connect-ExchangeOnline -UserPrincipalName $cuenta -ShowBanner:$false }
    else { Connect-ExchangeOnline -ShowBanner:$false }
}

try {
    Write-Host 'Ejecutando comprobaciones...'
    $politicas = $null
    try { $politicas = Test-ValoresPredeterminadosYAccesoCondicional }
    catch {
        $msg = Get-MensajeError $_
        Add-Resultado '01' 'op.acc.6' 'MFA obligatorio para todos los usuarios' 'Error' $msg
        Add-Resultado '02' 'op.acc.6' 'Autenticación heredada bloqueada' 'Error' $msg
    }
    if ($politicas) {
        Test-01-MfaObligatorio -Politicas $politicas
        Test-02-AutenticacionHeredada -Politicas $politicas
    }
    Test-03-RegistroMfa
    Test-04-AdministradoresGlobales
    Test-05-CuentasInactivas
    Test-06-Invitados
    Test-07-RegistroAuditoria
    Test-08-ReenvioExterno
    Test-09-SpfDkimDmarc
    Test-10-SecureScore
}
finally {
    if (-not $SinExchange) { Disconnect-ExchangeOnline -Confirm:$false | Out-Null }
    Disconnect-MgGraph | Out-Null
}

$sello = Get-Date -Format 'yyyyMMdd-HHmm'
$carpeta = Join-Path $OutputPath "Informe-ENS-M365-$sello"
New-Item -ItemType Directory -Path $carpeta -Force | Out-Null
$rutaHtml = Join-Path $carpeta 'Informe.html'
$rutaCsv = Join-Path $carpeta 'Resumen.csv'

$ordenados = $Resultados | Sort-Object Id
New-InformeHtml -Datos $ordenados -Tenant $tenantId -Dominio $dominioPrincipal -Organizacion $nombreOrg -Ruta $rutaHtml
$ordenados | Export-Csv -Path $rutaCsv -Encoding utf8BOM -Delimiter ';'
foreach ($k in $script:DetallesInforme.Keys) {
    $script:DetallesInforme[$k] | Export-Csv -Path (Join-Path $carpeta "detalle-$k.csv") -Encoding utf8BOM -Delimiter ';'
}

Write-Host ''
foreach ($r in $ordenados) {
    $color = switch ($r.Estado) { 'Cumple' { 'Green' } 'Parcial' { 'Yellow' } 'No cumple' { 'Red' } default { 'Gray' } }
    Write-Host ("{0}  {1,-9} {2,-14} {3}" -f $r.Id, $r.Medida, $r.Estado, $r.Control) -ForegroundColor $color
}
Write-Host ''
Write-Host "Informe y detalles en: $carpeta" -ForegroundColor Green
Write-Host "Abre Informe.html con el navegador. Contiene nombres de cuentas: trátalo como información interna." -ForegroundColor Green
Write-Host "Baluarte IT - novedades y kit completo de autoevaluación ENS: $UrlProyecto" -ForegroundColor Cyan
