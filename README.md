# Comprobación ENS Básica para Microsoft 365

**Script gratuito de Baluarte IT.** En unos minutos revisa 10 configuraciones de tu Microsoft 365 relacionadas con el Esquema Nacional de Seguridad (Real Decreto 311/2022) y genera un informe en español: qué cumple, qué no y qué hacer en cada caso.

- **Solo lectura.** No cambia nada en tu tenant. Puedes revisar el código: es un único archivo `.ps1`.
- **En español y con la medida del ENS** de cada comprobación (op.acc.1, op.acc.4, op.acc.6, op.exp.2, op.exp.8, mp.s.1).
- **Listas completas** de cuentas, invitados, buzones y dominios afectados, en archivos CSV.
- **Funciona sin Entra ID P1.** Lo que tu licencia no permite consultar aparece como "No disponible".

Puedes ver un [informe de ejemplo con datos ficticios](docs/ejemplo-informe.html): descárgalo y ábrelo con el navegador.

> ¿Tu empresa licita con la Administración y le piden el ENS de categoría Básica? Este script cubre solo una parte técnica. El **[Kit ENS Básica para Microsoft 365](https://baluarteit.github.io/)** de Baluarte IT añade el script Pro (35 comprobaciones, rellena la autoevaluación y genera un informe ejecutivo), la hoja de autoevaluación con las 73 medidas, 8 plantillas de documentos y la guía paso a paso.

## Antes de empezar: abre PowerShell 7

El script no funciona en Windows PowerShell 5.1 (la consola azul que trae Windows). **Todo lo que sigue se hace en PowerShell 7.**

1. Si no lo tienes, instálalo desde cualquier consola:
   ```powershell
   winget install --id Microsoft.PowerShell --source winget
   ```
2. Abre "PowerShell 7" desde el menú Inicio, o escribe `pwsh` en la consola que tengas abierta.
3. Comprueba la versión. Debe empezar por 7:
   ```powershell
   $PSVersionTable.PSVersion
   ```

## Instalación (una sola vez)

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
Set-PSRepository PSGallery -InstallationPolicy Trusted
Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Identity.SignIns, Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Reports, Microsoft.Graph.Security, ExchangeOnlineManagement -Scope CurrentUser -Force
```

`-Force` hace que todos los módulos de Graph queden en la misma versión. Si se mezclan versiones, al conectar sale el error "Could not load file or assembly".

Después, ve a la carpeta donde guardaste el script y desbloquéalo (Windows bloquea los archivos descargados):

```powershell
cd $HOME\Downloads
Unblock-File .\Invoke-ENSBasicaCheck.ps1
```

## Uso

```powershell
.\Invoke-ENSBasicaCheck.ps1
.\Invoke-ENSBasicaCheck.ps1 -UserPrincipalName lector@tuempresa.es    # indica la cuenta desde el principio
.\Invoke-ENSBasicaCheck.ps1 -OutputPath C:\Informes -DiasInactividad 60
.\Invoke-ENSBasicaCheck.ps1 -SinExchange                              # sin las comprobaciones de correo
```

Usa una cuenta con el rol **Lector global**. Te pedirá iniciar sesión dos veces, una para Microsoft Graph y otra para Exchange Online. La primera vez, Microsoft también pide aceptar los permisos de lectura: User.Read.All, Directory.Read.All, Policy.Read.All, AuditLog.Read.All, RoleManagement.Read.Directory, Reports.Read.All, SecurityEvents.Read.All y Organization.Read.All.

En Windows, el inicio de sesión usa el administrador de cuentas web (WAM). Si no ves la ventana, puede estar detrás de otras.

## Qué genera

Una carpeta `Informe-ENS-M365-AAAAMMDD-HHMM` con:

- `Informe.html`: el informe para leer o adjuntar a la autoevaluación.
- `Resumen.csv`: los 10 resultados.
- `detalle-XX.csv`: la lista completa de cuentas, invitados, buzones o dominios afectados en cada comprobación.

El informe contiene nombres de cuentas y direcciones de correo. Trátalo como información interna.

## Qué comprueba

| # | Medida ENS | Comprobación | Licencia necesaria |
|---|---|---|---|
| 01 | op.acc.6 | MFA obligatorio para todos y exclusiones de cada directiva | Cualquiera |
| 02 | op.acc.6 | Autenticación heredada bloqueada y SMTP AUTH | Cualquiera |
| 03 | op.acc.6 | Cuentas habilitadas sin MFA (separando las que tienen licencia) y cuentas que solo usan SMS | Entra ID P1 |
| 04 | op.acc.4 | Entre 2 y 4 administradores globales | Cualquiera |
| 05 | op.acc.1 | Cuentas habilitadas sin iniciar sesión en 90 días (separando las que tienen licencia) | Entra ID P1 |
| 06 | op.acc.1 | Invitados que no usan su acceso | Entra ID P1 para la actividad |
| 07 | op.exp.8 | Registro de auditoría unificado activado | Cualquiera |
| 08 | mp.s.1 | Reenvío automático externo: directiva predeterminada, excepciones y buzones que reenvían fuera | Cualquiera |
| 09 | mp.s.1 | SPF, DKIM y DMARC de cada dominio, con la corrección concreta | Cualquiera |
| 10 | op.exp.2 | Puntuación de seguridad de Microsoft (Secure Score) | Cualquiera |

Si tu licencia no incluye un dato (por ejemplo, Business Basic o Standard sin Entra ID P1), el control aparece como "No disponible" y el resto sigue funcionando.

## Errores habituales

| Síntoma | Causa | Solución |
|---|---|---|
| `Install-Module ... no pudo cargarse` | Estás en Windows PowerShell 5.1 o la directiva de ejecución lo bloquea | Abre PowerShell 7 y ejecuta `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` |
| Los módulos se instalan en `Documentos\WindowsPowerShell\Modules` | Estás en PowerShell 5.1 | Abre PowerShell 7 e instala ahí los módulos |
| "PackageManagement ... is currently in use" | Aviso de PowerShell 5.1 | Cierra la consola y abre PowerShell 7 |
| "Version X is already installed ... add -Force" | Ya tenías otra versión de algún módulo | Instala todos con `-Force` |
| `Could not load file or assembly Microsoft.Graph...` | Módulos de Graph en versiones distintas | Reinstala todos con `-Force` y abre una consola nueva |
| Pregunta "Untrusted repository" | PSGallery no es de confianza por defecto | `Set-PSRepository PSGallery -InstallationPolicy Trusted` |
| "No se puede cargar el archivo ... no está firmado digitalmente" | Windows bloquea los archivos descargados | `Unblock-File .\Invoke-ENSBasicaCheck.ps1` |
| Pide iniciar sesión varias veces | Graph y Exchange son conexiones distintas, y la primera vez se aceptan permisos | Es normal. Usa `-UserPrincipalName` para no repetir la cuenta |

## Aviso

Este informe cubre solo una parte técnica del ENS. La autoevaluación de categoría Básica (anexo III, apartado 2.1) también exige política de seguridad, roles, análisis de riesgos, Declaración de Aplicabilidad y el resto de medidas del anexo II.

## Probarlo sin tenant

`pruebas/prueba-con-datos-ficticios.ps1` simula las respuestas de Microsoft Graph y Exchange Online y genera un informe con datos inventados. Sirve para ver el resultado o para probar cambios en el script sin conectarse a nada.

## Licencia y responsabilidad

El código tiene [licencia MIT](LICENSE): puedes usarlo, modificarlo y redistribuirlo citando la autoría.

El script se ofrece tal cual, sin garantía. Revisa el código antes de ejecutarlo y usa una cuenta de solo lectura. El resultado es orientativo y no sustituye a una auditoría ni a una certificación. Baluarte IT no responde de las decisiones que se tomen a partir de él. Microsoft 365, Entra ID y Exchange Online son marcas de Microsoft. Este proyecto no está afiliado a Microsoft ni al Centro Criptológico Nacional.

## Sugerencias y errores

Abre una *issue* en este repositorio con la versión del script (sale al empezar la ejecución y en el informe) y el mensaje de error. **No pegues datos de tu tenant**: ni nombres de cuentas, ni dominios, ni el informe.
