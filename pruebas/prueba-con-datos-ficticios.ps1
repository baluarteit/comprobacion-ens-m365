# Ejecuta el script con datos ficticios, sin conectarse a ningún tenant. Sirve para ver el informe.
function global:Get-MgContext { [pscustomobject]@{Account="lector@contoso.es"} }
function global:Get-Module { param([switch]$ListAvailable,$Name) [pscustomobject]@{Name=$Name} }
function global:Connect-MgGraph {}
function global:Disconnect-MgGraph {}
function global:Connect-ExchangeOnline {}
function global:Disconnect-ExchangeOnline {}
function global:Get-MgOrganization { [pscustomobject]@{Id='0000-tenant';DisplayName='Contoso Ficticia S.L.'; VerifiedDomains=@([pscustomobject]@{Name='contoso.es';IsDefault=$true})} }
function global:Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy { [pscustomobject]@{IsEnabled=$false} }
function global:Get-MgIdentityConditionalAccessPolicy { param([switch]$All)
  [pscustomobject]@{DisplayName='MFA todos';State='enabled';Conditions=[pscustomobject]@{Users=[pscustomobject]@{IncludeUsers=@('All');ExcludeUsers=@('x');ExcludeGroups=@();ExcludeRoles=@()};Applications=[pscustomobject]@{IncludeApplications=@('All')};ClientAppTypes=@('all')};GrantControls=[pscustomobject]@{BuiltInControls=@('mfa');AuthenticationStrength=$null}} }
$global:lic=@([pscustomobject]@{SkuId='a'})
function global:Get-MgReportAuthenticationMethodUserRegistrationDetail { param([switch]$All)
  [pscustomobject]@{Id='1';UserPrincipalName='ana@contoso.es';UserType='member';IsMfaRegistered=$true;MethodsRegistered=@('microsoftAuthenticatorPush')}
  [pscustomobject]@{Id='2';UserPrincipalName='luis@contoso.es';UserType='member';IsMfaRegistered=$false;MethodsRegistered=@()}
  [pscustomobject]@{Id='3';UserPrincipalName='eva@contoso.es';UserType='member';IsMfaRegistered=$true;MethodsRegistered=@('mobilePhone')}
  [pscustomobject]@{Id='4';UserPrincipalName='sala@contoso.es';UserType='member';IsMfaRegistered=$false;MethodsRegistered=@()}
  [pscustomobject]@{Id='5';UserPrincipalName='deshab@contoso.es';UserType='member';IsMfaRegistered=$false;MethodsRegistered=@()} }
function global:Get-MgDirectoryRole { param($Filter) [pscustomobject]@{Id='r1'} }
function global:Get-MgDirectoryRoleMember { param($DirectoryRoleId,[switch]$All)
  1..3 | % { [pscustomobject]@{Id="u$_";AdditionalProperties=@{userPrincipalName="admin$_@contoso.es"}} } }
function global:Get-MgUser { param([switch]$All,$Filter,$Property,$ConsistencyLevel,$CountVariable)
  if ($Filter -like "*Guest*") {
    [pscustomobject]@{Id='g1';UserPrincipalName='x#EXT#';Mail='x@gmail.com';CreatedDateTime=(Get-Date).AddDays(-500);SignInActivity=[pscustomobject]@{LastSignInDateTime=$null;LastNonInteractiveSignInDateTime=$null}}
    [pscustomobject]@{Id='g2';UserPrincipalName='y#EXT#';Mail='y@cliente.es';CreatedDateTime=(Get-Date).AddDays(-30);SignInActivity=[pscustomobject]@{LastSignInDateTime=(Get-Date).AddDays(-3);LastNonInteractiveSignInDateTime=$null}}; return }
  [pscustomobject]@{Id='1';UserPrincipalName='ana@contoso.es';DisplayName='Ana';AccountEnabled=$true;AssignedLicenses=$global:lic;CreatedDateTime=(Get-Date).AddDays(-900);SignInActivity=[pscustomobject]@{LastSignInDateTime=(Get-Date).AddDays(-2);LastNonInteractiveSignInDateTime=$null}}
  [pscustomobject]@{Id='2';UserPrincipalName='luis@contoso.es';DisplayName='Luis';AccountEnabled=$true;AssignedLicenses=$global:lic;CreatedDateTime=(Get-Date).AddDays(-900);SignInActivity=[pscustomobject]@{LastSignInDateTime=(Get-Date).AddDays(-200);LastNonInteractiveSignInDateTime=$null}}
  [pscustomobject]@{Id='3';UserPrincipalName='eva@contoso.es';DisplayName='Eva';AccountEnabled=$true;AssignedLicenses=$global:lic;CreatedDateTime=(Get-Date).AddDays(-900);SignInActivity=[pscustomobject]@{LastSignInDateTime=(Get-Date).AddDays(-1);LastNonInteractiveSignInDateTime=$null}}
  [pscustomobject]@{Id='4';UserPrincipalName='sala@contoso.es';DisplayName='Sala';AccountEnabled=$true;AssignedLicenses=@();CreatedDateTime=(Get-Date).AddDays(-900);SignInActivity=$null}
  [pscustomobject]@{Id='5';UserPrincipalName='deshab@contoso.es';DisplayName='Baja';AccountEnabled=$false;AssignedLicenses=@();CreatedDateTime=(Get-Date).AddDays(-900);SignInActivity=$null} }
function global:Get-AdminAuditLogConfig { [pscustomobject]@{UnifiedAuditLogIngestionEnabled=$true} }
function global:Get-TransportConfig { [pscustomobject]@{SmtpClientAuthenticationDisabled=$false} }
function global:Get-HostedOutboundSpamFilterPolicy { [pscustomobject]@{Name='Default';IsDefault=$true;AutoForwardingMode='Automatic'}; [pscustomobject]@{Name='Reenvio-Direccion';IsDefault=$false;AutoForwardingMode='On'} }
function global:Get-HostedOutboundSpamFilterRule { [pscustomobject]@{HostedOutboundSpamFilterPolicy='Reenvio-Direccion';From=@('a@contoso.es','b@contoso.es');FromMemberOf=$null;SenderDomainIs=$null;State='Enabled'} }
function global:Get-AcceptedDomain { [pscustomobject]@{DomainName='contoso.es'}; [pscustomobject]@{DomainName='contoso-olivas.com'}; [pscustomobject]@{DomainName='contoso.onmicrosoft.com'} }
function global:Get-EXOMailbox { param($ResultSize,$Properties) [pscustomobject]@{UserPrincipalName='ana@contoso.es';ForwardingSmtpAddress='smtp:ana@gmail.com';ForwardingAddress=$null}; [pscustomobject]@{UserPrincipalName='eva@contoso.es';ForwardingSmtpAddress='smtp:eva@contoso.es';ForwardingAddress=$null} }
function global:Get-DkimSigningConfig { [pscustomobject]@{Domain='contoso.es';Enabled=$true}; [pscustomobject]@{Domain='contoso-olivas.com';Enabled=$false} }
function global:Get-MgSecuritySecureScore { param($Top) [pscustomobject]@{CurrentScore=712.9;MaxScore=1263;CreatedDateTime=(Get-Date)} }
& (Join-Path (Split-Path $PSScriptRoot -Parent) "Invoke-ENSBasicaCheck.ps1") -OutputPath $PSScriptRoot
