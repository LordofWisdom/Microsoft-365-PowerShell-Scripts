# Microsoft Graph izin matrisi

Bu belge, Microsoft Graph kullanan rapor scriptlerinin istediği **delegated** izinleri ve her iznin gerekçesini listeler. Tüm izinler salt okunurdur (`*.Read*`); hiçbir script yazma izni istemez.

> **Doğrulama durumu:** İzinler Microsoft Learn'deki API sayfalarına göre seçilmiştir (Faz 5.2, 2026-12). Scriptler gerçek bir kiracıda çalıştırılmamıştır. Bir izin eksik kalırsa script, okunamayan kaynağı raporda "Okunamayan kaynak" olarak gösterir veya `1` çıkış koduyla durur; sonucu sessizce boş göstermez.

## Kimlik doğrulama

Scriptler `Connect-MgGraph -Scopes ...` ile etkileşimli oturum açar. İlk çalıştırmada Entra ID bu izinler için onay ister.

- **Kuruluş adına onay (admin consent):** Aşağıdaki izinlerin hepsi yönetici onayı gerektirir. Onay ekranındaki "Kuruluşunuz adına onay ver" kutusu işaretlenirse izin, aynı uygulamayı kullanan **tüm kullanıcılar** için geçerli olur. Varsayılan uygulama "Microsoft Graph Command Line Tools" olduğundan bu onay kiracıdaki diğer PowerShell kullanıcılarına da yansır. Gerekmedikçe kutuyu işaretlemeyin ya da aşağıdaki gibi ayrı bir uygulama kaydı kullanın.
- **Kurumun kendi uygulama kaydı:** Ortam değişkenleri ayarlanırsa tüm Graph scriptleri bu uygulama ve kiracıyla bağlanır (script parametreleri değişmez):

  ```powershell
  $env:M365_GRAPH_CLIENT_ID = '<Application (client) ID, GUID>'
  $env:M365_GRAPH_TENANT_ID = '<kiracı GUID veya contoso.onmicrosoft.com>'
  ```

  Uygulama kaydında "Mobile and desktop applications" platformu ve `http://localhost` yönlendirme adresi tanımlı olmalıdır. İzinleri yalnızca kullanacağınız scriptlere göre ekleyin. Değer geçersizse (ClientId GUID değilse) script bağlanmadan durur. Açık oturum farklı bir uygulama veya kiracıyla açılmışsa yeniden oturum açılır.
- **Uygulama kimliğiyle oturum (app-only, IP-17):** Gözetimsiz çalıştırma için iki seçenek vardır. İkisi de yalnızca Graph scriptlerini kapsar ve gerçek bir kiracıda **denenmemiştir**.

  Sertifika (`Cert:\CurrentUser\My` veya `Cert:\LocalMachine\My` içinde, özel anahtarıyla):

  ```powershell
  $env:M365_GRAPH_CLIENT_ID = '<Application (client) ID, GUID>'
  $env:M365_GRAPH_TENANT_ID = '<kiracı GUID veya contoso.onmicrosoft.com>'
  $env:M365_GRAPH_CERT_THUMBPRINT = '<sertifika parmak izi>'
  ```

  Yönetilen kimlik (Azure VM, Azure Automation vb.; kullanıcı atamalı kimlikte `M365_GRAPH_CLIENT_ID` de ayarlanır):

  ```powershell
  $env:M365_GRAPH_MANAGED_IDENTITY = '1'
  ```

  Tablodaki izinler bu durumda **application** izni olarak eklenmeli ve yönetici onayı verilmelidir. Application izni kullanıcı rolüyle sınırlanmaz; tüm kiracıyı kapsar. Uygulamayı yalnızca rapor için kullanın ve yalnızca gereken izinleri verin. Uygulamada görünmeyen izin için script uyarır, etkileşimli oturum açmaya çalışmaz. İstemci parolası (client secret) bilerek desteklenmez. Oturum yalnızca o PowerShell sürecinde kalır. Raporları `-NoPrompt -OutputDirectory <klasör>` ile çalıştırın.
- **Entra rolü:** Delegated izin, oturum açan kullanıcının rolüyle sınırlıdır. Çoğu rapor için **Global Reader** yeterlidir; istisnalar tabloda belirtilmiştir.

## Matris

"Learn" sütunu izin seçiminin dayandığı Microsoft Learn sayfasını (graph-rest-1.0) gösterir. **Daha geniş izin** sütunu, Learn'deki en düşük iznin neden yetmediğini açıklar.

| Script | İzinler | Learn | Daha geniş izin / not |
|---|---|---|---|
| 01 | `User.Read.All`, `LicenseAssignment.Read.All` | user-list, subscribedsku-list | — (Faz 5.2'de `Directory.Read.All` kaldırıldı) |
| 02 | `User.Read.All`, `AuditLog.Read.All`, `LicenseAssignment.Read.All` | user-list, subscribedsku-list | `signInActivity` için `AuditLog.Read.All` ve Entra ID P1/P2 lisansı gerekir. |
| 05 | `Group.Read.All`, `GroupMember.Read.All`, `User.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 06 | `User.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 10 | Uygulama (app-only) izni `CallRecords.Read.All` | callrecords | Yalnızca application izni vardır; delegated oturumda script durur. Sertifikalı uygulama kaydı gerekir. |
| 11 | `UserAuthenticationMethod.Read.All` (UseRegistrationReport anahtarıyla bunun yerine `AuditLog.Read.All`), `User.Read.All`, `Directory.Read.All` | authentication-list-methods, authenticationmethodsroot-list-userregistrationdetails | `Directory.Read.All`: `-PrivilegedUsersOnly` rol atamalarını ve rol atanmış grup üyelerini çözer. |
| 12 | `AuditLog.Read.All` | signin-list | Risk alanları için Entra ID P2 gerekir. |
| 13 | `User.Read.All`, `AuditLog.Read.All`, `Directory.Read.All` | user-list, user-list-memberof | `Directory.Read.All`: `memberOf` grup **ve** dizin rolü döndürür; daha dar izinlerde okunamayan türlerin adı boş gelir (Learn: "limited information"). |
| 14 | `RoleManagement.Read.Directory`, `Directory.Read.All`, `User.Read.All` | directoryrole-list-members, rbacapplication-list-roleassignmentscheduleinstances | `Directory.Read.All`: rol üyeleri kullanıcı, grup veya servis sorumlusu olabilir; adları ancak bu izinle gelir. |
| 15 | `Policy.Read.All` | conditionalaccessroot-list-policies | — (Faz 5.2'de `Directory.Read.All` kaldırıldı) |
| 22 | `LicenseAssignment.Read.All` | subscribedsku-list | — (Faz 5.2'de `Organization.Read.All` ve `Directory.Read.All` yerine) |
| 32 | `DeviceManagementManagedDevices.Read.All` | intune-devices-manageddevice-list | — (Faz 5.2'de `Directory.Read.All` kaldırıldı) |
| 33 | `DeviceManagementApps.Read.All` | intune-mam-iosmanagedappprotection-list | Faz 5.2 öncesi istenen `DeviceAppManagement.Read.All` diye bir izin yoktur; oturum açma bu nedenle başarısız olurdu. |
| 34 | `AuditLog.Read.All`, `Policy.Read.All` | signin-list | `appliedConditionalAccessPolicies` yalnızca `Policy.Read.All` (veya `Policy.Read.ConditionalAccess`) ile ve kullanıcı Global Reader, Security Reader, Security Administrator veya Conditional Access Administrator rolündeyse dolar. |
| 40 | `Policy.Read.All`, `User.Read.All` | authorizationpolicy-get, crosstenantaccesspolicyconfigurationdefault-get, user-list | — (Faz 5.2'de `Directory.Read.All` kaldırıldı). `externalIdentitiesPolicy` yalnızca beta'da olduğu için okunmaz. |
| 41 | `IdentityRiskEvent.Read.All`, `IdentityRiskyUser.Read.All`, `Policy.Read.All` | — | Bu adımda yeniden doğrulanmadı. Entra ID P2 gerekir. |
| 44 | `DeviceManagementConfiguration.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 45 | `DeviceManagementManagedDevices.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 47, 71 | `SecurityAlert.Read.All` | security-list-alerts_v2 | Faz 4.4'te doğrulandı. |
| 49 | `RoleManagement.Read.Directory`, `Directory.Read.All` | rbacapplication-list-roleassignmentscheduleinstances | `Directory.Read.All`: `$expand=principal` kullanıcı, grup ve servis sorumlusu adlarını döndürür. |
| 50 | `SecurityEvents.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 51 | `DeviceManagementManagedDevices.Read.All`, `DeviceManagementConfiguration.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 52 | `Application.Read.All` | application-list, application-list-owners | — (Faz 5.2'de `Directory.Read.All` kaldırıldı). Rapor yalnızca sahip **sayısını** kullanır; sayı daha dar izinle de doğrudur. |
| 53 | `ServiceHealth.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 54 | `Directory.Read.All`, `Organization.Read.All` | organization-list, group-list | Değiştirilmedi: kullanıcı ve grup `onPremisesSyncEnabled` sorguları için daha dar iznin yettiği doğrulanmadı. |
| 55 | `ComplianceManager.Read.All` | — | Varsayılan olarak devre dışı (`-Experimental`); uç nokta ve izin doğrulanamadı. |
| 56 | `Reports.Read.All` | reportroot-getoffice365activeuserdetail | Kullanılmayan `Analytics.Read` (yalnızca delegated) ve `User.Read.All` kaldırıldı. |
| 57 | `Reports.Read.All` | — | Bu adımda yeniden doğrulanmadı. |
| 59 | `BackupRestore-Configuration.Read.All` | backuprestoreroot-list-protectionpolicies | Faz 4.4'te doğrulandı. |
| 60 | `Application.Read.All`, `Directory.Read.All`, `DelegatedPermissionGrant.Read.All` | serviceprincipal-list, oauth2permissiongrant-list, serviceprincipal-list-approleassignments | `Directory.Read.All`: `oauth2PermissionGrants` listesinin Learn'deki en düşük izni budur. |
| 63 | `AccessReview.Read.All` | accessreviewset-list-definitions | — (Faz 5.2'de `Directory.Read.All` kaldırıldı). Rol erişim gözden geçirmeleri için kullanıcının Security Reader veya Identity Governance Administrator olması gerekir. |
| 67 | `AttackSimulation.Read.All` | — | Faz 4.4'te doğrulandı. |
| 68 | `EntitlementManagement.Read.All` | — | Faz 4.4'te doğrulandı. |
| 69 | `Group.Read.All`, `Directory.Read.All` | grouplifecyclepolicy-list | `Directory.Read.All`: `groupLifecyclePolicies` için Learn'deki tek okuma iznidir. |
| 70 | `DeviceManagementApps.Read.All` | intune-apps-mobileapp-list | Faz 5.2 öncesi istenen `DeviceAppManagement.Read.All` diye bir izin yoktur. |
| 72 | `LicenseAssignment.Read.All` | subscribedsku-list | — (Faz 5.2'de `Organization.Read.All` ve `Directory.Read.All` yerine) |
| 75 | `AuditLog.Read.All` | authenticationmethodsroot-list-userregistrationdetails | Faz 4.6'da doğrulandı. |

Exchange Online, Purview, Teams, SharePoint ve Power Platform scriptleri Graph izni değil, ilgili hizmetin yönetici rolünü kullanır. Bu scriptler bu belgenin kapsamı dışındadır.

## Bakım

`tools/analysis/Get-GraphPermissionMatrix.ps1` (çalışma alanında) scriptlerdeki izinleri ve Graph çağrılarını çıkarır. Yerel SDK metadata'sı (`Find-MgGraphCommand`) gürültülüdür; izin seçiminde Microsoft Learn esas alınmalıdır. Statik test, scriptlerin yalnızca bu belgede listelenen izinleri istediğini denetler.
