using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.110.0")]
internal class SetNonSystemOOBPropertiesToBeSystem : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Sets IsSystem attribute of some more OOB properties to prevent deletion by admins.\r\nThis change affects:\r\n5017: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-Details'\r\n5018: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-ContactInfo'\r\n5024: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-CustomProperties'\r\n5045: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-BasicInfo'\r\n5046: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-Delegation'\r\n5052: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-OrganizationMembers'\r\n5070: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Section-LanguageAndRegion'\r\n5030: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Team-Site'\r\n5037: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-FormerNames'\r\n6101: 'urn:schemas-microsoft-com:sharepoint:portal:profile:OfficeGraphEnabled'\r\n6102: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-UserType'\r\n6103: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-HideFromAddressLists'\r\n6104: 'urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-RecipientTypeDetails'\r\n";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.SetNonSystemOOBPropertiesToBeSystem);
	}
}
