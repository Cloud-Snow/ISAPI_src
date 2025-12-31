using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.98.0")]
internal class UpdateOOTBSchema_PhoneNameSocDistance : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update name of phone number managed property from PhoneNumberNoDelimiters to PhoneNumber, make FirstName sortable and increase maxresultsize for FirstLevelColleagues, FirstLevelMutualFollowings and SecondLevelColleagues and set KeepDuplicates flag for SocialTagTextUrl";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455708u, string.Format(CultureInfo.InvariantCulture, "UpdateOOTBSchema_PhoneNameSocDistance in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpdatePhoneNumberTransformAction);
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty(593);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("FirstName");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("FirstLevelColleagues");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("FirstLevelMutualFollowings");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("SecondLevelColleagues");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("SocialTagTextUrl");
	}
}
