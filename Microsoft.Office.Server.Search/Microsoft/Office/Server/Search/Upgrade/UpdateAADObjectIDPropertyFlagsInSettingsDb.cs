using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.23.0")]
internal class UpdateAADObjectIDPropertyFlagsInSettingsDb : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Update AADObjectID managed property to include NoWordbreaking flag";

	public override void Upgrade()
	{
		base.Log.DebugTag(8450640u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		string friendlyName = "AADObjectID";
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty(friendlyName);
	}
}
