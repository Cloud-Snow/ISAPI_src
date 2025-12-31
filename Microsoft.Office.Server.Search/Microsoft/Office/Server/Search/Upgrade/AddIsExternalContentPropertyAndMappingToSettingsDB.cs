using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.4.0")]
internal class AddIsExternalContentPropertyAndMappingToSettingsDB : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Add the IsExternalContent managed property and mapping to distinguish between normal SPO and externally pushed documents";

	public override void Upgrade()
	{
		base.Log.DebugTag(6651916u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		string text = "IsExternalContent";
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), text);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty(text);
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty(text);
	}
}
