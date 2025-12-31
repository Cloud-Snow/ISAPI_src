using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.26.0")]
internal class AddLanguageResourcesTables : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Add MSSLanguageResources and MSSLanguageResourceUSN Tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(8742301u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		ExecuteSql(Microsoft.Search.Upgrade.SearchSettingsSqlScripts.AddLanguageResourcesTable);
	}
}
