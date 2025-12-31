using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.73.0")]
internal class ExpandSettingNameColumnSizeInThrottlingTableInSearchAdmin : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates [SettingName] column max limit in [MSSQueryThrottlingSettings] table to 440 chars.";

	public override void Upgrade()
	{
		base.Log.DebugTag(8765632u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.ExpandSettingNameColumnSizeInThrottlingRulesTable());
	}
}
