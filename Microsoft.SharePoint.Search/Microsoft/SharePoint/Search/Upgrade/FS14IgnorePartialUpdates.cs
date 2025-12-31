using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.192.0")]
internal class FS14IgnorePartialUpdates : SPSearchDatabaseAction
{
	public override string Description => "FS14 Ignore Partial Updates";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474465u, string.Format(CultureInfo.InvariantCulture, "FS14IgnorePartialUpdates upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.FS14IgnorePartialUpdates + SearchGathererSqlScripts.FS14IgnorePartialUpdates);
	}
}
