using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.171.0")]
internal class UpgradeImageCreateDateProperty : SPSearchDatabaseAction
{
	public override string Description => "Upgrade ImageCreateDate";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474444u, string.Format(CultureInfo.InvariantCulture, "UpgradeImageCreateDateProperty changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.UpgradeImageCreateDateProperty);
	}
}
