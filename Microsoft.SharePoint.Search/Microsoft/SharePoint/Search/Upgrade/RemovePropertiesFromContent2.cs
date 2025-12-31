using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.180.0")]
internal class RemovePropertiesFromContent2 : SPSearchDatabaseAction
{
	public override string Description => "Removing some properties from content";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474453u, string.Format(CultureInfo.InvariantCulture, "RemovePropertiesFromContent2 upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.RemovePropertiesFromContent2);
	}
}
