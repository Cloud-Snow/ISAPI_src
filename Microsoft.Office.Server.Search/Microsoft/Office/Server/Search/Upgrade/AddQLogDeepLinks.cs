using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.10.0")]
internal class AddQLogDeepLinks : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Adding deep links into query logging";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466497u, string.Format(CultureInfo.InvariantCulture, "Adding deep links into query logging in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.AddQLogDeepLinks);
	}
}
