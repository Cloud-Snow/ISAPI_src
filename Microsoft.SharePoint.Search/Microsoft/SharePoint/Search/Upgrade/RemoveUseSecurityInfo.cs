using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.194.0")]
internal class RemoveUseSecurityInfo : SPSearchDatabaseAction
{
	public override string Description => "Remove UseSecurityInfo columns";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474467u, string.Format(CultureInfo.InvariantCulture, "Remove UseSecurityInfo columns '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchGathererSqlScripts.RemoveUseSecurityIfno);
	}
}
