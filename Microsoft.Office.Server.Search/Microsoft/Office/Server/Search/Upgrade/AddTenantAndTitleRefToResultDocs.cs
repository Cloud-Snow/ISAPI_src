using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.17.0")]
internal class AddTenantAndTitleRefToResultDocs : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Add tenant Id and title last update time to MSSQLogResultDocs ";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466504u, string.Format(CultureInfo.InvariantCulture, "Add tenant Id and title last update time to MSSQLogResultDocs in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.AddTenantAndTitleRefToResultDocs);
	}
}
