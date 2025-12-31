using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.13.0")]
internal class ProvisionExchangeSearchProvider : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Provision Exchange Search Provider";

	public override void Upgrade()
	{
		base.Log.DebugTag(4543952u, string.Format(CultureInfo.InvariantCulture, "{0} on database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.ProvisionExchangeSearchProvider(SqlSession);
	}
}
