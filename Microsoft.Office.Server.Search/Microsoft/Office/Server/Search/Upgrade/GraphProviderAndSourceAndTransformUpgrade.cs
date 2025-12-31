using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.16.0")]
internal class GraphProviderAndSourceAndTransformUpgrade : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Provisions search provider, result source, and transform for graph.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4588251u, string.Format(CultureInfo.InvariantCulture, "Provision federated sources, transforms and intents for video in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.GetGraphOobDataProvisioningScript());
	}
}
