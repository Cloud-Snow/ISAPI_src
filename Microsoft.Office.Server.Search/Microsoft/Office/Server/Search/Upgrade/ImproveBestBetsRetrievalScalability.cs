using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.19.0")]
internal class ImproveBestBetsRetrievalScalability : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Improve scalability of best bets retrieval.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4772485u, string.Format(CultureInfo.InvariantCulture, "{0} on database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.ImproveBestbetsRetrievalScalability);
	}
}
