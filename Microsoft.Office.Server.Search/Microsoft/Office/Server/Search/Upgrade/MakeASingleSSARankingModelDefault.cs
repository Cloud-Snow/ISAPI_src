using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.214.0")]
internal class MakeASingleSSARankingModelDefault : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Make a single SSA ranking model default";

	public override void Upgrade()
	{
		base.Log.DebugTag(2483981u, string.Format(CultureInfo.InvariantCulture, "MakeASingleSSARankingModelDefault in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.RelevanceSqlScripts.MakeASingleSSARankingModelDefault);
	}
}
