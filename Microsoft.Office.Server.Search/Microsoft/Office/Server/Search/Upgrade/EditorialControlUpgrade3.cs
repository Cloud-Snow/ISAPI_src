using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.155.0")]
internal class EditorialControlUpgrade3 : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates result source querytransforms.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457611u, string.Format(CultureInfo.InvariantCulture, "Updates result source querytransforms in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpgradeEditorialControlVersion3());
	}
}
