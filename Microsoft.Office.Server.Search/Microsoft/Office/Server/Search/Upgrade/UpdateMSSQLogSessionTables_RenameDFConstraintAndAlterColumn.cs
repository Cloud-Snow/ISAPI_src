using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.125.0")]
internal class UpdateMSSQLogSessionTables_RenameDFConstraintAndAlterColumn : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Renames the default constraints and alters IsImported column.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455763u, string.Format(CultureInfo.InvariantCulture, "Renames default constraints and alters IsImported column in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateMSSQLogSessionSearchCounts_RenameDFConstraintAndAlterColumn);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateMSSQLogSessionOwners_RenameDFConstraintAndAlterColumn);
	}
}
