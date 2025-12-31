using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.50.0")]
internal class RefactoringUpgradeIntToBigInt : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Refactoring Upgrade Int To BigInt";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455633u, string.Format(CultureInfo.InvariantCulture, "RefactoringUpgradeIntToBigInt changes on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.RefactoringUpgradeIntToBigInt);
	}
}
