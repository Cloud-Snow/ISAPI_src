using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.171.0")]
internal class UpdateSessionOwnerIndex : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "UpdateSessionOwnerIndex";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457627u, string.Format(CultureInfo.InvariantCulture, "UpdateSessionOwnerIndex in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateSessionOwnerIndex);
	}
}
