using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.26.0")]
internal class CreateGetManagedPropertiesExSprocWithNoDefaultArg : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create GetManagedPropertiesEx sproc with NoDefaultSchema argument.";

	public override void Upgrade()
	{
		base.Log.DebugTag(5001808u, string.Format(CultureInfo.InvariantCulture, "Create GetManagedPropertiesEx sproc with NoDefaultSchema argument in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.CreateGetManagedPropertiesExSprocWithNoDefaultArg);
	}
}
