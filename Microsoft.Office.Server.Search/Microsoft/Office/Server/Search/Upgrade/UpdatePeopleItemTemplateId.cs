using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.48.0")]
internal class UpdatePeopleItemTemplateId : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update Item Template Id for People Query Rules";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455631u, string.Format(CultureInfo.InvariantCulture, "Update Item Template Id for People Query Rules in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpdatePeopleItemTemplateId);
	}
}
