using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.175.0")]
internal class ModifyMssDocSdidIndex : SPSearchDatabaseAction
{
	public override string Description => "Modify the index of the MssDocSdid";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474448u, string.Format(CultureInfo.InvariantCulture, "Modify the index of the MssDocSdid on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchMetadataDatabaseScripts.RemoveOldACEs);
		ExecuteSql(SearchMetadataDatabaseScripts.ModifyMssDocSdidIndex);
	}
}
