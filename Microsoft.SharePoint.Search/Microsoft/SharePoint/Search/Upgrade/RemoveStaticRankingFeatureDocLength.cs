using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.187.0")]
internal class RemoveStaticRankingFeatureDocLength : SPSearchDatabaseAction
{
	public override string Description => "RemoveStaticRankingFeatureDocLength";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474460u, string.Format(CultureInfo.InvariantCulture, "RemoveStaticRankingFeatureDocLength changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n\t\tdelete from [MSSStaticRankingFeatures] where Pid = 1\r\n\t\tGO\r\n\r\n\t\tupdate dbo.MSSSchemaHighLevelProps set LastGlobalProps = CURRENT_TIMESTAMP\r\n\t\tGO\r\n");
	}
}
