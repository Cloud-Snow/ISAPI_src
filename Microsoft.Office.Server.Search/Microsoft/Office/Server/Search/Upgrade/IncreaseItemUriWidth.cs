using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.4.0")]
internal class IncreaseItemUriWidth : Microsoft.Office.Server.Search.Upgrade.SearchAnalyticsReportingDatabaseAction
{
	public override string Description => "Increase the ItemUri width from 2000 to 4000 characters";

	public override void Upgrade()
	{
		base.Log.DebugTag(3184595u, string.Format(CultureInfo.InvariantCulture, "Increasing the ItemUri widths from 2000 to 4000 characters in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.SearchReportsDataIncreaseItemUriWidth);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.AnalyticsItemDataIncreaseItemUriWidth);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.RecsItemDataIncreaseItemUriWidth);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.Drop_proc_ScaleOutInsertAnalyticsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.Drop_proc_ScaleOutInsertRecsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.Drop_proc_ScaleOutInsertSearchReportsData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.DropTvpScaleOutInsertAnalyticsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.DropTvpScaleOutInsertRecsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.DropTvpScaleOutInsertSearchReportsData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.CreateTvpScaleOutInsertAnalyticsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.CreateTvpScaleOutInsertRecsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.CreateTvpScaleOutInsertSearchReportsData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.Create_proc_ScaleOutInsertAnalyticsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.Create_proc_ScaleOutInsertRecsItemData);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAnalyticsReportingSqlScripts.Create_proc_ScaleOutInsertSearchReportsData);
	}
}
