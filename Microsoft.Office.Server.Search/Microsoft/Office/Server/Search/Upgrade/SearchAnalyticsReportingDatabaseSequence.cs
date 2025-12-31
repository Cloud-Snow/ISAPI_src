using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchAnalyticsReportingDatabaseAction))]
[BackwardsCompatibleSchemaVersion("15.0.3.0")]
[Guid("D5613972-5F12-49BD-967B-CD7B7BAE0770")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersion("15.0.3.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersion("15.0.3.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersion("15.0.3.0")]
[TargetSchemaVersion("15.0.4.0")]
[TargetUpgradableObject(typeof(SearchAnalyticsReportingDatabase))]
internal class SearchAnalyticsReportingDatabaseSequence : Microsoft.Office.Server.Search.Upgrade.SearchDatabaseSequence
{
	private static readonly TimeSpan TimeoutTillTimerJobStartsRunning = TimeSpan.FromMinutes(4.0);

	private static readonly TimeSpan TimeoutTillTimerJobCompletes = TimeSpan.FromMinutes(60.0);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationAnalyticsReportingDatabaseManager(base.SqlSession);

	internal override string SearchDatabaseVersionIdString => "SearchAnalyticsReportingDatabaseVersionId";

	protected override SearchServiceApplication GetSearchApp()
	{
		base.Log.DebugTag(2474513u, string.Format(CultureInfo.InvariantCulture, "Find the parent search application of this database {0}.", new object[1] { base.SearchDatabase.FullName }));
		SearchService service = SearchService.GetService(base.SearchDatabase.Farm);
		foreach (SPServiceApplication searchApplication in service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication == null)
			{
				continue;
			}
			foreach (SearchAnalyticsReportingDatabase analyticsReportingDatabase in Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationSequence.GetAnalyticsReportingDatabases(searchServiceApplication))
			{
				if (analyticsReportingDatabase.Id == base.SearchDatabase.Id)
				{
					base.Log.DebugTag(2474514u, string.Format(CultureInfo.InvariantCulture, "Found parent search application '{0}' for SearchDatabase.", new object[1] { searchServiceApplication.Name }));
					return searchServiceApplication;
				}
			}
		}
		base.Log.DebugTag(2474515u, "There's no parent search application.");
		return null;
	}

	public override void PreUpgrade()
	{
		base.Log.DebugTag(2474516u, string.Format(CultureInfo.InvariantCulture, "Executing pre-upgrade on search Analytics Reporting database '{0}'", new object[1] { base.SearchDatabase.FullName }));
		base.PreUpgrade();
	}
}
