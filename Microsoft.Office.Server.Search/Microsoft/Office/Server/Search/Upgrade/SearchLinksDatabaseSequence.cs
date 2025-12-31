using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction))]
[BackwardsCompatibleSchemaVersion("15.0.21.0")]
[Guid("94408489-B9C3-4e64-A435-FC595FDE91CD")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersion("15.0.21.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersion("15.0.21.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersion("15.0.21.0")]
[TargetSchemaVersion("15.0.22.0")]
[TargetUpgradableObject(typeof(SearchLinksDatabase))]
internal class SearchLinksDatabaseSequence : Microsoft.Office.Server.Search.Upgrade.SearchDatabaseSequence
{
	private static readonly TimeSpan TimeoutTillTimerJobStartsRunning = TimeSpan.FromMinutes(4.0);

	private static readonly TimeSpan TimeoutTillTimerJobCompletes = TimeSpan.FromMinutes(60.0);

	public bool IsPropertyStoreDatabase => false;

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationLinksDatabaseManager(base.SqlSession);

	internal override string SearchDatabaseVersionIdString => "SearchLinksDatabaseVersionId";

	protected override SearchServiceApplication GetSearchApp()
	{
		base.Log.DebugTag(2474565u, string.Format(CultureInfo.InvariantCulture, "Find the parent search application of this database {0}.", new object[1] { base.SearchDatabase.FullName }));
		SearchService service = SearchService.GetService(base.SearchDatabase.Farm);
		foreach (SPServiceApplication searchApplication in service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication == null)
			{
				continue;
			}
			foreach (SearchLinksDatabase linksDatabase in Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationSequence.GetLinksDatabases(searchServiceApplication))
			{
				if (linksDatabase.Id == base.SearchDatabase.Id)
				{
					base.Log.DebugTag(2474566u, string.Format(CultureInfo.InvariantCulture, "Found parent search application '{0}' for SearchDatabase.", new object[1] { searchServiceApplication.Name }));
					return searchServiceApplication;
				}
			}
		}
		base.Log.DebugTag(2474567u, "There's no parent search application.");
		return null;
	}

	public override void PreUpgrade()
	{
		base.Log.DebugTag(2474568u, string.Format(CultureInfo.InvariantCulture, "Executing pre-upgrade on search Links database '{0}'", new object[1] { base.SearchDatabase.FullName }));
		base.PreUpgrade();
	}
}
