using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction))]
[BackwardsCompatibleSchemaVersion("15.0.7.0")]
[Guid("54B868C8-365D-4936-84DF-D6928E872713")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersion("15.0.7.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersion("15.0.7.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersion("15.0.7.0")]
[TargetSchemaVersion("16.0.11.0")]
[TargetUpgradableObject(typeof(SearchGathererDatabase))]
internal class SearchGathererDatabaseSequence : Microsoft.Office.Server.Search.Upgrade.SearchDatabaseSequence
{
	private static readonly TimeSpan TimeoutTillTimerJobStartsRunning = TimeSpan.FromMinutes(4.0);

	private static readonly TimeSpan TimeoutTillTimerJobCompletes = TimeSpan.FromMinutes(60.0);

	public bool IsPropertyStoreDatabase => false;

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationGathererDatabaseManager(base.SqlSession);

	internal override string SearchDatabaseVersionIdString => "SearchGathererDatabaseVersionId";

	protected override SearchServiceApplication GetSearchApp()
	{
		base.Log.DebugTag(2474561u, string.Format(CultureInfo.InvariantCulture, "Find the parent search application of this database {0}.", new object[1] { base.SearchDatabase.FullName }));
		SearchService service = SearchService.GetService(base.SearchDatabase.Farm);
		foreach (SPServiceApplication searchApplication in service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication == null)
			{
				continue;
			}
			foreach (SearchGathererDatabase crawlStoreDatabase in Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationSequence.GetCrawlStoreDatabases(searchServiceApplication))
			{
				if (crawlStoreDatabase.Id == base.SearchDatabase.Id)
				{
					base.Log.DebugTag(2474562u, string.Format(CultureInfo.InvariantCulture, "Found parent search application '{0}' for SearchDatabase.", new object[1] { searchServiceApplication.Name }));
					return searchServiceApplication;
				}
			}
		}
		base.Log.DebugTag(2474563u, "There's no parent search application.");
		return null;
	}

	public override void PreUpgrade()
	{
		base.Log.DebugTag(2474564u, string.Format(CultureInfo.InvariantCulture, "Executing pre-upgrade on search gatherer database '{0}'", new object[1] { base.SearchDatabase.FullName }));
		base.PreUpgrade();
	}
}
