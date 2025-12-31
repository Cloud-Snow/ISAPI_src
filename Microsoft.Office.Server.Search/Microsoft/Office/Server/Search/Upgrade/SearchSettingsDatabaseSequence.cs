using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction))]
[BackwardsCompatibleSchemaVersion("16.0.0.0")]
[Guid("62030EBA-9AF3-4252-A008-707F4049D0C4")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersion("16.0.0.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersion("16.0.0.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersion("16.0.0.0")]
[TargetSchemaVersion("16.0.33.0")]
[TargetUpgradableObject(typeof(SearchSettingsDatabase))]
internal class SearchSettingsDatabaseSequence : Microsoft.Office.Server.Search.Upgrade.SearchDatabaseSequence
{
	private static readonly TimeSpan TimeoutTillTimerJobStartsRunning = TimeSpan.FromMinutes(4.0);

	private static readonly TimeSpan TimeoutTillTimerJobCompletes = TimeSpan.FromMinutes(60.0);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationSearchSettingsDatabaseManager(base.SqlSession);

	internal override string SearchDatabaseVersionIdString => "SearchSettingsDatabaseVersionId";

	protected override SearchServiceApplication GetSearchApp()
	{
		base.Log.DebugTag(5793536u, string.Format(CultureInfo.InvariantCulture, "Find the parent search application of this database {0}.", new object[1] { base.SearchDatabase.FullName }));
		SearchService service = SearchService.GetService(base.SearchDatabase.Farm);
		foreach (SPServiceApplication searchApplication in service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (!(searchServiceApplication == null) && base.SearchDatabase == searchServiceApplication.SearchSettingsDatabase)
			{
				base.Log.DebugTag(5793537u, string.Format(CultureInfo.InvariantCulture, "Found parent search application '{0}' for SearchDatabase.", new object[1] { searchServiceApplication.Name }));
				return searchServiceApplication;
			}
		}
		base.Log.DebugTag(5793538u, "There's no parent search application.");
		return null;
	}

	public override void PreUpgrade()
	{
		base.Log.DebugTag(5793539u, string.Format(CultureInfo.InvariantCulture, "Executing pre-upgrade on SearchSettings database '{0}'", new object[1] { base.SearchDatabase.FullName }));
		base.PreUpgrade();
	}
}
