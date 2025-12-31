using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.2.0")]
internal sealed class EnsureSearchGathererDatabaseAction : Microsoft.Office.Server.Search.Upgrade.EnsureSearchDatabaseActionBase
{
	public override void Upgrade()
	{
		if (Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationSequence.GetCrawlStoreDatabases(base.SearchApplication).Count > 0)
		{
			base.Log.DebugTag(2474265u, "Search Crawl Store Database(s) is/are already assigned for search service application '{0}'.", base.SearchApplication.Name);
			return;
		}
		SearchServiceApplication searchApplication = base.SearchApplication;
		SPDatabaseParameters databaseParameters = GetDatabaseParameters("Gatherer");
		base.Log.DebugTag(2474266u, "Registering crawl store database for search services application '{0}'.", searchApplication.Name);
		SearchGathererDatabase searchGathererDatabase = SearchGathererDatabase.CreateInstance(searchApplication.Farm, databaseParameters, SPDatabaseValidation.None);
		if (!searchGathererDatabase.IsEmpty())
		{
			string text = string.Format(CultureInfo.InvariantCulture, "The search crawl database '{0}' on server '{1}' contains user-defined schema.  Databases must be empty before they can be used.  Delete all of the tables, stored procedures and other objects or use a different database.", new object[2]
			{
				searchGathererDatabase.Name,
				searchGathererDatabase.Server.Name
			});
			base.Log.ErrorTag(2474267u, text);
			throw new SPUpgradeException(text);
		}
		base.Log.DebugTag(2474268u, "Search crawl store database was registered.");
		searchGathererDatabase.NeedsUpgrade = true;
		searchGathererDatabase.Update();
		base.Log.DebugTag(2474269u, "Search gatherer database was tagged.");
		searchGathererDatabase.GrantDatabaseRole(SearchService.Service.ProcessIdentity.Username, "db_owner");
		searchGathererDatabase.GrantDatabaseRole(SPFarm.Local.TimerService.ProcessIdentity.Username, "db_owner");
		searchApplication.UpgradedCrawlStoreDatabase = searchGathererDatabase;
		searchApplication.Update();
		searchGathererDatabase.Status = SPObjectStatus.Online;
		searchGathererDatabase.Update();
	}
}
