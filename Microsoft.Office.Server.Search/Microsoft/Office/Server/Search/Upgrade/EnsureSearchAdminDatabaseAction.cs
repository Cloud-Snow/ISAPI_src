using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.1.0")]
internal sealed class EnsureSearchAdminDatabaseAction : Microsoft.Office.Server.Search.Upgrade.EnsureSearchDatabaseActionBase
{
	public override void Upgrade()
	{
		if (base.SearchApplication.SearchAdminDatabase != null)
		{
			base.Log.DebugTag(2474260u, "Search Admin Database is already assigned for search service application '{0}'.", base.SearchApplication.Name);
			return;
		}
		SearchServiceApplication searchApplication = base.SearchApplication;
		SPDatabaseParameters databaseParameters = GetDatabaseParameters("Admin");
		base.Log.DebugTag(2474261u, "Registering admin database for search services application '{0}'.", searchApplication.Name);
		SearchAdminDatabase searchAdminDatabase = SearchAdminDatabase.CreateInstance(searchApplication.Farm, databaseParameters, SPDatabaseValidation.None);
		if (!searchAdminDatabase.IsEmpty())
		{
			string text = string.Format(CultureInfo.InvariantCulture, "The search administration database '{0}' on server '{1}' contains user-defined schema.  Databases must be empty before they can be used.  Delete all of the tables, stored procedures and other objects or use a different database.", new object[2]
			{
				searchAdminDatabase.Name,
				searchAdminDatabase.Server.Name
			});
			base.Log.ErrorTag(2474262u, text);
			throw new SPUpgradeException(text);
		}
		base.Log.DebugTag(2474263u, "Search admin database was registered.");
		searchAdminDatabase.NeedsUpgrade = true;
		searchAdminDatabase.Update();
		base.Log.DebugTag(2474264u, "Search admin database was tagged.");
		searchAdminDatabase.GrantDatabaseRole(SearchService.Service.ProcessIdentity.Username, "db_owner");
		searchAdminDatabase.GrantDatabaseRole(SPFarm.Local.TimerService.ProcessIdentity.Username, "db_owner");
		searchApplication.SearchAdminDatabase = searchAdminDatabase;
		searchApplication.Update();
		searchAdminDatabase.Status = SPObjectStatus.Online;
		searchAdminDatabase.Update();
	}
}
