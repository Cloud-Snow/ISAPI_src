using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction))]
[BackwardsCompatibleSchemaVersion("15.0.223.0")]
[Guid("A93AE1C8-B85A-45D4-913B-7A68CEEE03B8")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleAdminComponentSchemaVersion("15.0.223.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleCrawlComponentSchemaVersion("15.0.223.0")]
[Microsoft.Office.Server.Search.Upgrade.BackwardsCompatibleQueryComponentSchemaVersion("15.0.223.0")]
[Phase(0)]
[TargetSchemaVersion("16.0.79.0")]
[TargetUpgradableObject(typeof(SearchAdminDatabase))]
internal sealed class SearchAdminDatabaseSequence : Microsoft.Office.Server.Search.Upgrade.SearchDatabaseSequence
{
	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationAdminDatabaseManager(base.SqlSession);

	internal override string SearchDatabaseVersionIdString => "SearchAdminDatabaseVersionId";

	public override void PostUpgrade()
	{
		InitializeAnalyticsReportingDB();
		base.SearchApplication.UpdateAccessRulesForDatabases();
		base.PostUpgrade();
	}

	protected override SearchServiceApplication GetSearchApp()
	{
		base.Log.DebugTag(2474510u, string.Format(CultureInfo.InvariantCulture, "Find the parent search application of this database {0}.", new object[1] { base.SearchDatabase.FullName }));
		SearchService service = SearchService.GetService(base.SearchDatabase.Farm);
		foreach (SPServiceApplication searchApplication in service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (!(searchServiceApplication == null) && searchServiceApplication.SearchAdminDatabase == base.SearchDatabase)
			{
				base.Log.DebugTag(2474511u, string.Format(CultureInfo.InvariantCulture, "Found parent search application '{0}' for SearchAdminDatabase.", new object[1] { searchServiceApplication.Name }));
				return searchServiceApplication;
			}
		}
		base.Log.DebugTag(2474512u, "There's no parent search application.");
		return null;
	}

	private void InitializeAnalyticsReportingDB()
	{
		SearchServiceApplication searchServiceApplication = base.SearchApplication;
		if (searchServiceApplication.UpgradedAnalyticsReportingStoreDatabase != null)
		{
			searchServiceApplication.AnalyticsReportingStores.Register(searchServiceApplication.UpgradedAnalyticsReportingStoreDatabase);
		}
	}

	private Role GetOldRole(string serverName)
	{
		SearchServiceInstance searchServiceInstance = GetSearchServiceInstance(serverName);
		if (searchServiceInstance != null)
		{
			return searchServiceInstance.Role;
		}
		return Role.None;
	}

	private SPFarm FarmToCopyTopologyFrom()
	{
		return SPFarm.Local;
	}

	private SearchServiceInstance GetSearchServiceInstance(string serverName)
	{
		SPFarm sPFarm = FarmToCopyTopologyFrom();
		SearchServiceInstance searchServiceInstance = null;
		if (!string.IsNullOrEmpty(serverName) && sPFarm != null)
		{
			SPServer value = sPFarm.Servers.GetValue<SPServer>(serverName);
			if (value != null)
			{
				searchServiceInstance = value.ServiceInstances.GetValue<SearchServiceInstance>();
				if (searchServiceInstance != null)
				{
					searchServiceInstance = searchServiceInstance.Clone() as SearchServiceInstance;
				}
			}
		}
		return searchServiceInstance;
	}

	private Guid GetServerId(string serverName)
	{
		SPFarm sPFarm = FarmToCopyTopologyFrom();
		SPServer sPServer = null;
		if (!string.IsNullOrEmpty(serverName) && sPFarm != null)
		{
			sPServer = sPFarm.Servers.GetValue<SPServer>(serverName);
		}
		if (sPServer == null)
		{
			return Guid.Empty;
		}
		return sPServer.Id;
	}

	private string GetIndexer()
	{
		return null;
	}

	private string GetAdminServer()
	{
		SPWebService administrationService = SPWebService.AdministrationService;
		if (administrationService != null)
		{
			foreach (SPWebServiceInstance instance in administrationService.Instances)
			{
				if (instance.Status == SPObjectStatus.Online && instance.Server != null && instance.Server.Role != SPServerRole.WebFrontEnd && instance.Server.ServiceInstances.GetValue<SearchServiceInstance>() != null)
				{
					return instance.Server.Name;
				}
			}
		}
		foreach (SPServer server in SPFarm.Local.Servers)
		{
			if (server.Role != SPServerRole.WebFrontEnd && server.ServiceInstances.GetValue<SearchServiceInstance>() != null)
			{
				return server.Name;
			}
		}
		return null;
	}
}
