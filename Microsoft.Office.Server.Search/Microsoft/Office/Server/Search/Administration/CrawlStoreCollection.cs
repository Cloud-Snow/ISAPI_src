using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrawlStoreCollection : UpdatableCollection<Guid, CrawlStore>
{
	private SearchServiceApplication application;

	internal CrawlStoreCollection(SearchServiceApplication application)
	{
		this.application = application;
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(this.application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
	}

	public CrawlStore Create(SearchGathererDatabase db)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905431u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		return CreateInternal(db);
	}

	public CrawlStore Create(SPDatabaseParameters databaseParameters)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905432u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		SearchGathererDatabase db = SearchGathererDatabase.CreateInstance(application.Farm, databaseParameters);
		return CreateInternal(db);
	}

	public CrawlStore Create(string connectionString)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		SPDatabaseParameters databaseParameters = SPDatabaseParameters.FromConnectionString(connectionString, SPDatabaseParameterOptions.None);
		return Create(databaseParameters);
	}

	internal CrawlStore Register(SearchGathererDatabase db)
	{
		Guid id = application.SettingsSearchApi.RegisterCrawlStore(db);
		ForceRefresh();
		return base[id];
	}

	internal CrawlStore CreateInternal(SearchGathererDatabase db)
	{
		if (db == null)
		{
			throw new ArgumentNullException("db");
		}
		db.Provision();
		db.Update();
		db.SynchronizeAccessRules(application);
		return Register(db);
	}

	protected override void Refresh()
	{
		Dictionary<Guid, CrawlStore> dictionary = new Dictionary<Guid, CrawlStore>();
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.CrawlStoreInfo crawlStore in GetCrawlStores(application))
		{
			if (values != null && values.TryGetValue(crawlStore.id, out var value))
			{
				value.Refresh(crawlStore);
			}
			else
			{
				value = new CrawlStore(application, crawlStore);
			}
			dictionary.Add(crawlStore.id, value);
		}
		values = dictionary;
	}

	private static IEnumerable<Microsoft.Office.Server.Search.Administration.SearchApi.CrawlStoreInfo> GetCrawlStores(SearchServiceApplication application)
	{
		return application.SettingsSearchApi.GetCrawlStores();
	}

	internal void UpdateCrawlStoreId(Guid oldId, Guid newId, string newName)
	{
		application.SettingsSearchApi.UpdateCrawlStoreId(oldId, newId, newName);
		if (values.TryGetValue(oldId, out var value))
		{
			values.Remove(oldId);
			values.Add(newId, value);
		}
	}
}
