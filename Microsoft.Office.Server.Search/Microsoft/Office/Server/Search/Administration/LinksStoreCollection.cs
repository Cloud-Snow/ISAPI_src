using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LinksStoreCollection : UpdatableCollection<Guid, LinksStore>
{
	private SearchServiceApplication application;

	internal LinksStoreCollection(SearchServiceApplication application)
	{
		this.application = application;
	}

	public LinksStore Create(SearchLinksDatabase db)
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905433u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		return CreateInternal(db);
	}

	public LinksStore Create(SPDatabaseParameters databaseParameters)
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905434u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		SearchLinksDatabase db = SearchLinksDatabase.CreateInstance(application.Farm, databaseParameters);
		return CreateInternal(db);
	}

	public LinksStore Create(string connectionString)
	{
		SPDatabaseParameters databaseParameters = SPDatabaseParameters.FromConnectionString(connectionString, SPDatabaseParameterOptions.None);
		return Create(databaseParameters);
	}

	internal LinksStore Register(SearchLinksDatabase db)
	{
		Guid id = application.SettingsSearchApi.RegisterLinksStore(db);
		ForceRefresh();
		return base[id];
	}

	internal LinksStore CreateInternal(SearchLinksDatabase db)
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
		Dictionary<Guid, LinksStore> dictionary = new Dictionary<Guid, LinksStore>();
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.LinksStoreInfo linkStore in GetLinkStores(application))
		{
			if (values != null && values.TryGetValue(linkStore.id, out var value))
			{
				value.Refresh(linkStore);
			}
			else
			{
				value = new LinksStore(application, linkStore);
			}
			dictionary.Add(linkStore.id, value);
		}
		values = dictionary;
	}

	private static IEnumerable<Microsoft.Office.Server.Search.Administration.SearchApi.LinksStoreInfo> GetLinkStores(SearchServiceApplication application)
	{
		return application.SettingsSearchApi.GetLinksStores();
	}

	internal void UpdateLinksStoreId(Guid oldId, Guid newId, string newName)
	{
		application.SettingsSearchApi.UpdateLinksStoreId(oldId, newId, newName);
		if (values.TryGetValue(oldId, out var value))
		{
			values.Remove(oldId);
			values.Add(newId, value);
		}
	}
}
