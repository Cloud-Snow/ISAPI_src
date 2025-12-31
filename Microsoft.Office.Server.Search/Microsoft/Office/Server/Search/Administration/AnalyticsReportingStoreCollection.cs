using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AnalyticsReportingStoreCollection : UpdatableCollection<Guid, AnalyticsReportingStore>
{
	private SearchServiceApplication application;

	internal AnalyticsReportingStoreCollection(SearchServiceApplication application)
	{
		this.application = application;
	}

	public AnalyticsReportingStore Create(SearchAnalyticsReportingDatabase db)
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905428u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		return CreateInternal(db);
	}

	public AnalyticsReportingStore Create(SPDatabaseParameters databaseParameters)
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905429u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		SearchAnalyticsReportingDatabase db = SearchAnalyticsReportingDatabase.CreateInstance(application.Farm, databaseParameters);
		return CreateInternal(db);
	}

	public AnalyticsReportingStore Create(string connectionString)
	{
		SPDatabaseParameters databaseParameters = SPDatabaseParameters.FromConnectionString(connectionString, SPDatabaseParameterOptions.None);
		return Create(databaseParameters);
	}

	internal AnalyticsReportingStore Register(SearchAnalyticsReportingDatabase db)
	{
		Guid id = application.SettingsSearchApi.RegisterAnalyticsReportingStore(db);
		ForceRefresh();
		return base[id];
	}

	internal AnalyticsReportingStore CreateInternal(SearchAnalyticsReportingDatabase db)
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
		Dictionary<Guid, AnalyticsReportingStore> dictionary = new Dictionary<Guid, AnalyticsReportingStore>();
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.AnalyticsReportingStoreInfo analyticsReportingStore in GetAnalyticsReportingStores(application))
		{
			if (values != null && values.TryGetValue(analyticsReportingStore.id, out var value))
			{
				value.Refresh(analyticsReportingStore);
			}
			else
			{
				value = new AnalyticsReportingStore(application, analyticsReportingStore);
			}
			dictionary.Add(analyticsReportingStore.id, value);
		}
		values = dictionary;
	}

	private static IEnumerable<Microsoft.Office.Server.Search.Administration.SearchApi.AnalyticsReportingStoreInfo> GetAnalyticsReportingStores(SearchServiceApplication application)
	{
		return application.SettingsSearchApi.GetAnalyticsReportingStores();
	}

	internal void UpdateAnalyticsReportingStoreId(Guid oldId, Guid newId, string newName)
	{
		application.SettingsSearchApi.UpdateAnalyticsReportingStoreId(oldId, newId, newName);
		if (values.TryGetValue(oldId, out var value))
		{
			values.Remove(oldId);
			values.Add(newId, value);
		}
	}
}
