using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AnalyticsReportingStore
{
	private SearchServiceApplication application;

	private Guid id;

	private string name;

	public Guid Id => id;

	internal SearchServiceApplication SearchApplication => application;

	public string Name => name;

	public SearchAnalyticsReportingDatabase Database
	{
		get
		{
			return (SearchAnalyticsReportingDatabase)application.Farm.GetObject(id);
		}
		set
		{
			SearchAnalyticsReportingDatabase database = Database;
			if (database != null)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateDatabaseMove(SearchApplication, database, value);
			}
			application.AnalyticsReportingStores.UpdateAnalyticsReportingStoreId(id, value.Id, Name);
			id = value.Id;
		}
	}

	public string DatabaseConnectionString => Database.DatabaseConnectionString;

	internal AnalyticsReportingStore(SearchServiceApplication application, Microsoft.Office.Server.Search.Administration.SearchApi.AnalyticsReportingStoreInfo source)
	{
		this.application = application;
		Refresh(source);
	}

	internal void Refresh(Microsoft.Office.Server.Search.Administration.SearchApi.AnalyticsReportingStoreInfo source)
	{
		id = source.id;
		name = source.name;
	}

	public void Delete()
	{
		Delete(deleteData: true);
	}

	internal void Delete(bool deleteData)
	{
		ULS.SendTraceTag(1671626u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "AnalyticsReportingStore {0] Delete start", Id);
		application.SettingsSearchApi.DeleteAnalyticsReportingStore(Id);
		SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = Database;
		if (searchAnalyticsReportingDatabase != null)
		{
			bool flag = false;
			while (!flag)
			{
				try
				{
					application.DetachDatabase(searchAnalyticsReportingDatabase);
					flag = true;
				}
				catch (SPUpdatedConcurrencyException ex)
				{
					ULS.SendTraceTag(1708483u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "AnalyticsReportingStore.Delete - SSA.DetachDatabase SPUpdatedConcurrencyException: '{0}'.", ex.StackTrace);
					application = (SearchServiceApplication)application.Farm.GetObject(application.Id);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1708484u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsReportingStore.Delete - SSA.DetachDatabase Exception: '{0}'. {1}", ex2.Message, ex2.StackTrace);
					flag = true;
				}
			}
			bool flag2 = false;
			while (!flag2)
			{
				try
				{
					if (deleteData)
					{
						searchAnalyticsReportingDatabase.Unprovision();
					}
					searchAnalyticsReportingDatabase.Delete();
					flag2 = true;
				}
				catch (SPUpdatedConcurrencyException ex3)
				{
					ULS.SendTraceTag(1671627u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "AnalyticsReportingStore.Delete SPUpdatedConcurrencyException: '{0}'.", ex3.StackTrace);
					searchAnalyticsReportingDatabase = (SearchAnalyticsReportingDatabase)searchAnalyticsReportingDatabase.Clone();
				}
				catch (SPDeletedConcurrencyException ex4)
				{
					ULS.SendTraceTag(1671628u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "AnalyticsReportingStore.Delete SPDeletedConcurrencyException: '{0}'.", ex4.StackTrace);
					flag2 = true;
				}
				catch (Exception ex5)
				{
					ULS.SendTraceTag(1671629u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsReportingStore.Delete Exception: '{0}'. {1}", ex5.Message, ex5.StackTrace);
					flag2 = true;
				}
			}
		}
		application.AnalyticsReportingStores.ForceRefresh();
		ULS.SendTraceTag(1671630u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "AnalyticsReportingStore.Delete end");
	}
}
