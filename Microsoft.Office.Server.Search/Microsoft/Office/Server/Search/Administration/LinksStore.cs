using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LinksStore
{
	private SearchServiceApplication application;

	private Guid id;

	private string name;

	public Guid Id => id;

	internal SearchServiceApplication SearchApplication => application;

	public string Name => name;

	public SearchLinksDatabase Database
	{
		get
		{
			return (SearchLinksDatabase)application.Farm.GetObject(id);
		}
		set
		{
			SearchLinksDatabase database = Database;
			if (database != null)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateDatabaseMove(SearchApplication, database, value);
			}
			application.LinksStores.UpdateLinksStoreId(id, value.Id, Name);
			id = value.Id;
		}
	}

	public string DatabaseConnectionString => Database.DatabaseConnectionString;

	internal LinksStore(SearchServiceApplication application, Microsoft.Office.Server.Search.Administration.SearchApi.LinksStoreInfo source)
	{
		this.application = application;
		Refresh(source);
	}

	internal void Refresh(Microsoft.Office.Server.Search.Administration.SearchApi.LinksStoreInfo source)
	{
		id = source.id;
		name = source.name;
	}

	public void Delete()
	{
		Delete(deleteData: true);
	}

	internal void Delete(bool deleteData, bool validateEmpty = true)
	{
		if (validateEmpty && Microsoft.Office.Server.Search.Query.QueryLogUtility.IsQLogPartitionInUse(application, Id))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LinksStoreIsInUseByQLog), new object[2] { Name, Id }));
		}
		if (validateEmpty && Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi.IsSearchAnalyticsPartitionInUse(application, Id))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LinksStoreIsInUseBySearchAnalytics), new object[2] { Name, Id }));
		}
		application.SettingsSearchApi.DeleteLinksStore(Id);
		SearchLinksDatabase searchLinksDatabase = Database;
		if (searchLinksDatabase != null)
		{
			bool flag = false;
			while (!flag)
			{
				try
				{
					if (deleteData)
					{
						searchLinksDatabase.Unprovision();
					}
					searchLinksDatabase.Delete();
					flag = true;
				}
				catch (SPUpdatedConcurrencyException)
				{
					searchLinksDatabase = (SearchLinksDatabase)searchLinksDatabase.Clone();
				}
				catch (SPDeletedConcurrencyException)
				{
					flag = true;
				}
			}
		}
		application.LinksStores.ForceRefresh();
	}
}
