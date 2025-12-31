using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrawlStore
{
	private SearchServiceApplication application;

	private Guid id;

	private string name;

	public Guid Id => id;

	internal SearchServiceApplication SearchApplication => application;

	public string Name => name;

	public SearchGathererDatabase Database
	{
		get
		{
			return (SearchGathererDatabase)application.Farm.GetObject(id);
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
			SearchGathererDatabase database = Database;
			if (database != null)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateDatabaseMove(SearchApplication, database, value);
			}
			application.CrawlStores.UpdateCrawlStoreId(id, value.Id, Name);
			id = value.Id;
		}
	}

	public string DatabaseConnectionString => Database.DatabaseConnectionString;

	internal CrawlStore(SearchServiceApplication application, Microsoft.Office.Server.Search.Administration.SearchApi.CrawlStoreInfo source)
	{
		this.application = application;
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(this.application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		Refresh(source);
	}

	internal void Refresh(Microsoft.Office.Server.Search.Administration.SearchApi.CrawlStoreInfo source)
	{
		id = source.id;
		name = source.name;
	}

	public void Delete()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Delete(deleteData: true);
	}

	internal void Delete(bool deleteData)
	{
		application.SettingsSearchApi.DeleteCrawlStore(Id);
		SearchGathererDatabase searchGathererDatabase = Database;
		if (searchGathererDatabase != null)
		{
			bool flag = false;
			while (!flag)
			{
				try
				{
					if (deleteData)
					{
						searchGathererDatabase.Unprovision();
					}
					searchGathererDatabase.Delete();
					flag = true;
				}
				catch (SPUpdatedConcurrencyException)
				{
					searchGathererDatabase = (SearchGathererDatabase)searchGathererDatabase.Clone();
				}
				catch (SPDeletedConcurrencyException)
				{
					flag = true;
				}
			}
		}
		application.CrawlStores.ForceRefresh();
		Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor.RefreshCrawlDatabaseInfo(application);
	}
}
