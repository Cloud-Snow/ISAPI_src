using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationAction))]
[Guid("09ED8125-234E-4526-8D9B-3AE317E3499F")]
[TargetSchemaVersion("15.0.6.0")]
[TargetUpgradableObject(typeof(SearchServiceApplication))]
internal sealed class SearchServiceApplicationSequence : SPPersistedObjectSequence
{
	public SearchServiceApplication SearchApplication => base.UpgradableObject as SearchServiceApplication;

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		SearchServiceApplication searchApplication = SearchApplication;
		SearchAdminDatabase searchAdminDatabase = searchApplication.SearchAdminDatabase;
		if (searchAdminDatabase != null)
		{
			base.HierarchyManager.AddNextLevelObject(searchApplication, searchAdminDatabase);
		}
		SearchSettingsDatabase searchSettingsDatabase = searchApplication.SearchSettingsDatabase;
		if (searchSettingsDatabase != null)
		{
			base.HierarchyManager.AddNextLevelObject(searchApplication, searchSettingsDatabase);
		}
		foreach (SearchGathererDatabase crawlStoreDatabase in GetCrawlStoreDatabases(searchApplication))
		{
			base.HierarchyManager.AddNextLevelObject(searchApplication, crawlStoreDatabase);
		}
		foreach (SearchAnalyticsReportingDatabase analyticsReportingDatabase in GetAnalyticsReportingDatabases(searchApplication))
		{
			base.HierarchyManager.AddNextLevelObject(searchApplication, analyticsReportingDatabase);
		}
		foreach (SearchLinksDatabase linksDatabase in GetLinksDatabases(searchApplication))
		{
			base.HierarchyManager.AddNextLevelObject(searchApplication, linksDatabase);
		}
	}

	public override void PostUpgrade()
	{
		base.PostUpgrade();
		try
		{
			SearchApplication.SettingsSearchApi.ReportAdminComponentState(null, Guid.Empty, null, settingsInRegistry: true);
		}
		catch (SqlException)
		{
		}
	}

	internal static List<SearchGathererDatabase> GetCrawlStoreDatabases(SearchServiceApplication searchApp)
	{
		SearchGathererDatabase upgradedCrawlStoreDatabase = searchApp.UpgradedCrawlStoreDatabase;
		bool flag = false;
		List<SearchGathererDatabase> list = new List<SearchGathererDatabase>();
		if (searchApp.SearchAdminDatabase != null)
		{
			try
			{
				using SqlCommand command = new SqlCommand("SELECT CrawlStoreID FROM MSSCrawlStores");
				SqlDataReader sqlDataReader = searchApp.SearchAdminDatabase.SqlSession.ExecuteReader(command);
				try
				{
					while (sqlDataReader.Read())
					{
						Guid guid = (Guid)sqlDataReader["CrawlStoreID"];
						SearchGathererDatabase item = (SearchGathererDatabase)searchApp.Farm.GetObject(guid);
						list.Add(item);
						if (upgradedCrawlStoreDatabase != null && guid == upgradedCrawlStoreDatabase.Id)
						{
							flag = true;
						}
					}
				}
				finally
				{
					sqlDataReader.Close();
				}
			}
			catch (SqlException)
			{
			}
		}
		if (upgradedCrawlStoreDatabase != null && !flag)
		{
			list.Add(upgradedCrawlStoreDatabase);
		}
		return list;
	}

	internal static List<SearchAnalyticsReportingDatabase> GetAnalyticsReportingDatabases(SearchServiceApplication searchApp)
	{
		SearchAnalyticsReportingDatabase upgradedAnalyticsReportingStoreDatabase = searchApp.UpgradedAnalyticsReportingStoreDatabase;
		bool flag = false;
		List<SearchAnalyticsReportingDatabase> list = new List<SearchAnalyticsReportingDatabase>();
		if (searchApp.SearchAdminDatabase != null)
		{
			try
			{
				using SqlCommand command = new SqlCommand("SELECT AnalyticsReportingStoreID FROM MSSAnalyticsReportingStores");
				SqlDataReader sqlDataReader = searchApp.SearchAdminDatabase.SqlSession.ExecuteReader(command);
				try
				{
					while (sqlDataReader.Read())
					{
						Guid guid = (Guid)sqlDataReader["AnalyticsReportingStoreID"];
						SearchAnalyticsReportingDatabase item = (SearchAnalyticsReportingDatabase)searchApp.Farm.GetObject(guid);
						list.Add(item);
						if (upgradedAnalyticsReportingStoreDatabase != null && guid == upgradedAnalyticsReportingStoreDatabase.Id)
						{
							flag = true;
						}
					}
				}
				finally
				{
					sqlDataReader.Close();
				}
			}
			catch (SqlException)
			{
			}
		}
		if (upgradedAnalyticsReportingStoreDatabase != null && !flag)
		{
			list.Add(upgradedAnalyticsReportingStoreDatabase);
		}
		return list;
	}

	internal static List<SearchLinksDatabase> GetLinksDatabases(SearchServiceApplication searchApp)
	{
		SearchLinksDatabase upgradedLinksStoreDatabase = searchApp.UpgradedLinksStoreDatabase;
		bool flag = false;
		List<SearchLinksDatabase> list = new List<SearchLinksDatabase>();
		if (searchApp.SearchAdminDatabase != null)
		{
			try
			{
				using SqlCommand command = new SqlCommand("SELECT LinksStoreID FROM MSSLinksStores");
				SqlDataReader sqlDataReader = searchApp.SearchAdminDatabase.SqlSession.ExecuteReader(command);
				try
				{
					while (sqlDataReader.Read())
					{
						Guid guid = (Guid)sqlDataReader["LinksStoreID"];
						SearchLinksDatabase item = (SearchLinksDatabase)searchApp.Farm.GetObject(guid);
						list.Add(item);
						if (upgradedLinksStoreDatabase != null && guid == upgradedLinksStoreDatabase.Id)
						{
							flag = true;
						}
					}
				}
				finally
				{
					sqlDataReader.Close();
				}
			}
			catch (SqlException)
			{
			}
		}
		if (upgradedLinksStoreDatabase != null && !flag)
		{
			list.Add(upgradedLinksStoreDatabase);
		}
		return list;
	}
}
