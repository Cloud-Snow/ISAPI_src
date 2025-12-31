using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class ProjectDataAnalytics : SPSimpleUsageEvent
{
	internal string DbName;

	internal string DbServerName;

	internal Guid SiteId;

	internal string SiteUrl;

	internal Guid SiteSubscriptionId2;

	internal string EntityType;

	internal string Category;

	internal string CategoryName;

	internal string Name;

	internal int Value;

	public ProjectDataAnalytics(string pDbName, string pDbServerName, Guid pSiteId, string pSiteUrl, Guid pSiteSubscriptionId2, string pEntityType, string pCategory, string pCategoryName, string pName, int pValue)
	{
		DbName = pDbName;
		DbServerName = pDbServerName;
		SiteId = pSiteId;
		SiteUrl = pSiteUrl;
		SiteSubscriptionId2 = pSiteSubscriptionId2;
		EntityType = pEntityType;
		Category = pCategory;
		CategoryName = pCategoryName;
		Name = pName;
		Value = pValue;
	}

	internal ProjectDataAnalytics()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DbName", DbName);
		dictionary.Add("DbServerName", DbServerName);
		dictionary.Add("SiteId", SiteId);
		dictionary.Add("SiteUrl", SiteUrl);
		dictionary.Add("SiteSubscriptionId2", SiteSubscriptionId2);
		dictionary.Add("EntityType", EntityType);
		dictionary.Add("Category", Category);
		dictionary.Add("CategoryName", CategoryName);
		dictionary.Add("Name", Name);
		dictionary.Add("Value", Value);
		SPSimpleUsageEventLog.WriteLog("ProjectDataAnalytics", dictionary);
	}

	public static void WriteLog(string pDbName, string pDbServerName, Guid pSiteId, string pSiteUrl, Guid pSiteSubscriptionId2, string pEntityType, string pCategory, string pCategoryName, string pName, int pValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DbName", pDbName);
		dictionary.Add("DbServerName", pDbServerName);
		dictionary.Add("SiteId", pSiteId);
		dictionary.Add("SiteUrl", pSiteUrl);
		dictionary.Add("SiteSubscriptionId2", pSiteSubscriptionId2);
		dictionary.Add("EntityType", pEntityType);
		dictionary.Add("Category", pCategory);
		dictionary.Add("CategoryName", pCategoryName);
		dictionary.Add("Name", pName);
		dictionary.Add("Value", pValue);
		SPSimpleUsageEventLog.WriteLog("ProjectDataAnalytics", dictionary);
	}
}
