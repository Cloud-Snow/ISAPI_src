using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Manages the cache for the Cross List Query. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrossListQueryCache
{
	internal class SortedStringComparer : IComparer<string>
	{
		private bool ascending;

		private StringComparer stringComparer;

		public SortedStringComparer(bool ascending)
		{
			this.ascending = ascending;
			stringComparer = StringComparer.CurrentCultureIgnoreCase;
		}

		public int Compare(string a, string b)
		{
			return checked(stringComparer.Compare(a, b) * (ascending ? 1 : (-1)));
		}
	}

	private CrossListQueryInfo queryInfo;

	private SiteDataResults results;

	private string logData;

	/// <summary>Creates a <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryCache" /> object that is based on the <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryInfo" /> class specification.</summary>
	/// <param name="queryCacheInfo">The data to retrieve.</param>
	public CrossListQueryCache(CrossListQueryInfo queryCacheInfo)
	{
		queryInfo = queryCacheInfo;
		logData = "";
	}

	/// <summary>Creates a <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryCache" /> object that is based on the <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryInfo" /> class specification.</summary>
	/// <param name="queryCacheInfo">The data to retrieve.</param>
	/// <param name="logInfo">Additional information from the User Location Server (ULS) log files.</param>
	public CrossListQueryCache(CrossListQueryInfo queryCacheInfo, string logInfo)
	{
		queryInfo = queryCacheInfo;
		logData = logInfo;
	}

	/// <summary>Gets the cache data that is based on the <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryInfo" /> specification.</summary>
	/// <returns>The cache data that is based on the <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryInfo" /> specification.</returns>
	/// <param name="site">The <see cref="T:Microsoft.SharePoint.SPSite" /> object that is used to retrieve the data.</param>
	public DataTable GetSiteData(SPSite site)
	{
		SiteDataResults siteDataResults = GetSiteDataResults(site, useSpQueryOnList: false);
		return siteDataResults.Data;
	}

	public SiteDataResults GetSiteDataResults(SPSite site, bool useSpQueryOnList)
	{
		return GetSiteDataResults(site, queryInfo.WebUrl, useSpQueryOnList);
	}

	/// <summary>Gets the cache data from the specified site and from the specified <paramref name="webUrl" />.</summary>
	/// <returns>The cache data that is retrieved from the <paramref name="webUrl" /> of the SPSite object. </returns>
	/// <param name="site">The <see cref="T:Microsoft.SharePoint.SPSite" /> from which data is retrieved.</param>
	/// <param name="webUrl">The <paramref name="webUrl" /> of the web site to retrieve the data from.</param>
	public DataTable GetSiteData(SPSite site, string webUrl)
	{
		SiteDataResults siteDataResults = GetSiteDataResults(site, webUrl, useSpQueryOnList: false);
		return siteDataResults.Data;
	}

	public SiteDataResults GetSiteDataResults(SPSite site, string webUrl, bool useSpQueryOnList)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		SiteDataResults siteDataResults = null;
		if (queryInfo.UseCache && queryInfo.Query.IndexOf("<UserId/>", StringComparison.OrdinalIgnoreCase) == -1)
		{
			ICacheManager manager = CacheManagerFactory.GetManager(site);
			ICachedArea cachedArea = null;
			if (string.IsNullOrEmpty(webUrl))
			{
				cachedArea = manager.ObjectFactory.RootArea;
			}
			else
			{
				cachedArea = manager.ObjectFactory.CreateWebFromUrl(webUrl);
				if (cachedArea == null)
				{
					bool shouldDisposeWeb;
					SPWeb web = ContentByQueryWebPart.getWeb(webUrl, out shouldDisposeWeb);
					try
					{
						siteDataResults = GetSiteDataResults(web, useSpQueryOnList);
					}
					finally
					{
						if (shouldDisposeWeb)
						{
							ContentByQueryWebPart.DisposeWeb(web);
						}
					}
				}
			}
			if (siteDataResults == null)
			{
				siteDataResults = GetSiteDataResults(cachedArea, useSpQueryOnList);
			}
		}
		else if (string.IsNullOrEmpty(webUrl))
		{
			siteDataResults = GetSiteDataResults(site.RootWeb, useSpQueryOnList);
		}
		else
		{
			bool shouldDisposeWeb2;
			SPWeb web2 = ContentByQueryWebPart.getWeb(webUrl, out shouldDisposeWeb2);
			try
			{
				siteDataResults = GetSiteDataResults(web2, useSpQueryOnList);
			}
			finally
			{
				if (shouldDisposeWeb2)
				{
					ContentByQueryWebPart.DisposeWeb(web2);
				}
			}
		}
		return siteDataResults;
	}

	private SiteDataResults GetSiteDataResults(ICachedArea ca, bool useSpQueryOnList)
	{
		if (results == null)
		{
			SPSiteDataQuery sPSiteDataQuery = new SPSiteDataQuery();
			sPSiteDataQuery.Query = queryInfo.Query;
			sPSiteDataQuery.Lists = queryInfo.Lists;
			if (queryInfo.RowLimit != uint.MaxValue)
			{
				sPSiteDataQuery.RowLimit = queryInfo.RowLimit;
			}
			sPSiteDataQuery.ViewFields = queryInfo.ViewFields;
			sPSiteDataQuery.Webs = queryInfo.Webs;
			if (queryInfo.RequestThrottleOverride)
			{
				sPSiteDataQuery.QueryThrottleMode = SPQueryThrottleOption.Override;
			}
			return GetSiteDataResults(ca, null, sPSiteDataQuery, useSpQueryOnList);
		}
		return results;
	}

	/// <summary>Gets the cache data from the <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</summary>
	/// <returns>The cache data the SPWeb object retrieves from the <paramref name="web" /> parameter.</returns>
	/// <param name="web">The target <see cref="T:Microsoft.SharePoint.SPWeb" /> object to get cache data from.</param>
	public DataTable GetSiteData(SPWeb web)
	{
		SiteDataResults siteDataResults = GetSiteDataResults(web, useSpQueryOnList: false);
		return siteDataResults.Data;
	}

	public SiteDataResults GetSiteDataResults(SPWeb web, bool useSpQueryOnList)
	{
		if (results == null)
		{
			SPSiteDataQuery sPSiteDataQuery = new SPSiteDataQuery();
			sPSiteDataQuery.Query = queryInfo.Query;
			sPSiteDataQuery.Lists = queryInfo.Lists;
			if (queryInfo.RowLimit != uint.MaxValue)
			{
				sPSiteDataQuery.RowLimit = queryInfo.RowLimit;
			}
			sPSiteDataQuery.ViewFields = queryInfo.ViewFields;
			sPSiteDataQuery.Webs = queryInfo.Webs;
			if (queryInfo.RequestThrottleOverride)
			{
				sPSiteDataQuery.QueryThrottleMode = SPQueryThrottleOption.Override;
			}
			return GetSiteDataResults(web, sPSiteDataQuery, useSpQueryOnList);
		}
		return results;
	}

	private SiteDataResults GetSiteDataResults(ICachedArea cachedArea, SPWeb web, SPSiteDataQuery query, bool useSpQueryOnList)
	{
		if (results == null)
		{
			try
			{
				ULS.SendTraceTag(947288376u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "FeatureUsageEvent: CrossListQueryCache::GetSiteData() - Query: {0} Url: {1}. {2}", QueryToStringFormat(query), ContextUrl(), logData);
				if (queryInfo.UseCache && cachedArea != null)
				{
					results = cachedArea.GetCrossListQueryResults(query, SPContext.Current.Web, onlyPopulateCache: false, useSpQueryOnList, 0);
				}
				else
				{
					CommonUtilities.ConfirmNotNull(web, "web");
					results = CachedAreaUtils.GetSiteData(web, query, useSpQueryOnList);
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(947288377u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "CrossListQueryCache::GetSiteData() caught exception ({0}) for query:\n '{1}' at url: {2}. {3}", ex, QueryToStringFormat(query), ContextUrl(), logData);
				ULSEvent.eventCmsCBQCouldNotIssueQuery_ssss.Send(QueryToStringFormat(query), ex.Message, ContextUrl(), logData);
				throw;
			}
			catch (ArgumentException ex2)
			{
				ULS.SendExceptionTag(947288417u, ULSCat.msoulscat_CMS_Publishing, ex2, "CrossListQueryCache::GetSiteData() caught exception for query:\n '{0}' at url: {1}. {2}", QueryToStringFormat(query), ContextUrl(), logData);
				ULSEvent.eventCmsCBQCouldNotIssueQuery_ssss.Send(QueryToStringFormat(query), ex2.Message, ContextUrl(), logData);
				throw;
			}
			catch (InvalidOperationException ex3)
			{
				ULS.SendTraceTag(947288418u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "CrossListQueryCache::GetSiteData() caught exception ({0}) for query:\n '{1}' at url: {2}. {3}", ex3, QueryToStringFormat(query), ContextUrl(), logData);
				ULSEvent.eventCmsCBQCouldNotIssueQuery_ssss.Send(QueryToStringFormat(query), ex3.Message, ContextUrl(), logData);
				throw;
			}
			catch (FileNotFoundException ex4)
			{
				ULS.SendTraceTag(947288419u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "CrossListQueryCache::GetSiteData() caught exception ({0}) for query:\n '{1}' at url: {2}. {3}", ex4, QueryToStringFormat(query), ContextUrl(), logData);
				ULSEvent.eventCmsCBQCouldNotIssueQuery_ssss.Send(QueryToStringFormat(query), ex4.Message, ContextUrl(), logData);
				throw;
			}
			catch (SqlException ex5)
			{
				ULS.SendExceptionTag(947288420u, ULSCat.msoulscat_CMS_Publishing, ex5, "CrossListQueryCache::GetSiteData() caught exception for query:\n '{0}' at url: {1}. {2}", QueryToStringFormat(query), ContextUrl(), logData);
				ULSEvent.eventCmsCBQCouldNotIssueQuery_ssss.Send(QueryToStringFormat(query), ex5.Message, ContextUrl(), logData);
				throw;
			}
			catch (UnauthorizedAccessException ex6)
			{
				ULS.SendExceptionTag(947288421u, ULSCat.msoulscat_CMS_Publishing, ex6, "CrossListQueryCache::GetSiteData() caught exception for query:\n '{0}' at url: {1}. {2}", QueryToStringFormat(query), ContextUrl(), logData);
				ULSEvent.eventCmsCBQCouldNotIssueQuery_ssss.Send(QueryToStringFormat(query), ex6.Message, ContextUrl(), logData);
				throw;
			}
			finally
			{
				if (results == null)
				{
					DataTable dataTable = new DataTable();
					dataTable.Locale = CultureInfo.InvariantCulture;
					results = new SiteDataResults(dataTable, isPartial: true);
				}
			}
			if (queryInfo.FilterByAudience || queryInfo.GroupByAudience)
			{
				FilterContentByQueryListItemsByAudience();
			}
		}
		return results;
	}

	/// <summary>Gets the cache data by using the specified <see cref="T:Microsoft.SharePoint.SPSiteDataQuery" /> object.</summary>
	/// <returns>The cache data that is retrieved by using the specified SPSiteDataQuery object.</returns>
	/// <param name="web">The target <see cref="T:Microsoft.SharePoint.SPWeb" /> object to get cache data from.</param>
	/// <param name="query">The SPSiteDataQuery object that is used to get data.</param>
	public DataTable GetSiteData(SPWeb web, SPSiteDataQuery query)
	{
		SiteDataResults siteDataResults = GetSiteDataResults(web, query, useSpQueryOnList: false);
		return siteDataResults.Data;
	}

	public SiteDataResults GetSiteDataResults(SPWeb web, SPSiteDataQuery query, bool useSpQueryOnList)
	{
		return GetSiteDataResults(null, web, query, useSpQueryOnList);
	}

	/// <summary>Gets the current URL.</summary>
	/// <returns>The current URL.</returns>
	public static string ContextUrl()
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			return current.Web.ServerRelativeUrl;
		}
		return "";
	}

	private static string QueryToStringFormat(SPSiteDataQuery query)
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("<ViewFields>");
		stringBuilder.Append(query.ViewFields);
		stringBuilder.Append("</ViewFields>");
		stringBuilder.Append(query.Lists);
		stringBuilder.Append(query.Webs);
		if (query.RowLimit != uint.MaxValue)
		{
			stringBuilder.Append("<RowLimit>");
			stringBuilder.Append(query.RowLimit);
			stringBuilder.Append("</RowLimit>");
		}
		stringBuilder.Append("<Query>");
		stringBuilder.Append(query.Query);
		stringBuilder.Append("</Query>");
		return stringBuilder.ToString();
	}

	private void FilterContentByQueryListItemsByAudience()
	{
		if (queryInfo.GroupByAudience)
		{
			AudienceLoader audienceLoader = AudienceLoader.GetAudienceLoader();
			ArrayList userAudienceIDs = audienceLoader.GetUserAudienceIDs(needAudienceName: true);
			Hashtable hashtable = BuildItemAudienceHashs();
			SortedDictionary<string, ArrayList> sortedDictionary = new SortedDictionary<string, ArrayList>(new SortedStringComparer(queryInfo.GroupByAscending));
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			foreach (AudienceNameID item in userAudienceIDs)
			{
				ArrayList arrayList = (ArrayList)hashtable[item.AudienceID];
				if (arrayList != null)
				{
					switch (item.AudienceType)
					{
					case AudienceType.Global:
						AudienceLoader.RegisterAudienceFetchedDuringPageRequest(item.GlobalAudienceID, isMember: true);
						break;
					case AudienceType.DL:
						AudienceLoader.RegisterAudienceFetchedDuringPageRequest(item.DLDistinguishedName, isMember: true);
						break;
					case AudienceType.SharePointGroup:
						AudienceLoader.RegisterSharePointGroupFetchedDuringPageRequest(item.SharePointGroupName, isMember: true);
						break;
					}
					string key = item.AudienceName + GetAudienceNameUniqueSuffix(item);
					dictionary[key] = item.AudienceName;
					sortedDictionary.Add(key, arrayList);
				}
			}
			DataTable dataTable = results.Data.Clone();
			foreach (string key2 in sortedDictionary.Keys)
			{
				ArrayList arrayList2 = sortedDictionary[key2];
				foreach (DataRow item2 in arrayList2)
				{
					CloneDataRowForAudienceGrouping(dataTable, item2, dictionary[key2]);
				}
			}
			results.Data = dataTable;
			return;
		}
		int num = 0;
		uint num2 = queryInfo.RowLimit / 5;
		AudienceLoader audienceLoader2 = AudienceLoader.GetAudienceLoader();
		List<DataRow> list = new List<DataRow>();
		foreach (DataRow row in results.Data.Rows)
		{
			string audienceTextRepresentation = row[queryInfo.AudienceFieldId] as string;
			if (num >= num2 || !AudienceManager.IsCurrentUserInAudienceOf(audienceLoader2, audienceTextRepresentation, queryInfo.ShowUntargetedItems))
			{
				list.Add(row);
			}
			else
			{
				num = checked(num + 1);
			}
		}
		foreach (DataRow item3 in list)
		{
			item3.Delete();
		}
		results.Data.AcceptChanges();
	}

	private static void CloneDataRowForAudienceGrouping(DataTable table, DataRow row, string audienceDisplayName)
	{
		DataRow dataRow = table.Rows.Add(row.ItemArray);
		dataRow[CrossListQueryCacheConstants.AudienceFieldColumnId] = audienceDisplayName;
		dataRow.AcceptChanges();
	}

	private Hashtable BuildItemAudienceHashs()
	{
		Hashtable hashtable = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		string key = AudienceManager.GUID_AllPortalUser.ToString();
		hashtable.Add(key, new ArrayList());
		string[] globalAudienceIDs = null;
		string[] dlDistinguishedNames = null;
		string[] sharePointGroupNames = null;
		foreach (DataRow row in results.Data.Rows)
		{
			string text = (string)row[queryInfo.AudienceFieldId];
			if (string.IsNullOrEmpty(text) && queryInfo.ShowUntargetedItems)
			{
				((ArrayList)hashtable[key]).Add(row);
				continue;
			}
			AudienceManager.GetAudienceIDsFromText(text, out globalAudienceIDs, out dlDistinguishedNames, out sharePointGroupNames);
			string[] array = globalAudienceIDs;
			foreach (string text2 in array)
			{
				if (!hashtable.ContainsKey(text2))
				{
					hashtable.Add(text2, new ArrayList());
					AudienceLoader.RegisterAudienceFetchedDuringPageRequest(new Guid(text2), isMember: false);
				}
				((ArrayList)hashtable[text2]).Add(row);
			}
			string[] array2 = dlDistinguishedNames;
			foreach (string text3 in array2)
			{
				if (!hashtable.ContainsKey(text3))
				{
					hashtable.Add(text3, new ArrayList());
					AudienceLoader.RegisterAudienceFetchedDuringPageRequest(text3, isMember: false);
				}
				((ArrayList)hashtable[text3]).Add(row);
			}
			string[] array3 = sharePointGroupNames;
			foreach (string text4 in array3)
			{
				if (!hashtable.ContainsKey(text4))
				{
					hashtable.Add(text4, new ArrayList());
					AudienceLoader.RegisterSharePointGroupFetchedDuringPageRequest(text4, isMember: false);
				}
				((ArrayList)hashtable[text4]).Add(row);
			}
		}
		return hashtable;
	}

	internal static string GetAudienceNameUniqueSuffix(AudienceNameID audienceNameID)
	{
		if (audienceNameID == null)
		{
			throw new ArgumentNullException("audienceNameID");
		}
		return audienceNameID.AudienceType switch
		{
			AudienceType.Global => audienceNameID.GlobalAudienceID.ToString() + 'G', 
			AudienceType.DL => audienceNameID.DLDistinguishedName + 'D', 
			AudienceType.SharePointGroup => audienceNameID.SharePointGroupName + Guid.NewGuid().ToString() + 'S', 
			_ => throw new InvalidEnumArgumentException("audienceType", (int)audienceNameID.AudienceType, typeof(AudienceType)), 
		};
	}
}
