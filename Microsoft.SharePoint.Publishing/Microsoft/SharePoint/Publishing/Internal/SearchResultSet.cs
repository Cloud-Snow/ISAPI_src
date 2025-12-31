using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class SearchResultSet : IEnumerable<SitemapEntry>, IEnumerable, IEnumerator<SitemapEntry>, IDisposable, IEnumerator
{
	private const string SeoSitemapQueryKey = "SEOSitemapQuery";

	private const string AsAnonymousKey = "AsAnonymous";

	private const int MAXRESULSTSPERPAGE = 5000;

	private const float NEWQUERYTHRESHOLD = 0.75f;

	internal IEnumerable<CatalogConnectionSettings> catalogList = new List<CatalogConnectionSettings>();

	private IList<SitemapEntry> resultList = new List<SitemapEntry>();

	private IEnumerator<SitemapEntry> resultListEnumerator;

	private SPSite site;

	private static long queryTime;

	private int resultCount;

	private long minDocId = long.MaxValue;

	internal string PublicSiteUrl { get; private set; }

	internal long MinDocId
	{
		get
		{
			return minDocId;
		}
		private set
		{
			minDocId = value;
		}
	}

	private bool IsFirstItem => resultCount == 0;

	public SitemapEntry Current => resultListEnumerator.Current;

	object IEnumerator.Current => Current;

	public SearchResultSet(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		PublicSiteUrl = SeoSettings.GetPublicSiteUrl(site);
		this.site = new SPSite(PublicSiteUrl);
		RetrieveSiteCatalogs();
		SetupQuery();
	}

	internal void RetrieveSiteCatalogs()
	{
		try
		{
			bool flag = false;
			ICacheManager manager = CacheManagerFactory.GetManager(site);
			if (manager != null)
			{
				ICachedObjectFactory objectFactory = manager.ObjectFactory;
				if (objectFactory != null)
				{
					ICachedArea rootArea = objectFactory.RootArea;
					if (rootArea != null)
					{
						catalogList = CatalogConnectionManager.ReadFromPropertyBag(rootArea.Properties, SeoSettings.GetPublicSiteUrl(site));
						flag = true;
					}
				}
			}
			if (flag)
			{
				return;
			}
			CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: true, delegate(SPSite elevatedSite)
			{
				using SPWeb sPWeb = elevatedSite.RootWeb;
				catalogList = CatalogConnectionManager.ReadFromPropertyBag(sPWeb.AllProperties, SeoSettings.GetPublicSiteUrl(site));
			});
		}
		catch (ArgumentNullException ex)
		{
			ULS.SendTraceTag(1931140u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed to retrieve catalog list, ArgumentNullException: '{0}'", ex.Message);
		}
	}

	private static void WaitBetweenSearches()
	{
		checked
		{
			long num = SPSitemapJobDefinition.SearchQuerySleepTime - (GetCuttentTS() - queryTime);
			if (num >= 0)
			{
				Thread.Sleep(Math.Max(0, (int)(num * 1000)));
			}
		}
	}

	private static long GetCuttentTS()
	{
		return checked((long)(DateTime.UtcNow - new DateTime(1970, 1, 1)).TotalSeconds);
	}

	internal void SetupQuery()
	{
		WaitBetweenSearches();
		queryTime = GetCuttentTS();
		using (new SPMonitoredScope("SearchResultSet.SetupQuery", 5000u, new SPSqlQueryCounter(0)))
		{
			using KeywordQuery keywordQuery = new KeywordQuery(site);
			BuildAndSetQueryString(keywordQuery);
			SelectSearchQueryProperties(keywordQuery);
			SetQueryProperties(keywordQuery);
			keywordQuery.ClientType = "SEOSitemapQuery";
			SearchExecutor searchExecutor = new SearchExecutor();
			ResultTableCollection resultTableCollection = searchExecutor.ExecuteQuery(keywordQuery);
			if (resultTableCollection != null)
			{
				resultCount = 0;
				CreateListFromQueryResult(resultTableCollection);
				ULS.SendTraceTag(1663837u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SitemapJob resultSet size {0}: {1}", keywordQuery.QueryText, resultCount);
			}
			else
			{
				ULS.SendTraceTag(1663838u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Sitemap search result is NULL: '{0}'", keywordQuery.QueryText);
			}
		}
	}

	private static void SetQueryProperties(KeywordQuery searchQuery)
	{
		searchQuery.BypassResultTypes = true;
		searchQuery.Culture = CultureInfo.CurrentCulture;
		searchQuery.EnableInterleaving = false;
		searchQuery.EnableQueryRules = false;
		searchQuery.EnableStemming = false;
		searchQuery.EnableSorting = true;
		searchQuery.ProcessBestBets = false;
		searchQuery.Properties["AsAnonymous"] = true;
		searchQuery.TimeZone = GetUtcTimeZone();
		searchQuery.QueryProperties.MaxRowLimit = 5000;
		searchQuery.RowLimit = 5000;
		searchQuery.SortList.Add(Sitemap.SitemapBracketDocIdPropName, SortDirection.Descending);
		searchQuery.TrimDuplicates = false;
	}

	internal void SelectSearchQueryProperties(KeywordQuery searchQuery)
	{
		searchQuery.SelectProperties.Clear();
		searchQuery.SelectProperties.Add(Sitemap.SitemapUrlPropName);
		searchQuery.SelectProperties.Add(Sitemap.SitemapLastModifiedPropName);
		searchQuery.SelectProperties.Add(Sitemap.SitemapCreatedPropName);
		searchQuery.SelectProperties.Add(Sitemap.SitemapDocIdPropName);
		searchQuery.SelectProperties.Add(Sitemap.SitemapRobotsNoIndexPropName);
		if (catalogList == null)
		{
			return;
		}
		List<string> catalogPropertiesToRetrieve = CatalogUrlRewriter.GetCatalogPropertiesToRetrieve(site);
		if (catalogPropertiesToRetrieve == null)
		{
			ULS.SendTraceTag(2413211u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Sitemap generation, failed to retrieve catalogSelectProperties");
		}
		else
		{
			foreach (string item in catalogPropertiesToRetrieve)
			{
				searchQuery.SelectProperties.Add(item);
			}
		}
		foreach (CatalogConnectionSettings catalog in catalogList)
		{
			searchQuery.SelectProperties.AddRange(catalog.GetCatalogItemPrimaryKeyProperties());
			if (!string.IsNullOrWhiteSpace(catalog.CatalogTaxonomyManagedProperty))
			{
				searchQuery.SelectProperties.Add(catalog.CatalogTaxonomyManagedProperty);
			}
		}
	}

	private void BuildAndSetQueryString(KeywordQuery searchQuery)
	{
		searchQuery.QueryTemplate = BuildQueryString();
	}

	internal string BuildQueryString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("( ");
		stringBuilder.Append("( ");
		stringBuilder.Append("( ");
		stringBuilder.Append("site");
		stringBuilder.Append(":\"");
		stringBuilder.Append(CommonUtilities.ConcatUrls(PublicSiteUrl, "*"));
		stringBuilder.Append("\" ");
		stringBuilder.Append(" AND ");
		stringBuilder.Append("contenttypeid");
		stringBuilder.Append(":");
		stringBuilder.Append(ContentTypeId.Page);
		stringBuilder.Append("* ");
		stringBuilder.Append(") ");
		stringBuilder.Append(") ");
		BuildCatalogQueryString(stringBuilder);
		stringBuilder.Append(") AND ( ");
		stringBuilder.Append("NOT(");
		stringBuilder.Append(Sitemap.SitemapRobotsNoIndexPropName);
		stringBuilder.Append(":true) ");
		stringBuilder.Append(") ");
		if (MinDocId < long.MaxValue)
		{
			stringBuilder.Append(" AND ( ");
			stringBuilder.Append(Sitemap.SitemapIndexDocIdPropName);
			stringBuilder.Append("<");
			stringBuilder.Append(MinDocId);
			stringBuilder.Append(") ");
		}
		return stringBuilder.ToString();
	}

	private void BuildCatalogQueryString(StringBuilder queryString)
	{
		bool flag = false;
		if (catalogList == null || catalogList.Count() <= 0)
		{
			return;
		}
		CatalogConnectionManager catalogConnectionManager = new CatalogConnectionManager(site);
		if (catalogConnectionManager.SearchProxy == null)
		{
			ULS.SendTraceTag(2479310u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Unable to retrive search proxy. Catalog items will not be included in the Xml sitemap.");
			return;
		}
		FederationManager federationManager = new FederationManager(catalogConnectionManager.SearchProxy);
		Source source = null;
		SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPSite, site.RootWeb);
		StringBuilder stringBuilder = new StringBuilder();
		foreach (CatalogConnectionSettings catalog in catalogList)
		{
			if (!catalog.RewriteCatalogItemUrls)
			{
				continue;
			}
			if (catalog.ResultSourceId != Guid.Empty)
			{
				source = federationManager.GetSource(catalog.ResultSourceId, owner);
				if (source.Active)
				{
					if (flag)
					{
						stringBuilder.Append(" ) OR ( ");
					}
					stringBuilder.Append(source.QueryTransform.QueryTemplate);
					flag = true;
				}
				else
				{
					ULS.SendTraceTag(2479311u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Excluding results for catalog: '{0}', the catalog result source is not Active.", catalog.CatalogName);
				}
			}
			else
			{
				ULS.SendTraceTag(2479312u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Result source ID is empty. Catalog items for catalog : '{0}', will not be included in the Xml sitemap.", catalog.CatalogName);
			}
		}
		if (stringBuilder.Length > 0)
		{
			queryString.Append(" OR ( ");
			queryString.Append(stringBuilder);
			queryString.Append(" ) ");
		}
	}

	private void CreateListFromQueryResult(ResultTableCollection results)
	{
		resultList = new List<SitemapEntry>();
		checked
		{
			foreach (ResultTable item in results.Filter("TableType", KnownTableTypes.RelevantResults))
			{
				CatalogUrlRewriter.RewriteSubstrateTableUrls(site, item);
				foreach (DataRow row in item.Table.Rows)
				{
					SitemapEntry sitemapEntry = GetSitemapEntry(row);
					resultList.Add(sitemapEntry);
					if (sitemapEntry.DocId < MinDocId)
					{
						MinDocId = sitemapEntry.DocId;
					}
					resultCount++;
				}
			}
			resultListEnumerator = resultList.GetEnumerator();
		}
	}

	private object ReadValue(DataRow row, string columnName)
	{
		try
		{
			return row[columnName];
		}
		catch (IndexOutOfRangeException ex)
		{
			if (IsFirstItem)
			{
				ULS.SendTraceTag(1594816u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Sitemap generation, failed to retrieve column (" + columnName + "): {0}", ex.Message);
			}
		}
		catch (ArgumentException ex2)
		{
			if (IsFirstItem)
			{
				ULS.SendTraceTag(1594817u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Sitemap generation, failed to retrieve column (" + columnName + "): {0}", ex2.Message);
			}
		}
		return null;
	}

	private DateTime ReadDateTimeValue(DataRow dataRow, string columnName)
	{
		try
		{
			object obj = ReadValue(dataRow, columnName);
			if (obj == null)
			{
				return DateTime.MinValue;
			}
			return (DateTime)obj;
		}
		catch (InvalidCastException ex)
		{
			ULS.SendTraceTag(1594818u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Sitemap generation, failed to cast datetime value (" + columnName + "): {0}", ex.Message);
		}
		return DateTime.MinValue;
	}

	private string ReadStringValue(DataRow dataRow, string columnName)
	{
		try
		{
			return (string)ReadValue(dataRow, columnName);
		}
		catch (InvalidCastException ex)
		{
			ULS.SendTraceTag(1594819u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Sitemap generation, failed to cast string value (" + columnName + "): {0}", ex.Message);
		}
		return string.Empty;
	}

	private long ReadLongValue(DataRow dataRow, string columnName)
	{
		object obj = ReadValue(dataRow, columnName);
		if (obj != null)
		{
			if (obj is long)
			{
				return (long)obj;
			}
			string text = obj as string;
			if (!string.IsNullOrWhiteSpace(text))
			{
				if (!long.TryParse(text, out var result))
				{
					return long.MaxValue;
				}
				return result;
			}
		}
		return long.MaxValue;
	}

	private bool ReadBoolValue(DataRow dataRow, string columnName)
	{
		object obj = ReadValue(dataRow, columnName);
		if (obj != null)
		{
			if (obj is bool)
			{
				return (bool)obj;
			}
			string value = obj as string;
			if (!string.IsNullOrWhiteSpace(value))
			{
				if (!bool.TryParse(value, out var result))
				{
					return false;
				}
				return result;
			}
		}
		return false;
	}

	private SitemapEntry GetSitemapEntry(DataRow dataRow)
	{
		return new SitemapEntry
		{
			LastModified = ReadDateTimeValue(dataRow, Sitemap.SitemapLastModifiedPropName),
			Url = ReadStringValue(dataRow, Sitemap.SitemapUrlPropName),
			DocId = ReadLongValue(dataRow, Sitemap.SitemapDocIdPropName),
			RobotsNoIndex = ReadBoolValue(dataRow, Sitemap.SitemapRobotsNoIndexPropName)
		};
	}

	public IEnumerator<SitemapEntry> GetEnumerator()
	{
		return this;
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public bool MoveNext()
	{
		if (resultListEnumerator.MoveNext())
		{
			return true;
		}
		if ((float)resultCount < 3750f)
		{
			ULS.SendTraceTag(2371973u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SearchResultSet.MoveNext(): Result count threshold not met. Will not execute additional query");
			return false;
		}
		SetupQuery();
		return resultListEnumerator.MoveNext();
	}

	public void Reset()
	{
		MinDocId = long.MaxValue;
		SetupQuery();
	}

	private static SPTimeZone GetUtcTimeZone()
	{
		SPTimeZone result = null;
		SPTimeZoneCollection globalTimeZones = SPRegionalSettings.GlobalTimeZones;
		if (globalTimeZones != null)
		{
			foreach (SPTimeZone item in globalTimeZones)
			{
				if (item.ID == 2)
				{
					result = item;
					break;
				}
			}
		}
		return result;
	}

	public void Dispose()
	{
		if (site != null)
		{
			site.Dispose();
			site = null;
		}
	}
}
