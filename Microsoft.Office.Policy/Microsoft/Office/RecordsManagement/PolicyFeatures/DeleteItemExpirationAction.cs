using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Xml;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.RecordsManagement.SearchAndProcess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

internal class DeleteItemExpirationAction : BaseExpirationAction
{
	private const string AllIndexedItemsQuery = "";

	private const string SearchFullUrlKey = "FullUrl";

	private const string CreatedItemHoldPeriodFormatString = "Created>={0}";

	private const string ModifiedItemHoldPeriodFormatString = "(Created>={0} OR LastModifiedTime>={0})";

	private const int CrawlLogErrorLevel_Warning = 1;

	private const int CrawlLogErrorLevel_Error = 2;

	private bool m_bRecycle;

	private HoldSettings m_holdSettings;

	private string m_webServerRelativeUrl;

	private bool m_bWebOnHold;

	private IList<HoldInfo> m_applicableHolds;

	private bool m_bWebUsesQBE;

	private bool m_bWebTimeBasedOnly = true;

	private DateTime m_WebOldestCreatedTimeBasedHoldDate = DateTime.MaxValue;

	private DateTime m_WebOldestModifiedTimeBasedHoldDate = DateTime.MaxValue;

	private bool m_bPreservationList;

	private HashSet<string> m_recordsOkToDelete;

	private ExpirationPostActions DefaultActions
	{
		get
		{
			if (m_bRecycle)
			{
				return ExpirationPostActions.Audit | ExpirationPostActions.Recycle;
			}
			return ExpirationPostActions.Audit | ExpirationPostActions.Delete;
		}
	}

	protected override void PrepareForSite(SPSite site)
	{
		base.PrepareForSite(site);
		m_holdSettings = new HoldSettings(site);
	}

	protected override void PrepareForWeb(SPWeb web)
	{
		base.PrepareForWeb(web);
		m_webServerRelativeUrl = web.ServerRelativeUrl;
		m_applicableHolds = null;
		m_bWebUsesQBE = false;
		m_bWebTimeBasedOnly = true;
		m_bWebOnHold = m_holdSettings != null && m_holdSettings.IsOnHold(web.ServerRelativeUrl, out m_applicableHolds, out m_bWebUsesQBE, out m_bWebTimeBasedOnly);
	}

	private void PreparePreservationListInQBE(SPList list)
	{
		using (new SPMonitoredScope("Generate preservation list expiration manifest for site " + list.ParentWebUrl))
		{
			if (SearchAndProcessUtilities.GetSearchEngine(list.ParentWeb.Site) is ISearchProvider2 searchProvider)
			{
				ProcessQuery(searchProvider, list, "", null, DateTime.MaxValue, HoldPeriodSourceColumn.Created, m_recordsOkToDelete, include: true);
				if (m_recordsOkToDelete.Count <= 0)
				{
					return;
				}
				string fullUrl = SPUtility.GetFullUrl(list.ParentWeb.Site, list.RootFolder.ServerRelativeUrl);
				ProcessCrawlLog(searchProvider, list.ParentWeb.Site, fullUrl, m_recordsOkToDelete, 1);
				if (m_recordsOkToDelete.Count <= 0)
				{
					return;
				}
				ProcessCrawlLog(searchProvider, list.ParentWeb.Site, fullUrl, m_recordsOkToDelete, 2);
				{
					foreach (HoldInfo applicableHold in m_applicableHolds)
					{
						if (m_recordsOkToDelete.Count != 0)
						{
							ProcessQuery(searchProvider, list, applicableHold.Query, applicableHold.Culture, applicableHold.TimeBasedHoldDate, applicableHold.ItemHoldPeriodSourceColumn, m_recordsOkToDelete, include: false);
							continue;
						}
						break;
					}
					return;
				}
			}
			ULS.SendTraceTag(2359447u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Search and process search engine does not implement ISearchProvider2, so QBE processing is disabled.");
		}
	}

	private void UpdateTimeBasedHoldDates()
	{
		m_WebOldestCreatedTimeBasedHoldDate = DateTime.UtcNow;
		m_WebOldestModifiedTimeBasedHoldDate = DateTime.UtcNow;
		foreach (HoldInfo applicableHold in m_applicableHolds)
		{
			if (applicableHold.ItemHoldPeriod <= 0)
			{
				continue;
			}
			DateTime timeBasedHoldDate = applicableHold.TimeBasedHoldDate;
			switch (applicableHold.ItemHoldPeriodSourceColumn)
			{
			case HoldPeriodSourceColumn.Created:
				if (m_WebOldestCreatedTimeBasedHoldDate > timeBasedHoldDate)
				{
					m_WebOldestCreatedTimeBasedHoldDate = timeBasedHoldDate;
				}
				break;
			case HoldPeriodSourceColumn.Modified:
				if (m_WebOldestModifiedTimeBasedHoldDate > timeBasedHoldDate)
				{
					m_WebOldestModifiedTimeBasedHoldDate = timeBasedHoldDate;
				}
				break;
			}
		}
	}

	protected override void PrepareForList(SPList list)
	{
		base.PrepareForList(list);
		if (m_recordsOkToDelete != null)
		{
			m_recordsOkToDelete.Clear();
		}
		m_bPreservationList = PreservationSiteEventReceiver.IsPreservationList(list);
		if (m_bWebOnHold && !m_bWebUsesQBE && !m_bWebTimeBasedOnly)
		{
			ULS.SendTraceTag(95198u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Skipping delete item retention action for list in web {0}, which is {1}on hold but does not use QBE.", list.ParentWebUrl, m_bWebOnHold ? string.Empty : "not ", m_bWebUsesQBE ? string.Empty : "not ");
		}
		else
		{
			if (!m_bPreservationList)
			{
				return;
			}
			ULS.SendTraceTag(95199u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Preparing to run preservation list retention action for preservation list in web {0}, which is {1}on hold and does {2}use QBE.", list.ParentWebUrl, m_bWebOnHold ? string.Empty : "not ", m_bWebUsesQBE ? string.Empty : "not ");
			if ((!m_bWebUsesQBE && !m_bWebTimeBasedOnly) || list.ItemCount <= 0)
			{
				return;
			}
			if (m_recordsOkToDelete == null)
			{
				m_recordsOkToDelete = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
			}
			try
			{
				if (m_bWebUsesQBE)
				{
					PreparePreservationListInQBE(list);
				}
				else
				{
					UpdateTimeBasedHoldDates();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2359448u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "QBE processing failed. {2}{0} {2}Stack: {2}{1}", ex.Message, ex.StackTrace, Environment.NewLine);
				m_recordsOkToDelete.Clear();
			}
		}
	}

	private static void ProcessCrawlLog(ISearchProvider2 searchProvider, SPSite site, string fullListURL, HashSet<string> manifest, int errorLevel)
	{
		try
		{
			DataTable crawledUrls = searchProvider.GetCrawledUrls(site, getCountOnly: false, 2147483647L, fullListURL, isLike: true, -1, errorLevel, -1, DateTime.MinValue, DateTime.MaxValue);
			foreach (DataRow row in crawledUrls.Rows)
			{
				string text = row["FullUrl"] as string;
				if (!string.IsNullOrEmpty(text))
				{
					text = CommonUtilities.GetServerRelativeUrlFromFullUrl(text);
					manifest.Remove(text);
				}
			}
		}
		catch
		{
			ULS.SendTraceTag(2127111u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation: Query Based Expiration: Unable to retrieve crawl log entries for list [{0}], with errorLevel [{1}]", fullListURL, errorLevel);
			throw;
		}
	}

	private static void ProcessQuery(ISearchProvider searchProvider, SPList list, string query, CultureInfo culture, DateTime tbhDate, HoldPeriodSourceColumn tbhSourceColumn, HashSet<string> manifest, bool include)
	{
		try
		{
			SearchParameters searchParameters = new SearchParameters();
			string keywordQuery;
			if (tbhDate != DateTime.MaxValue)
			{
				string format = "Created>={0}";
				switch (tbhSourceColumn)
				{
				case HoldPeriodSourceColumn.Created:
					format = "Created>={0}";
					break;
				case HoldPeriodSourceColumn.Modified:
					format = "(Created>={0} OR LastModifiedTime>={0})";
					break;
				}
				string item = string.Format(CultureInfo.InvariantCulture, format, new object[1] { tbhDate.ToString("MM/dd/yyyy", CultureInfo.InvariantCulture) });
				List<string> list2 = new List<string>(2);
				list2.Add(query);
				list2.Add(item);
				keywordQuery = DiscoverySearchKQLQueryBuilder.ConcatenateQueries(list2, useOr: false);
			}
			else
			{
				keywordQuery = query;
			}
			searchParameters.KeywordQuery = keywordQuery;
			searchParameters.ContextualScopePath = SPUrlUtility.CombineUrl(list.ParentWeb.Url, list.RootFolder.Url);
			searchParameters.EnableQueryRules = false;
			searchParameters.EnableStemming = false;
			if (culture != null)
			{
				searchParameters.LCID = culture.LCID;
			}
			ISearchEnumerator searchEnumerator = searchProvider.PerformSearch(searchParameters, list.ParentWeb);
			while (searchEnumerator.MoveNext())
			{
				if (searchEnumerator.IsNull)
				{
					continue;
				}
				string text = (string)searchEnumerator.Current;
				if (!string.IsNullOrEmpty(text))
				{
					text = CommonUtilities.GetServerRelativeUrlFromFullUrl(text);
					if (include)
					{
						manifest.Add(text);
					}
					else
					{
						manifest.Remove(text);
					}
				}
			}
		}
		catch
		{
			ULS.SendTraceTag(2127112u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation: Query Based Expiration: Unable to retrieve search results for list [{0}]", list.RootFolder.ServerRelativeUrl);
			throw;
		}
	}

	public DeleteItemExpirationAction(bool bRecycle)
	{
		m_bRecycle = bRecycle;
	}

	protected override ExpirationPostActions RunExpirationWithPostActions(SPListItem item, XmlNode parametersData, DateTime expireDate)
	{
		if (!m_bWebOnHold)
		{
			return DefaultActions;
		}
		if (m_bWebUsesQBE || m_bWebTimeBasedOnly)
		{
			if (!m_bPreservationList)
			{
				return DefaultActions;
			}
			if (m_bWebUsesQBE)
			{
				string item2 = SPUrlUtility.CombineUrl(m_webServerRelativeUrl, item.Url);
				if (m_recordsOkToDelete != null && m_recordsOkToDelete.Contains(item2))
				{
					return DefaultActions;
				}
			}
			else if (m_bWebTimeBasedOnly && m_WebOldestCreatedTimeBasedHoldDate > PreservationSiteEventReceiver.GetCreatedDate(item) && m_WebOldestModifiedTimeBasedHoldDate > PreservationSiteEventReceiver.GetModifiedDate(item))
			{
				return DefaultActions;
			}
		}
		return ExpirationPostActions.None;
	}
}
