using System;
using System.Collections;
using System.Collections.Generic;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Microfeed;

internal class ListBackedLMTRepopulationEnumerator : Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator, IEnumerator<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>, IDisposable, IEnumerator
{
	private Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus m_listBackedLMTRepopulationStartStatus;

	private Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus m_listBackedLMTRepopulationStatus;

	private IEnumerator<SPFollowableList> m_currentEnumerator;

	Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator.Status
	{
		get
		{
			return m_listBackedLMTRepopulationStatus;
		}
		set
		{
			m_listBackedLMTRepopulationStatus = value as Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus;
		}
	}

	object IEnumerator.Current => ((IEnumerator<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>)this).Current;

	KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry> IEnumerator<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>.Current
	{
		get
		{
			SPFollowableList currentListItem = null;
			Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
			{
				if (m_currentEnumerator == null || m_currentEnumerator.Current == null)
				{
					throw new InvalidOperationException();
				}
				currentListItem = m_currentEnumerator.Current;
			});
			StringBuilder stringBuilder = new StringBuilder(currentListItem.ListRootFolderUrl.AbsoluteUri);
			stringBuilder.Remove(checked(stringBuilder.Length - "/Lists/PublishedFeed".Length), "/Lists/PublishedFeed".Length);
			Microsoft.Office.Server.FeedCache.FeedCacheEntity key = new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown, currentListItem.SiteId, currentListItem.WebId, currentListItem.ListId, Guid.Empty, stringBuilder.ToString(), (currentListItem.SiteSubscriptionId != Guid.Empty) ? currentListItem.SiteSubscriptionId : SPServiceApplicationUtilities.DefaultPartitionId);
			return new KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>(key, new Microsoft.Office.Server.FeedCache.LMTEntry(currentListItem.LastItemModifiedDate));
		}
	}

	internal ListBackedLMTRepopulationEnumerator(Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus status)
	{
		m_listBackedLMTRepopulationStartStatus = status;
		((IEnumerator)this).Reset();
	}

	bool IEnumerator.MoveNext()
	{
		return MoveNextCurrentEnumerator();
	}

	private bool MoveNextCurrentEnumerator()
	{
		bool success = false;
		bool retry = false;
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			do
			{
				retry = false;
				if (m_currentEnumerator != null && m_currentEnumerator.MoveNext())
				{
					SPFollowableList current = m_currentEnumerator.Current;
					if (!current.ListRootFolderUrl.LocalPath.EndsWith("/Lists/PublishedFeed", StringComparison.OrdinalIgnoreCase))
					{
						retry = true;
					}
					else if (current.LastItemModifiedDate > m_listBackedLMTRepopulationStatus.Earliest)
					{
						m_listBackedLMTRepopulationStatus.CurrentItemTime = current.LastItemModifiedDate;
						m_listBackedLMTRepopulationStatus.CurrentItemListID = current.ListId;
						success = true;
					}
				}
			}
			while (retry);
		});
		if (success)
		{
			return true;
		}
		ULS.SendTraceTag(2166994u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextCurrentEnumerator(): Done with this followable enumerator, moving to next Content DB");
		if (MoveNextContentDB())
		{
			return MoveNextCurrentEnumerator();
		}
		return false;
	}

	private bool MoveNextContentDB()
	{
		ULS.SendTraceTag(2166995u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextContentDB(): Got call to move to next content DB");
		if (m_listBackedLMTRepopulationStatus != null && m_listBackedLMTRepopulationStatus.ContentDBs.Count > 0)
		{
			m_listBackedLMTRepopulationStatus.CurrentContentDBId = m_listBackedLMTRepopulationStatus.ContentDBs[0];
			m_listBackedLMTRepopulationStatus.ContentDBs.RemoveAt(0);
			m_listBackedLMTRepopulationStatus.CurrentItemListID = Guid.Empty;
			m_listBackedLMTRepopulationStatus.CurrentItemTime = DateTime.MaxValue;
			m_currentEnumerator = m_listBackedLMTRepopulationStatus.GetFollowableListEnumerator();
			if (m_currentEnumerator == null)
			{
				ULS.SendTraceTag(2166996u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextContentDB(): Enumerator is null, moving to next Content DB");
				return MoveNextContentDB();
			}
			return true;
		}
		ULS.SendTraceTag(2166997u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextContentDB(): Done with this Content DB, moving to next Web App");
		if (MoveNextWebApplication())
		{
			return MoveNextContentDB();
		}
		return false;
	}

	private bool MoveNextWebApplication()
	{
		ULS.SendTraceTag(2166998u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextWebApplication(): Got call to move to next WebApplication");
		if (m_listBackedLMTRepopulationStatus != null && m_listBackedLMTRepopulationStatus.WebApplications.Count > 0)
		{
			m_listBackedLMTRepopulationStatus.CurrentWebApplicationId = m_listBackedLMTRepopulationStatus.WebApplications[0];
			m_listBackedLMTRepopulationStatus.WebApplications.RemoveAt(0);
			if (!m_listBackedLMTRepopulationStatus.GetContentDBs())
			{
				return MoveNextWebApplication();
			}
			return true;
		}
		ULS.SendTraceTag(2166999u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextWebApplication(): Done with this Web App, moving to next Web Service");
		if (MoveNextWebService())
		{
			return MoveNextWebApplication();
		}
		return false;
	}

	private bool MoveNextWebService()
	{
		ULS.SendTraceTag(2167000u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextWebService(): Got call to move to next WebService");
		if (m_listBackedLMTRepopulationStatus != null && m_listBackedLMTRepopulationStatus.WebServices.Count > 0)
		{
			m_listBackedLMTRepopulationStatus.CurrentWebServiceId = m_listBackedLMTRepopulationStatus.WebServices[0];
			m_listBackedLMTRepopulationStatus.WebServices.RemoveAt(0);
			if (!m_listBackedLMTRepopulationStatus.GetWebApplications())
			{
				return MoveNextWebService();
			}
			return true;
		}
		ULS.SendTraceTag(2167001u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.MoveNextWebApplication(): Done with all web services");
		return false;
	}

	void IEnumerator.Reset()
	{
		ULS.SendTraceTag(2167002u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackedLMTRepopulationEnumerator.Reset(): Got call to reset the enumerator");
		if (m_currentEnumerator != null)
		{
			m_currentEnumerator.Reset();
			m_currentEnumerator = null;
		}
		m_listBackedLMTRepopulationStatus = m_listBackedLMTRepopulationStartStatus;
		m_currentEnumerator = m_listBackedLMTRepopulationStatus.GetFollowableListEnumerator();
	}

	public void Dispose()
	{
		((IEnumerator)this).Reset();
	}
}
