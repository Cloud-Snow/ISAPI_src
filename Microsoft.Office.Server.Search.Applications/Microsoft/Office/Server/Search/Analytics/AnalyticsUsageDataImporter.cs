using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.Internal;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

internal class AnalyticsUsageDataImporter
{
	private Dictionary<Guid, SearchServiceApplicationProxy> _proxyCache = new Dictionary<Guid, SearchServiceApplicationProxy>();

	private AnalyticsDataQueueCollection _queueCollection;

	private static readonly int MaxBatchSize = 1000;

	internal AnalyticsUsageDataImporter()
	{
		_queueCollection = new AnalyticsDataQueueCollection(MaxBatchSize);
	}

	internal void ImportRequestUsageEntries(IEnumerator<SPUsageEntry> usageEntries, AnalyticsUsageType analyticsType, UsageReceiverLogger usageReceiverLogger)
	{
		try
		{
			int num = 0;
			int num2 = 0;
			DateTime dateTime = DateTime.MaxValue;
			int[] array = new int[4];
			int[] array2 = new int[12];
			int[] array3 = new int[7];
			for (int i = 0; i < 3; i++)
			{
				array[i] = 0;
			}
			for (int j = 0; j < 11; j++)
			{
				array2[j] = 0;
			}
			for (int k = 0; k < 6; k++)
			{
				array3[k] = 0;
			}
			while (usageEntries.MoveNext())
			{
				num++;
				SPRequestUsageDefinition local = SPRequestUsageDefinition.Local;
				AnalyticsUsageEvent analyticsUsageEvent = null;
				bool flag = true;
				SearchServiceApplicationProxy searchServiceApplicationProxy = null;
				dateTime = ((usageEntries.Current.TimestampUtc < dateTime) ? usageEntries.Current.TimestampUtc : dateTime);
				try
				{
					switch (analyticsType)
					{
					case AnalyticsUsageType.SPRequestUsageEntry:
						if (usageEntries.Current is SPRequestUsageEntry { User: var user2 } sPRequestUsageEntry && !AnalyticsDataFilter.FilterOutRequestUsageEntry(local, sPRequestUsageEntry))
						{
							searchServiceApplicationProxy = GetCachedServiceApplicationProxy(sPRequestUsageEntry.WebApplicationId, sPRequestUsageEntry.SiteId);
							if (searchServiceApplicationProxy != null && !AnalyticsDataFilter.FilterOutRequestUsageEntryCustom(sPRequestUsageEntry, searchServiceApplicationProxy))
							{
								analyticsUsageEvent = new AnalyticsUsageEvent(sPRequestUsageEntry);
								analyticsUsageEvent.UserIdRaw = user2;
								flag = false;
							}
						}
						break;
					case AnalyticsUsageType.SPAnalyticsUsageEntry:
						if (usageEntries.Current is SPAnalyticsUsageEntry { User: var user } sPAnalyticsUsageEntry && !AnalyticsDataFilter.FilterOutAnalyticsUsageEntry(sPAnalyticsUsageEntry))
						{
							searchServiceApplicationProxy = GetCachedServiceApplicationProxy(sPAnalyticsUsageEntry.WebApplicationId, sPAnalyticsUsageEntry.SiteId);
							if (searchServiceApplicationProxy != null && !AnalyticsDataFilter.FilterOutAnalyticsUsageEntryCustom(sPAnalyticsUsageEntry, searchServiceApplicationProxy))
							{
								analyticsUsageEvent = new AnalyticsUsageEvent(sPAnalyticsUsageEntry);
								analyticsUsageEvent.UserIdRaw = user;
								flag = false;
							}
						}
						break;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(3991171u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "AnalyticsUsageDataImporter: Error filtering entry, skipping. " + ex);
				}
				if (analyticsUsageEvent == null || flag)
				{
					num2++;
					continue;
				}
				if (!EnqueueEntry(analyticsUsageEvent, searchServiceApplicationProxy))
				{
					num2++;
				}
				else if (analyticsUsageEvent.UserIdRaw.StartsWith("anon:", StringComparison.OrdinalIgnoreCase))
				{
					usageReceiverLogger.NumberOfAnonEntries++;
				}
				if (analyticsType == AnalyticsUsageType.SPAnalyticsUsageEntry)
				{
					int eventTypeId = analyticsUsageEvent.EventTypeId;
					if (eventTypeId >= 1 && eventTypeId <= 4)
					{
						array[eventTypeId - 1]++;
					}
					else if (eventTypeId >= 256 && eventTypeId <= 267)
					{
						array2[eventTypeId - 256]++;
					}
					else if (eventTypeId >= 512 && eventTypeId <= 518)
					{
						array3[eventTypeId - 512]++;
					}
				}
			}
			ULS.SendTraceTag(99525u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "AnalyticsUsageDataImporter: Entries received: {0} Entries filtered out: {1}", num, num2);
			usageReceiverLogger.NumberOfEntries = num;
			usageReceiverLogger.NumberOfEntriesFilteredOut = num2;
			usageReceiverLogger.NumberOfEntriesToSend = num - num2;
			usageReceiverLogger.MaxEventLatencySeconds = ((dateTime != DateTime.MaxValue) ? ((int)(DateTime.UtcNow - dateTime).TotalSeconds) : 0);
			if (analyticsType != AnalyticsUsageType.SPAnalyticsUsageEntry)
			{
				return;
			}
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("AnalyticsUsageDataImporter (StandardEventTypeId). ");
			for (int l = 0; l < 3; l++)
			{
				if (l != 0)
				{
					stringBuilder.Append(", ");
				}
				stringBuilder.Append((l + 1).ToString(CultureInfo.InvariantCulture) + ":" + array[l]);
			}
			ULS.SendTraceTag(2212545u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, stringBuilder.ToString());
			stringBuilder.Clear();
			stringBuilder.Append("AnalyticsUsageDataImporter (CustomEventTypeId). ");
			for (int m = 0; m < 11; m++)
			{
				if (m != 0)
				{
					stringBuilder.Append(", ");
				}
				stringBuilder.Append((m + 256).ToString(CultureInfo.InvariantCulture) + ":" + array2[m]);
			}
			ULS.SendTraceTag(2212546u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, stringBuilder.ToString());
			stringBuilder.Clear();
			stringBuilder.Append("AnalyticsUsageDataImporter (InternalEventTypeId). ");
			for (int n = 0; n < 6; n++)
			{
				if (n != 0)
				{
					stringBuilder.Append(", ");
				}
				stringBuilder.Append((n + 512).ToString(CultureInfo.InvariantCulture) + ":" + array3[n]);
			}
			ULS.SendTraceTag(2212547u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, stringBuilder.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(99526u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsUsageDataImporter: Error importing SPRequestUsageEntries.  " + ex2);
			throw;
		}
		finally
		{
			_queueCollection.ClearCollection();
		}
	}

	private bool EnqueueEntry(AnalyticsUsageEvent rawEventStoreEntry, SearchServiceApplicationProxy proxy)
	{
		if (rawEventStoreEntry == null)
		{
			throw new ArgumentNullException("rawEventStoreEntry");
		}
		if (proxy == null)
		{
			try
			{
				proxy = GetCachedServiceApplicationProxy(rawEventStoreEntry.WebApplicationId, rawEventStoreEntry.SiteId);
			}
			catch (Exception)
			{
				proxy = null;
			}
		}
		if (proxy != null)
		{
			_queueCollection.AddRawStoreEntry(rawEventStoreEntry, proxy);
			return true;
		}
		ULS.SendTraceTag(99527u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "AnalyticsUsageDataImporter: Can't find the SearchApplicationProxy for the Web Application with ID {0}", rawEventStoreEntry.WebApplicationId.ToString());
		return false;
	}

	private SearchServiceApplicationProxy GetCachedServiceApplicationProxy(Guid webApplicationId, Guid siteId)
	{
		if (webApplicationId == Guid.Empty || siteId == Guid.Empty)
		{
			return null;
		}
		SsaProxyResolveMethod ssaProxyResolveMethod = SsaProxyResolveMethod.None;
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			SearchServiceApplicationProxy value = null;
			_proxyCache.TryGetValue(webApplicationId, out value);
			if (value == null)
			{
				try
				{
					value = UsageDataUtils.GetSsaProxyForWebApplication(webApplicationId);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6345749u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "AnalyticsUsageDataImporter.GetCachedServiceApplicationProxy: Caught exception using GetSsaProxyForWebApplication, using fallback: {0}}", ex);
				}
				if (value != null)
				{
					ssaProxyResolveMethod = SsaProxyResolveMethod.WebApplicationId;
					_proxyCache[webApplicationId] = value;
				}
				else
				{
					SPSite sPSite = null;
					try
					{
						if (siteId != Guid.Empty)
						{
							try
							{
								sPSite = new SPSite(siteId);
							}
							catch (FileNotFoundException)
							{
								sPSite = null;
							}
						}
						if (sPSite != null)
						{
							SPServiceContext context = SPServiceContext.GetContext(sPSite);
							SPServiceApplicationProxy defaultProxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
							value = defaultProxy as SearchServiceApplicationProxy;
							if (defaultProxy != null)
							{
								ssaProxyResolveMethod = SsaProxyResolveMethod.SiteId;
								_proxyCache[webApplicationId] = value;
							}
						}
					}
					finally
					{
						if (sPSite != null)
						{
							sPSite.Dispose();
							sPSite = null;
						}
					}
				}
			}
			return value;
		}
		finally
		{
			ULS.SendTraceTag(6345750u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "AnalyticsUsageDataImporter.GetCachedServiceApplicationProxy: method used: {0}, used {1} seconds", ssaProxyResolveMethod, stopwatch.Elapsed.TotalSeconds);
		}
	}
}
