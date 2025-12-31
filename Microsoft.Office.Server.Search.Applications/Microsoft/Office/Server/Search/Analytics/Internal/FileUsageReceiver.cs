using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.Office.Server.Search.lib.OM.Analytics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Analytics.Internal;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FileUsageReceiver : SPUsageReceiver
{
	private const int BatchSize = 10000;

	private const int NumberOfRetries = 2;

	private static readonly ICache<Guid, IContentSignalStoreClient> Cache = new Cache<Guid, IContentSignalStoreClient>();

	private readonly FileUsageDataToSignalStore fileUsageDataToSignalStore = new FileUsageDataToSignalStore(Cache, SsaProxyWrapperLookup.GetSignalApiForWebApplication, 10000, 2);

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void UsageImported(SPUsageReceiverProperties usageProperties)
	{
		if (!SearchAdminUtils.IsSpo())
		{
			return;
		}
		if (usageProperties == null)
		{
			throw new ArgumentNullException("usageProperties");
		}
		ULS.SendTraceTag(4994581u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "FileUsageReceiver: Importing of SPAnalyticsFileEntries has started.");
		UsageReceiverLogger usageReceiverLogger = new UsageReceiverLogger("FileUsageReceiver");
		DateTime dateTime = DateTime.MaxValue;
		try
		{
			using (new SPMonitoredScope("FileUsageReceiver.UsageImported"))
			{
				List<SPFileUsageEntry> list = new List<SPFileUsageEntry>();
				while (usageProperties.UsageEntries.MoveNext())
				{
					SPFileUsageEntry sPFileUsageEntry = usageProperties.UsageEntries.Current as SPFileUsageEntry;
					dateTime = ((sPFileUsageEntry.TimestampUtc < dateTime) ? sPFileUsageEntry.TimestampUtc : dateTime);
					if (sPFileUsageEntry != null)
					{
						list.Add(sPFileUsageEntry);
					}
				}
				ModifiedSignalsToSignalstoreResults modifiedSignalsToSignalstoreResults = fileUsageDataToSignalStore.SendSignalsToSignalStoreThroughSsaProxy(list);
				ModifiedSignalsToSignalStore usageEvent = new ModifiedSignalsToSignalStore(modifiedSignalsToSignalstoreResults.NumberOfEntriesFilteredOut, modifiedSignalsToSignalstoreResults.NumberOfSignalsSuccessful, modifiedSignalsToSignalstoreResults.NumberOfSignalsFailed);
				SPSimpleUsageEventLog.WriteLog(usageEvent);
				ULS.SendTraceTag(4994582u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "Sent {0} SPFileUsageEntries to Signal store as {1} signals. {2} signals failed to be sent, {3} entries were filtered out. Number of items in cache is {4}.", list.Count, modifiedSignalsToSignalstoreResults.NumberOfSignalsSuccessful, modifiedSignalsToSignalstoreResults.NumberOfSignalsFailed, modifiedSignalsToSignalstoreResults.NumberOfEntriesFilteredOut, Cache.NumberOfItems);
				usageReceiverLogger.NumberOfEntries = list.Count;
				usageReceiverLogger.NumberOfEntriesFilteredOut = modifiedSignalsToSignalstoreResults.NumberOfEntriesFilteredOut;
				usageReceiverLogger.NumberOfEntriesToSend = list.Count - modifiedSignalsToSignalstoreResults.NumberOfEntriesFilteredOut;
				usageReceiverLogger.MaxEventLatencySeconds = ((dateTime != DateTime.MaxValue) ? ((int)(DateTime.UtcNow - dateTime).TotalSeconds) : 0);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4994583u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "FileUsageReceiver: Error importing SPFileUsageEntries.  " + ex);
			usageReceiverLogger.SetExceptionType(ex);
		}
		usageReceiverLogger.Log();
		ULS.SendTraceTag(4994584u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "FileUsageReceiver: Importing of SPFileUsageEntries has stopped. ");
	}
}
