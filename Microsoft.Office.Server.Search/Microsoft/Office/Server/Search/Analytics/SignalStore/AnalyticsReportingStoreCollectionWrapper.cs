using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class AnalyticsReportingStoreCollectionWrapper : Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection
{
	internal override string Name => "ReportingDatabase";

	internal override bool IsFlighted => true;

	public AnalyticsReportingStoreCollectionWrapper(AnalyticsReportingStoreCollection analyticsReportingStoreColl)
	{
		base.signalStoreCollection = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition>();
		foreach (AnalyticsReportingStore item in (IEnumerable<AnalyticsReportingStore>)analyticsReportingStoreColl)
		{
			base.signalStoreCollection.Add(new Microsoft.Office.Server.Search.Analytics.SignalStore.AnalyticsReportingStoreWrapper(item));
		}
	}
}
