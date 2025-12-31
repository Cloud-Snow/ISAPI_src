using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class SignalStoreStatisticsSummary
{
	public List<Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics> SignalStoreStatisticsList { get; private set; }

	public int NumberOfLinksStores { get; private set; }

	public Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics AggregatedSignalStoreStatistics { get; private set; }

	public SignalStoreStatisticsSummary()
	{
		SignalStoreStatisticsList = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics>();
		NumberOfLinksStores = 0;
		AggregatedSignalStoreStatistics = new Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics("Aggregated");
	}

	public void AddToList(Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics signalStoreStats)
	{
		SignalStoreStatisticsList.Add(signalStoreStats);
		AggregatedSignalStoreStatistics.AddValues(signalStoreStats);
		NumberOfLinksStores++;
	}
}
