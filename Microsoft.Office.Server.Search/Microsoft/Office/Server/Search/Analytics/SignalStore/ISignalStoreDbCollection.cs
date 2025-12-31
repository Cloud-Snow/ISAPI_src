using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal interface ISignalStoreDbCollection
{
	IList<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetAllPartitions();

	IList<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetPartitionsForSignal(AnalyticsSignal signal);

	IList<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetPartitionsForKey(ushort partitionBucket);
}
