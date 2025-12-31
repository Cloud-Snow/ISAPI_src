using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class SignalStoreDbCollection : Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStoreDbCollection
{
	private List<Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection> StoreList { get; set; }

	public SignalStoreDbCollection(List<Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection> storeList)
	{
		StoreList = storeList;
	}

	public IList<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetAllPartitions()
	{
		List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> list = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition>();
		foreach (Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection store in StoreList)
		{
			if (!store.IsFlighted)
			{
				continue;
			}
			foreach (Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition item in store)
			{
				if (item.IsValid)
				{
					list.Add(item);
				}
			}
		}
		return list;
	}

	public IList<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetPartitionsForSignal(AnalyticsSignal signal)
	{
		List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> list = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition>();
		foreach (Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection store in StoreList)
		{
			if (store.IsFlighted)
			{
				list.Add(store.GetDBInstance(signal));
			}
		}
		return list;
	}

	public IList<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetPartitionsForKey(ushort partitionBucket)
	{
		List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> list = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition>();
		foreach (Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection store in StoreList)
		{
			if (store.IsFlighted)
			{
				list.Add(store.GetDBInstance(partitionBucket));
			}
		}
		return list;
	}
}
