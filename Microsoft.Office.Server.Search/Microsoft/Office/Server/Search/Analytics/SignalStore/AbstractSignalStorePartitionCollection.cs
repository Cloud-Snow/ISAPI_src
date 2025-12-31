using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal abstract class AbstractSignalStorePartitionCollection : IEnumerable<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition>, IEnumerable
{
	internal List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> signalStoreCollection { get; set; }

	internal abstract bool IsFlighted { get; }

	internal abstract string Name { get; }

	internal virtual Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition GetDBInstance(ushort partitionBucket, bool refreshIfNeeded = true)
	{
		return GetFirstPartition();
	}

	internal virtual Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition GetDBInstance(AnalyticsSignal signal, bool refreshIfNeeded = true)
	{
		return GetFirstPartition();
	}

	protected Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition GetFirstPartition()
	{
		foreach (Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition item in signalStoreCollection)
		{
			if (item.IsValid)
			{
				return item;
			}
		}
		return null;
	}

	public virtual IEnumerator<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition> GetEnumerator()
	{
		return signalStoreCollection.Where((Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition partition) => partition.IsValid).GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
