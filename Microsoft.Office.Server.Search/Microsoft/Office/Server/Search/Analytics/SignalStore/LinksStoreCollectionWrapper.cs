using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class LinksStoreCollectionWrapper : Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection
{
	internal override string Name => "LinksDatabase";

	internal override bool IsFlighted => true;

	public LinksStoreCollectionWrapper(LinksStoreCollection linkStoreCollection)
	{
		base.signalStoreCollection = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.ISignalStorePartition>();
		foreach (LinksStore item in (IEnumerable<LinksStore>)linkStoreCollection)
		{
			base.signalStoreCollection.Add(new Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreWrapper(item));
		}
	}
}
