using System.Collections.Generic;
using Microsoft.Office.Server.Search.Analytics.SignalStore;

namespace Microsoft.Office.Server.Search.Analytics;

public class SignalStoreResult
{
	internal List<Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreCountResult> NumberOfInsertedSignals { get; private set; }

	public SignalStoreResult()
	{
		NumberOfInsertedSignals = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreCountResult>();
	}
}
