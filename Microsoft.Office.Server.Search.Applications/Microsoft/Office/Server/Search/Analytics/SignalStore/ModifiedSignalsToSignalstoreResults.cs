namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class ModifiedSignalsToSignalstoreResults
{
	public int NumberOfSignalsSuccessful { get; set; }

	public int NumberOfSignalsFailed { get; set; }

	public int NumberOfEntriesFilteredOut { get; set; }

	public static ModifiedSignalsToSignalstoreResults operator +(ModifiedSignalsToSignalstoreResults c1, ModifiedSignalsToSignalstoreResults c2)
	{
		ModifiedSignalsToSignalstoreResults modifiedSignalsToSignalstoreResults = new ModifiedSignalsToSignalstoreResults();
		modifiedSignalsToSignalstoreResults.NumberOfSignalsSuccessful = c1.NumberOfSignalsSuccessful + c2.NumberOfSignalsSuccessful;
		modifiedSignalsToSignalstoreResults.NumberOfSignalsFailed = c1.NumberOfSignalsFailed + c2.NumberOfSignalsFailed;
		modifiedSignalsToSignalstoreResults.NumberOfEntriesFilteredOut = c1.NumberOfEntriesFilteredOut + c2.NumberOfEntriesFilteredOut;
		return modifiedSignalsToSignalstoreResults;
	}
}
