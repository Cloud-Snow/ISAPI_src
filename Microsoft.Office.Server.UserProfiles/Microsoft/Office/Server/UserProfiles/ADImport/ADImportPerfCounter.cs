using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class ADImportPerfCounter : Microsoft.Office.Server.UserProfiles.UserProfileCounter
{
	public static void IncrementAddsInBatchBy(long adds)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(PCID.Adds, adds);
	}

	public static void IncrementDeletesInBatchBy(long deletes)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(PCID.Deletes, deletes);
	}

	public static void IncrementUpdatesInBatchBy(long updates)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(PCID.Updates, updates);
	}

	public static void IncrementSuccessesBy(long successes)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(PCID.Successes, successes);
	}

	public static void IncrementFailuresBy(long failures)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(PCID.Failures, failures);
	}

	public static void IncrementIgnoresBy(long ignores)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(PCID.Ignores, ignores);
	}

	public static void SetPhase(Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase phase)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Phase, (long)phase);
	}

	public static void SetAgeOfChange(long secondsOld)
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Age, secondsOld);
	}

	public static void ResetCounters()
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Adds, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Deletes, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Updates, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Successes, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Failures, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Ignores, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Phase, 0L);
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.SetCounter(PCID.Age, 0L);
	}
}
