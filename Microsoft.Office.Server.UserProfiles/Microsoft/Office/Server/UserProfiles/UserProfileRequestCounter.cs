using System;
using System.Diagnostics;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileRequestCounter : Microsoft.Office.Server.UserProfiles.UserProfileCounter, IDisposable
{
	private Stopwatch watch = new Stopwatch();

	private PCID averageBaseCounter;

	private PCID iterationCounter;

	private PCID averageCounter;

	private static PCID failedCounter = PCID.FailedProfileLoads;

	private static PCID failedUserNotFoundCounter = PCID.ProfileUsersNotFound;

	private static PCID failedDatabaseReadOnlyCounter = PCID.FailedProfileDatabaseReadOnly;

	internal UserProfileRequestCounter(PCID iterationCounter, PCID averageCounter, PCID averageBaseCounter)
	{
		watch.Restart();
		this.iterationCounter = iterationCounter;
		this.averageCounter = averageCounter;
		this.averageBaseCounter = averageBaseCounter;
	}

	public void Dispose()
	{
		Microsoft.Office.Server.UserProfiles.UserProfileCounter.IncrementBy(averageCounter, watch.ElapsedTicks, averageBaseCounter, iterationCounter);
	}

	public static void FailRequest()
	{
		try
		{
			ULS.PerfmonIncrement(failedCounter, 1L);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6878930u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileRequestCounter:FailRequest Error occured trying to increment the failed perf counter PCID {0}. Exception {1}.", failedCounter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}

	public static void FailureDatabaseReadOnly()
	{
		try
		{
			ULS.PerfmonIncrement(failedDatabaseReadOnlyCounter, 1L);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7119057u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileRequestCounter:FailureDatabaseReadOnly Error occured trying to increment the failedDatabaseReadOnlyCounter PCID {0}. Exception {1}.", failedDatabaseReadOnlyCounter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}

	public static void UsersNotFound()
	{
		try
		{
			ULS.PerfmonIncrement(failedUserNotFoundCounter, 1L);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7119058u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileRequestCounter:UsersNotFound Error occured trying to increment the failedUserNotFoundCounter PCID {0}. Exception {1}.", failedUserNotFoundCounter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}
}
