using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileCounter
{
	public static void IncrementBy(PCID counter, long incrementValue)
	{
		try
		{
			ULS.PerfmonIncrement(counter, incrementValue);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6878931u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileCounter:IncrementBy Error occured trying to increment the counter PCID {0}. Exception {1}.", counter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}

	public static void IncrementBy(PCID counter, long incrementValue, PCID baseCounter, PCID iterationCounter)
	{
		try
		{
			ULS.PerfmonIncrement(counter, incrementValue);
			ULS.PerfmonIncrement(baseCounter, 1L);
			ULS.PerfmonIncrement(iterationCounter, 1L);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6878932u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileCounter:IncrementBy Error occured trying to increment the average counter PCID {0}, base counter PCID {1} or iteration counter PCID {2}. Exception {3}.", counter.Id.ToString(CultureInfo.InvariantCulture), baseCounter.Id.ToString(CultureInfo.InvariantCulture), iterationCounter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}

	public static void SetCounter(PCID counter, long value)
	{
		try
		{
			ULS.PerfmonSet(counter, value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8762846u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileCounter:SetCounter Error occured trying to set the counter PCID {0}. Exception {1}.", counter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}
}
