using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.FeedCache;

internal static class FeedCacheAsyncHelper
{
	internal static bool GetRemoteFeedsInternalBegin(Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds thProcParams)
	{
		try
		{
			ThreadPool.QueueUserWorkItem(Microsoft.Office.Server.FeedCache.FeedCacheImplementation.GetRemoteFeedsThreaded, thProcParams);
			return true;
		}
		catch (Exception ex)
		{
			ULS.PerfmonIncrement(PCID.CrossGeoErrors_Total, 1L);
			ULS.SendTraceTag(1074305u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "GetRemoteFeedsInternalBegin: Call to another UPA {0} errored out. Ex: {1}", thProcParams.UserProfileApplicationProxy.AppID, ex);
		}
		return false;
	}

	internal static bool GetRemoteFeedsInternalEnd(List<Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds> thProcParamList, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection remoteEntries, TimeSpan timeout)
	{
		if (thProcParamList == null || thProcParamList.Count == 0)
		{
			return true;
		}
		bool result = false;
		checked
		{
			try
			{
				ManualResetEvent[] array = new ManualResetEvent[thProcParamList.Count];
				for (int i = 0; i < thProcParamList.Count; i++)
				{
					Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds threadProcParamsGetRemoteFeeds = thProcParamList[i];
					array[i] = threadProcParamsGetRemoteFeeds.Event;
				}
				int millisecondsTimeout = ((!(timeout < TimeSpan.Zero) && !(timeout.TotalMilliseconds > 2147483647.0)) ? ((int)timeout.TotalMilliseconds) : 0);
				result = WaitHandle.WaitAll(array, millisecondsTimeout);
				foreach (Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds thProcParam in thProcParamList)
				{
					if (thProcParam.Event.WaitOne(0) && thProcParam.Exception == null)
					{
						remoteEntries.AddRange(thProcParam.RemoteEntries);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667476u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "GetRemoteFeedsInternalEnd: Unable to retrieve data from other geos. Ex: {0}", ex);
			}
			return result;
		}
	}
}
