using System;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedStoreUtility
{
	public static Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus RetryOperation(Action operationCallback)
	{
		return RetryOperation(operationCallback, Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxUpdateRetryAttempts);
	}

	public static Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus RetryOperation(Action operationCallback, int maxAttempts)
	{
		int num = 0;
		Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus sPMicroFeedUpdateStatus = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
		do
		{
			try
			{
				num = checked(num + 1);
				operationCallback();
				sPMicroFeedUpdateStatus = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
			}
			catch (Exception ex)
			{
				if (num >= maxAttempts)
				{
					ULS.SendTraceTag(1902090u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStoreUtility.RetryOperation, Exceeded maximum number of attempts ({0}) Exception:[{1}]", maxAttempts, ex.ToString());
					throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_Updating_Item, ex);
				}
				ULS.SendTraceTag(1902091u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStoreUtility.RetryOperation, Retry Attempt :{0} / {1}. Exception:[{2}]", num, maxAttempts, ex.ToString());
				sPMicroFeedUpdateStatus = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Retry;
			}
		}
		while (sPMicroFeedUpdateStatus != Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue);
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Success;
	}
}
