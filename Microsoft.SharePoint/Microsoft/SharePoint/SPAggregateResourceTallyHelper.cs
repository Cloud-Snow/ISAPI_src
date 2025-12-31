using System;
using System.Collections.Generic;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPAggregateResourceTallyHelper
{
	private const string ThrottleReasonHeaderName = "X-SPThrottleResponseReason";

	internal static void Send503HttpResponseOnResourceBudgetExceededException(Action checkCurrentCaller, HttpContext context, Func<int> getRetryIntervalCaller, string throttledReason)
	{
		if (checkCurrentCaller == null)
		{
			throw new ArgumentNullException("checkCurrentCaller");
		}
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (getRetryIntervalCaller == null)
		{
			throw new ArgumentNullException("getRetryIntervalCaller");
		}
		if (throttledReason == null)
		{
			throw new ArgumentNullException("throttledReason");
		}
		try
		{
			checkCurrentCaller();
		}
		catch (SPResourceBudgetExceededException ex)
		{
			if (SPRequestUsageMonitoredScope.Local != null)
			{
				if (SPGlobal.IsSPO)
				{
					SPRequestUsageMonitoredScope.Local.UsageLimitData = $"Type=\"{ex.TallyType.ToString()}\", Kind=\"{ex.Kind.ToString()}\", Threshold=\"{ex.Limit}\", IsFarmWide=\"{ex.IsFarmWide}\"";
				}
				else
				{
					SPRequestUsageMonitoredScope.Local.UsageLimitData = $"Type=\"{ex.TallyType.ToString()}\", Kind=\"{ex.Kind.ToString()}\", Threshold=\"{ex.Limit}\"";
				}
			}
			ULS.SendTraceTag(5888219u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "ResourceBudgetExceeded, sending throttled status code. Exception={0}", ex.ToString());
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("X-SPThrottleResponseReason", throttledReason);
			SPUtilityInternal.SendThrottledResponse(context, getRetryIntervalCaller(), dictionary);
		}
	}

	internal static void Send429ThrottledHttpResponseOnResourceBudgetExceededException(Action checkCurrentCaller, HttpContext context)
	{
		if (checkCurrentCaller == null)
		{
			throw new ArgumentNullException("checkCurrentCaller");
		}
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		try
		{
			checkCurrentCaller();
		}
		catch (SPResourceBudgetExceededException ex)
		{
			if (SPUtility.IsResourceThrottledPageRequest(context))
			{
				return;
			}
			if (SPRequestUsageMonitoredScope.Local != null)
			{
				if (SPGlobal.IsSPO)
				{
					SPRequestUsageMonitoredScope.Local.UsageLimitData = $"Type=\"{ex.TallyType.ToString()}\", Kind=\"{ex.Kind.ToString()}\", Threshold=\"{ex.Limit}\", IsFarmWide=\"{ex.IsFarmWide}\"";
				}
				else
				{
					SPRequestUsageMonitoredScope.Local.UsageLimitData = $"Type=\"{ex.TallyType.ToString()}\", Kind=\"{ex.Kind.ToString()}\", Threshold=\"{ex.Limit}\"";
				}
			}
			ULS.SendTraceTag(5888220u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "ResourceBudgetExceeded, sending throttled status code. Exception={0}", ex.ToString());
			SPUtilityInternal.SendResourceThrottledResponse(context);
		}
	}
}
