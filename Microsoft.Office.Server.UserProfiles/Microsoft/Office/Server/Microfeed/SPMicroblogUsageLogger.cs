using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SPMicroblogUsageLogger
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	internal static void LogMicroblogUsage(Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry telemetryEntry)
	{
		ULS.SendTraceTag(2130688u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "LogMicroblogUsage(MicroblogTelemetryEntry)");
		try
		{
			SPUsageManager local = SPUsageManager.Local;
			if (null == local)
			{
				ULS.SendTraceTag(2130689u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Could not get the usage manager for telemetry logging");
			}
			else if (!local.LogUsage(telemetryEntry))
			{
				ULS.SendTraceTag(2130690u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Could not write Microblog telemetry usage entry to log");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2130691u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Could not log telemetry data. Exception: {0}", ex.ToString());
		}
	}
}
