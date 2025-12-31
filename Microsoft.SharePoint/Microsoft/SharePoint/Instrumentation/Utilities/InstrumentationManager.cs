using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Instrumentation.DataContract;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.Instrumentation.Utilities;

internal class InstrumentationManager
{
	internal static void LogToStream(Event e)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableLoggingFlightingEvent))
		{
			return;
		}
		try
		{
			string value = e.SerializeEventData();
			string value2 = e.SerializeEventProperties();
			Dictionary<string, object> schema = e.Schema;
			schema.Add("EventData", value);
			schema.Add("EventProperties", value2);
			SPSimpleUsageEventLog.WriteLog(e.Name, schema);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6361755u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Unexpected, "Error in LogToStream({0}) Error message: {1}", e.GetType().ToString(), ex);
		}
	}
}
