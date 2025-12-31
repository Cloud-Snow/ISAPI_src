using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class YammerPanelWOPIError : SPSimpleUsageEvent
{
	internal int ErrorCode;

	public YammerPanelWOPIError(int pErrorCode)
	{
		ErrorCode = pErrorCode;
	}

	internal YammerPanelWOPIError()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("ErrorCode", ErrorCode);
		SPSimpleUsageEventLog.WriteLog("YammerPanelWOPIError", dictionary);
	}

	public static void WriteLog(int pErrorCode)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("ErrorCode", pErrorCode);
		SPSimpleUsageEventLog.WriteLog("YammerPanelWOPIError", dictionary);
	}
}
