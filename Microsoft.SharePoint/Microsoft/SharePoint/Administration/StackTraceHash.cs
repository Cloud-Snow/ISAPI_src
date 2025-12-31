using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class StackTraceHash : SPSimpleUsageEvent
{
	internal string StackTrace;

	internal string HashValue;

	public StackTraceHash(string pStackTrace, string pHashValue)
	{
		StackTrace = pStackTrace;
		HashValue = pHashValue;
	}

	internal StackTraceHash()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("StackTrace", StackTrace);
		dictionary.Add("HashValue", HashValue);
		SPSimpleUsageEventLog.WriteLog("StackTraceHash", dictionary);
	}

	public static void WriteLog(string pStackTrace, string pHashValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("StackTrace", pStackTrace);
		dictionary.Add("HashValue", pHashValue);
		SPSimpleUsageEventLog.WriteLog("StackTraceHash", dictionary);
	}
}
