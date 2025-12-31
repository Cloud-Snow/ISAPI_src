using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class DLPLite : SPSimpleUsageEvent
{
	internal string EventType;

	internal string Message;

	public DLPLite(string pEventType, string pMessage)
	{
		EventType = pEventType;
		Message = pMessage;
	}

	internal DLPLite()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("EventType", EventType);
		dictionary.Add("Message", Message);
		SPSimpleUsageEventLog.WriteLog("DLPLite", dictionary);
	}

	public static void WriteLog(string pEventType, string pMessage)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("EventType", pEventType);
		dictionary.Add("Message", pMessage);
		SPSimpleUsageEventLog.WriteLog("DLPLite", dictionary);
	}
}
