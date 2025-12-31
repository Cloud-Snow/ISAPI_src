using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class UserMappingEvent : SPSimpleUsageEvent
{
	internal string Name;

	internal bool success;

	internal string detailedInfo;

	public UserMappingEvent(string pName, bool psuccess, string pdetailedInfo)
	{
		Name = pName;
		success = psuccess;
		detailedInfo = pdetailedInfo;
	}

	internal UserMappingEvent()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Name", Name);
		dictionary.Add("success", success);
		dictionary.Add("detailedInfo", detailedInfo);
		SPSimpleUsageEventLog.WriteLog("UserMappingEvent", dictionary);
	}

	public static void WriteLog(string pName, bool psuccess, string pdetailedInfo)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Name", pName);
		dictionary.Add("success", psuccess);
		dictionary.Add("detailedInfo", pdetailedInfo);
		SPSimpleUsageEventLog.WriteLog("UserMappingEvent", dictionary);
	}
}
