using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class DLPPolicyLog : SPSimpleUsageEvent
{
	internal string CategoryIdentifiers;

	internal string CustomData;

	internal string InternalData;

	public DLPPolicyLog(string pCategoryIdentifiers, string pCustomData, string pInternalData)
	{
		CategoryIdentifiers = pCategoryIdentifiers;
		CustomData = pCustomData;
		InternalData = pInternalData;
	}

	internal DLPPolicyLog()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("CategoryIdentifiers", CategoryIdentifiers);
		dictionary.Add("CustomData", CustomData);
		dictionary.Add("InternalData", InternalData);
		SPSimpleUsageEventLog.WriteLog("DLPPolicyLog", dictionary);
	}

	public static void WriteLog(string pCategoryIdentifiers, string pCustomData, string pInternalData)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("CategoryIdentifiers", pCategoryIdentifiers);
		dictionary.Add("CustomData", pCustomData);
		dictionary.Add("InternalData", pInternalData);
		SPSimpleUsageEventLog.WriteLog("DLPPolicyLog", dictionary);
	}
}
