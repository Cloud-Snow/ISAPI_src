using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class SuiteSearchSmiley : SPSimpleUsageEvent
{
	internal string PageImpressionId;

	internal string SmileyType;

	internal string Message;

	public SuiteSearchSmiley(string pPageImpressionId, string pSmileyType, string pMessage)
	{
		PageImpressionId = pPageImpressionId;
		SmileyType = pSmileyType;
		Message = pMessage;
	}

	internal SuiteSearchSmiley()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageImpressionId", PageImpressionId);
		dictionary.Add("SmileyType", SmileyType);
		dictionary.Add("Message", Message);
		SPSimpleUsageEventLog.WriteLog("SuiteSearchSmiley", dictionary);
	}

	public static void WriteLog(string pPageImpressionId, string pSmileyType, string pMessage)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageImpressionId", pPageImpressionId);
		dictionary.Add("SmileyType", pSmileyType);
		dictionary.Add("Message", pMessage);
		SPSimpleUsageEventLog.WriteLog("SuiteSearchSmiley", dictionary);
	}
}
