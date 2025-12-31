using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class DarkDeployment_FeatureRequest : SPSimpleUsageEvent
{
	internal string FeatureName;

	internal string ReturnedValue;

	public DarkDeployment_FeatureRequest(string pFeatureName, string pReturnedValue)
	{
		FeatureName = pFeatureName;
		ReturnedValue = pReturnedValue;
	}

	internal DarkDeployment_FeatureRequest()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("FeatureName", FeatureName);
		dictionary.Add("ReturnedValue", ReturnedValue);
		SPSimpleUsageEventLog.WriteLog("DarkDeployment_FeatureRequest", dictionary);
	}

	public static void WriteLog(string pFeatureName, string pReturnedValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("FeatureName", pFeatureName);
		dictionary.Add("ReturnedValue", pReturnedValue);
		SPSimpleUsageEventLog.WriteLog("DarkDeployment_FeatureRequest", dictionary);
	}
}
