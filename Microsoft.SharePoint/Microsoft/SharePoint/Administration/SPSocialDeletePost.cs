using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class SPSocialDeletePost : SPSimpleUsageEvent
{
	internal string MBEntityType;

	internal string SiteId;

	internal string WebId;

	internal string TargetedPost;

	internal string YammerSwitchOn;

	public SPSocialDeletePost(string pMBEntityType, string pSiteId, string pWebId, string pTargetedPost, string pYammerSwitchOn)
	{
		MBEntityType = pMBEntityType;
		SiteId = pSiteId;
		WebId = pWebId;
		TargetedPost = pTargetedPost;
		YammerSwitchOn = pYammerSwitchOn;
	}

	internal SPSocialDeletePost()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("MBEntityType", MBEntityType);
		dictionary.Add("SiteId", SiteId);
		dictionary.Add("WebId", WebId);
		dictionary.Add("TargetedPost", TargetedPost);
		dictionary.Add("YammerSwitchOn", YammerSwitchOn);
		SPSimpleUsageEventLog.WriteLog("SPSocialDeletePost", dictionary);
	}

	public static void WriteLog(string pMBEntityType, string pSiteId, string pWebId, string pTargetedPost, string pYammerSwitchOn)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("MBEntityType", pMBEntityType);
		dictionary.Add("SiteId", pSiteId);
		dictionary.Add("WebId", pWebId);
		dictionary.Add("TargetedPost", pTargetedPost);
		dictionary.Add("YammerSwitchOn", pYammerSwitchOn);
		SPSimpleUsageEventLog.WriteLog("SPSocialDeletePost", dictionary);
	}
}
