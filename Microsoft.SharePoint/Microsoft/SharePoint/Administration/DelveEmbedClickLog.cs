using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class DelveEmbedClickLog : SPSimpleUsageEvent
{
	internal Guid DelveEmbedId;

	internal string TargetUrl;

	internal string LinkType;

	internal bool Redirected;

	public DelveEmbedClickLog(Guid pDelveEmbedId, string pTargetUrl, string pLinkType, bool pRedirected)
	{
		DelveEmbedId = pDelveEmbedId;
		TargetUrl = pTargetUrl;
		LinkType = pLinkType;
		Redirected = pRedirected;
	}

	internal DelveEmbedClickLog()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DelveEmbedId", DelveEmbedId);
		dictionary.Add("TargetUrl", TargetUrl);
		dictionary.Add("LinkType", LinkType);
		dictionary.Add("Redirected", Redirected);
		SPSimpleUsageEventLog.WriteLog("DelveEmbedClickLog", dictionary);
	}

	public static void WriteLog(Guid pDelveEmbedId, string pTargetUrl, string pLinkType, bool pRedirected)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DelveEmbedId", pDelveEmbedId);
		dictionary.Add("TargetUrl", pTargetUrl);
		dictionary.Add("LinkType", pLinkType);
		dictionary.Add("Redirected", pRedirected);
		SPSimpleUsageEventLog.WriteLog("DelveEmbedClickLog", dictionary);
	}
}
