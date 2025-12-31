using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class UserEngagement : SPSimpleUsageEvent
{
	internal string EngagementName;

	internal string UserAgent;

	internal string Properties;

	internal string UserKey;

	internal Guid EngagementId;

	internal string LogType;

	internal long Duration;

	internal string Source;

	internal string ClientLanguage;

	internal string ServerLanguage;

	internal string SiteId;

	internal string WebId;

	internal string ListId;

	public UserEngagement(string pEngagementName, string pUserAgent, string pProperties, string pUserKey, Guid pEngagementId, string pLogType, long pDuration, string pSource, string pClientLanguage, string pServerLanguage, string pSiteId, string pWebId, string pListId)
	{
		EngagementName = pEngagementName;
		UserAgent = pUserAgent;
		Properties = pProperties;
		UserKey = pUserKey;
		EngagementId = pEngagementId;
		LogType = pLogType;
		Duration = pDuration;
		Source = pSource;
		ClientLanguage = pClientLanguage;
		ServerLanguage = pServerLanguage;
		SiteId = pSiteId;
		WebId = pWebId;
		ListId = pListId;
	}

	internal UserEngagement()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("EngagementName", EngagementName);
		dictionary.Add("UserAgent", UserAgent);
		dictionary.Add("Properties", Properties);
		dictionary.Add("UserKey", UserKey);
		dictionary.Add("EngagementId", EngagementId);
		dictionary.Add("LogType", LogType);
		dictionary.Add("Duration", Duration);
		dictionary.Add("Source", Source);
		dictionary.Add("ClientLanguage", ClientLanguage);
		dictionary.Add("ServerLanguage", ServerLanguage);
		dictionary.Add("SiteId", SiteId);
		dictionary.Add("WebId", WebId);
		dictionary.Add("ListId", ListId);
		SPSimpleUsageEventLog.WriteLog("UserEngagement", dictionary);
	}

	public static void WriteLog(string pEngagementName, string pUserAgent, string pProperties, string pUserKey, Guid pEngagementId, string pLogType, long pDuration, string pSource, string pClientLanguage, string pServerLanguage, string pSiteId, string pWebId, string pListId)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("EngagementName", pEngagementName);
		dictionary.Add("UserAgent", pUserAgent);
		dictionary.Add("Properties", pProperties);
		dictionary.Add("UserKey", pUserKey);
		dictionary.Add("EngagementId", pEngagementId);
		dictionary.Add("LogType", pLogType);
		dictionary.Add("Duration", pDuration);
		dictionary.Add("Source", pSource);
		dictionary.Add("ClientLanguage", pClientLanguage);
		dictionary.Add("ServerLanguage", pServerLanguage);
		dictionary.Add("SiteId", pSiteId);
		dictionary.Add("WebId", pWebId);
		dictionary.Add("ListId", pListId);
		SPSimpleUsageEventLog.WriteLog("UserEngagement", dictionary);
	}
}
