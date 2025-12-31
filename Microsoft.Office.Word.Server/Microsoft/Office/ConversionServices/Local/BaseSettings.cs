using System;
using System.Collections.Generic;
using Microsoft.Office.Web.Common;

namespace Microsoft.Office.ConversionServices.Local;

internal static class BaseSettings
{
	internal static Dictionary<string, SharepointSetting> Settings = new Dictionary<string, SharepointSetting>(StringComparer.OrdinalIgnoreCase)
	{
		{
			"BaseDocumentCacheTimeOutInSeconds",
			new SharepointSetting(OfficeServiceType.Common, "300", typeof(int), "Time period for which a document is cached in base document cache after calls to CheckDocumentInfo() and PinUser().", "False")
		},
		{
			"AdsAreEnabled",
			new SharepointSetting(OfficeServiceType.Common, "False", typeof(bool), "Whether ads are enabled in various environments", "False")
		},
		{
			"BrowserUlsIsEnabled",
			new SharepointSetting(OfficeServiceType.Common, "True", typeof(bool), "The switch to turn on/off Browser ULS data collection", "False")
		},
		{
			"BrowserUlsTraceLevel",
			new SharepointSetting(OfficeServiceType.Common, "50", typeof(int), "Trace Level that should be collected (and higher levels) for browser ULS in SHIP May be overridden by client code Error (aka Unexpected)    =  10 Warning (aka Monitorable) =  15 Info (aka Medium)         =  50 Verbose                   = 100 Spam (aka VerboseEx)      = 200", "False")
		},
		{
			"BrowserUlsTraceLevelDebug",
			new SharepointSetting(OfficeServiceType.Common, "100", typeof(int), "Trace Level that should be collected (and higher levels) for browser ULS in DEBUG. May be overridden by client code Error (aka Unexpected)    =  10 Warning (aka Monitorable) =  15 Info (aka Medium)         =  50 Verbose                   = 100 Spam (aka VerboseEx)      = 200", "False")
		},
		{
			"BSqmDispatcherUrl",
			new SharepointSetting(OfficeServiceType.Common, "WsaUpload.ashx", typeof(string), "The relative URL or the HTTP Handler accepting BSQM uploads", "False")
		},
		{
			"BSqmIsOptedIn",
			new SharepointSetting(OfficeServiceType.Common, "@@BrowserCEIPEnabled@@", typeof(string), "The switch to turn on/off Browser SQM data collection", "False")
		},
		{
			"ForceAuthIsEnabled",
			new SharepointSetting(OfficeServiceType.Common, "True", typeof(bool), "Enables or disables redirecting the user to a sign in page when an \"auth\" parameter is specified and the user is not already authenticated (unless a \"nf=1\" parameter, which means do not force authentication, is specified).", "False")
		},
		{
			"OrgIdNoSurpriseIsEnabled",
			new SharepointSetting(OfficeServiceType.Common, "False", typeof(bool), "Enables or disables the OrgID no surprise feature on the office.com start pages.", "False")
		},
		{
			"PageStatsDisabled",
			new SharepointSetting(OfficeServiceType.Common, "False", typeof(bool), "The flag to indicate that PageStats feature is disabled and should never run.", "False")
		},
		{
			"SessionIdCookieExpiryInMinutes",
			new SharepointSetting(OfficeServiceType.Common, "0", typeof(int), "Determines the life time of the session id cookie. Specified in minutes.", "False")
		},
		{
			"TimerThresholdLogger_ThresholdInMilliseconds",
			new SharepointSetting(OfficeServiceType.Common, "1000", typeof(uint), "Time in milliseconds beyond which TimerThresholdLogger should log a message", "False")
		},
		{
			"OfficeOnlineConfigURL",
			new SharepointSetting(OfficeServiceType.Box4, "http://r.office.microsoft.com/r/rlidClientConfig", typeof(string), "Office Online Config web service URL", "False")
		},
		{
			"Proxy",
			new SharepointSetting(OfficeServiceType.Box4, "", typeof(string), "Proxy server URL for requests outside of the current network (Office Online web site)", "True")
		},
		{
			"ApplicationManagerIsEnabled",
			new SharepointSetting(OfficeServiceType.RenderingService, "True", typeof(bool), "The switch to turn application manager on/off in the datacenter", "False")
		},
		{
			"RoamingSettingsToRoamingSkyDriveIntegrationPath",
			new SharepointSetting(OfficeServiceType.RoamingSettings, "/rssi/DsiNotifySkyDrive.svc", typeof(string), "The Path to use when RoamingSettings calls the RoamingSkyDriveIntegration service", "False")
		},
		{
			"RoamingSettingsToRoamingSkyDriveIntegrationPort",
			new SharepointSetting(OfficeServiceType.RoamingSettings, "573", typeof(int), "The Port to use when RoamingSettings calls the RoamingSkyDriveIntegration service", "False")
		},
		{
			"SampleServiceSleepDelay",
			new SharepointSetting(OfficeServiceType.Sample, "300", typeof(uint), "How long the sample service should sleep between updates (in seconds)", "False")
		}
	};
}
