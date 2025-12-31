using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class ProjectLicenseCheckLog : SPSimpleUsageEvent
{
	internal string Method;

	internal string LicenseName;

	internal Guid SiteId;

	public ProjectLicenseCheckLog(string pMethod, string pLicenseName, Guid pSiteId)
	{
		Method = pMethod;
		LicenseName = pLicenseName;
		SiteId = pSiteId;
	}

	internal ProjectLicenseCheckLog()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Method", Method);
		dictionary.Add("LicenseName", LicenseName);
		dictionary.Add("SiteId", SiteId);
		SPSimpleUsageEventLog.WriteLog("ProjectLicenseCheckLog", dictionary);
	}

	public static void WriteLog(string pMethod, string pLicenseName, Guid pSiteId)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Method", pMethod);
		dictionary.Add("LicenseName", pLicenseName);
		dictionary.Add("SiteId", pSiteId);
		SPSimpleUsageEventLog.WriteLog("ProjectLicenseCheckLog", dictionary);
	}
}
