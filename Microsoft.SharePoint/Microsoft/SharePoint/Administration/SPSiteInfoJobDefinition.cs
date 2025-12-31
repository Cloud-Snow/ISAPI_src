using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("a0cb4cfe-edf9-488f-9168-8aae408d9e15")]
internal class SPSiteInfoJobDefinition : SPContentDatabaseJobDefinition
{
	private const string LastSiteId = "LastSiteId";

	internal const string DefaultName = "job-siteinfo";

	public override string DisplayName => SPResource.GetString("TimerJobSiteInfo");

	public SPSiteInfoJobDefinition()
	{
	}

	public SPSiteInfoJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		int num = 0;
		bool flag = true;
		string value = string.Empty;
		DateTime utcNow = DateTime.UtcNow;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteInfoJob", TaggingUtilities.ReserveTag(7222928u), TaggingUtilities.ReserveTag(7222929u), TaggingUtilities.ReserveTag(7222930u), SPLogType.Diagnostic);
		try
		{
			SPUsageManager local = SPUsageManager.Local;
			if (local == null)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7222931u), "SPUsageManager for SiteInfoJob was null");
				return;
			}
			if (!local.LoggingEnabled)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7222932u), "SPUsageManager for SiteInfoJob did not have logging enabled");
				return;
			}
			SPSiteQuery sPSiteQuery = new SPSiteQuery(contentDatabase);
			sPSiteQuery.DatabaseIdStart = contentDatabase.Id;
			if (jobState["LastSiteId"] != null)
			{
				sPSiteQuery.SiteIdStart = (Guid)jobState["LastSiteId"];
			}
			SPSiteInfoCollection sPSiteInfoCollection = sPSiteQuery.Execute();
			foreach (SPSiteInfo item in sPSiteInfoCollection)
			{
				SPSiteInfoUsageEntry sPSiteInfoUsageEntry = new SPSiteInfoUsageEntry();
				sPSiteInfoUsageEntry.SiteId = item.SiteId;
				sPSiteInfoUsageEntry.ContentDBId = contentDatabase.Id;
				sPSiteInfoUsageEntry.TimeCreated = item.TimeCreated;
				sPSiteInfoUsageEntry.DiskUsed = item.DiskUsed;
				sPSiteInfoUsageEntry.DiskQuota = item.DiskQuota;
				sPSiteInfoUsageEntry.LastContentChange = item.LastContentChange;
				sPSiteInfoUsageEntry.Deleted = false;
				sPSiteInfoUsageEntry.PlatformVersion = item.PlatformVersion;
				sPSiteInfoUsageEntry.SubscriptionId = item.SiteSubscriptionId;
				sPSiteInfoUsageEntry.SiteOwnerUserLogin = item.SiteOwnerLogin;
				sPSiteInfoUsageEntry.SiteOwnerSystemUserKey = item.SiteOwnerSystemUserKey;
				sPSiteInfoUsageEntry.AuditFlags = item.AuditFlags;
				sPSiteInfoUsageEntry.TrimAuditLog = item.TrimAuditLog;
				sPSiteInfoUsageEntry.SiteSecondaryOwnerLogin = item.SiteSecondaryOwnerLogin;
				sPSiteInfoUsageEntry.ShareByEmailEnabled = (item.SiteFlags & 0x80000000u) == 2147483648u;
				sPSiteInfoUsageEntry.ShareByLinkEnabled = (item.SiteFlags & 0x4000000) == 67108864;
				sPSiteInfoUsageEntry.DocumentCount = (int)item.StorageMetrics.TotalFileCount;
				sPSiteInfoUsageEntry.SiteUrl = item.Path;
				sPSiteInfoUsageEntry.IsOneDrive = item.TemplateId == 21;
				sPSiteInfoUsageEntry.SiteOwnerName = item.SiteOwnerName;
				sPSiteInfoUsageEntry.SiteSecondaryOwnerName = item.SiteSecondaryOwnerName;
				local.LogUsage(sPSiteInfoUsageEntry);
				num++;
				jobState["LastSiteId"] = item.SiteId;
			}
		}
		catch (Exception ex)
		{
			value = ex.ToString();
			flag = false;
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7222933u), ex);
		}
		finally
		{
			jobState["LastSiteId"] = null;
		}
		int num2 = (int)(DateTime.UtcNow - utcNow).TotalSeconds;
		try
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("DataType", "AllSites");
			dictionary.Add("ContentDBId", contentDatabase.Id);
			dictionary.Add("TimerJobRunningResult", flag);
			dictionary.Add("RunningTimeInSec", num2);
			dictionary.Add("RecordNumber", num);
			dictionary.Add("ErrorMessage", value);
			SPSimpleUsageEventLog.WriteLog("StaticDataUploader", dictionary);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3732118u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "logging telemetry stream for the SiteInfo failed with an exception: {0}", ex2.ToString());
		}
		sPReliabilityMonitor.Success();
	}
}
