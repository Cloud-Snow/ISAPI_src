using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("9048A7EC-486A-4099-825C-F05BBD0EBD8C")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class WSSProfileSyncAlertJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	[Persisted]
	private string[] m_ExcludedAccountsRegex;

	public override string JobDisplayName => StringResourceManager.GetString("Job_NormalSyncAlert_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_NormalSyncAlert_Desc");

	public override SPSchedule DefaultSchedule => new SPHourlySchedule();

	public string[] ExcludedAccountsRegex
	{
		get
		{
			return m_ExcludedAccountsRegex;
		}
		set
		{
			m_ExcludedAccountsRegex = value;
		}
	}

	public WSSProfileSyncAlertJob()
	{
	}

	internal WSSProfileSyncAlertJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
		: base(proxy, "ProfSyncAlert")
	{
	}

	public override void Execute()
	{
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.WssSyncPerDBTimerJob, new KeyValuePair<string, string>[0]);
		if (!expFeature.Enabled)
		{
			ULS.SendTraceTag(8736929u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "WSSProfileSyncAlertJob: WssSyncPerDBTimerJob flight is disabled, skipping.");
			return;
		}
		uint startTag = TaggingUtilities.ReserveTag(8736930u);
		uint successTag = TaggingUtilities.ReserveTag(8736931u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(8736960u);
		string scenarioName = "WSSSync_WSSProfileSyncAlertJob_Execute";
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		bool flag = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		ULS.SendTraceTag(8736961u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "WSSProfileSyncAlertJob: " + StringResourceManager.GetString("WSSProfileSync_Execute"));
		List<SPContentDatabase> list = new List<SPContentDatabase>();
		foreach (SPWebApplication webApplication in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
		{
			if (base.JobState.ShouldStop)
			{
				break;
			}
			if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ExcludedWebApplications.Contains(webApplication.Id))
			{
				continue;
			}
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(webApplication);
			if (proxy == null || proxy.Id != base.UserProfileApplicationProxy.Id)
			{
				continue;
			}
			foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
			{
				list.Add(contentDatabase);
			}
		}
		Microsoft.Office.Server.UserProfiles.WSSProfileSyncUtility.GenerateSyncStatistics(list);
		if ((base.HistoryEntries != null && base.HistoryEntries.Count() > 0 && base.HistoryEntries.First().Status != SPRunningJobStatus.Succeeded) || Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSortDBListByLastSyncTime))
		{
			try
			{
				ULS.SendTraceTag(8736962u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "WSSProfileSyncAlertJob: reordering content databases by their last synchronization time because the job didn't finish on the last attempt.");
				list = list.OrderBy((SPContentDatabase x) => x.LastProfileSyncTime).ToList();
				Microsoft.Office.Server.UserProfiles.WSSProfileSyncUtility.RaiseAlertIfDBsOutOfSync(base.UserProfileApplicationProxy, list);
			}
			catch (Exception ex)
			{
				flag = true;
				dictionary.Add("FailedDBReorder", ex.Message);
				ULS.SendTraceTag(8736963u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "WSSProfileSyncAlertJob: Could not reorder databases by their last synced time: {0}", new object[1] { ex.ToString() }));
			}
		}
		if (flag)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8736964u), "WSSSync_WSSProfileSyncAlertJob_Execute had Unxpected Failure(s)", dictionary);
		}
		else
		{
			sPReliabilityMonitor.Success(dictionary);
		}
	}
}
