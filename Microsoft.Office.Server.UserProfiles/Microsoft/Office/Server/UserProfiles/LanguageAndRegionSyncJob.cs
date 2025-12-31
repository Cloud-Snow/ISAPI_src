using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class LanguageAndRegionSyncJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	private DateTime m_lastExceptionTime = DateTime.MinValue;

	public override string JobDisplayName => StringResourceManager.GetString("Job_LanguageAndRegionSync_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_LanguageAndRegionSync_Desc");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 1;
			return sPMinuteSchedule;
		}
	}

	public LanguageAndRegionSyncJob()
	{
	}

	internal LanguageAndRegionSyncJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
		: base(proxy, "LanguageAndRegionSync")
	{
	}

	public override void Execute()
	{
		bool flag = DateTime.UtcNow.Subtract(m_lastExceptionTime).Minutes >= 60;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(2212897u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", "In Language and Region Sync execute with profile application proxy {0}.", base.UserProfileApplicationProxy.Name);
		}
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
				if (base.JobState.ShouldStop)
				{
					break;
				}
				if (contentDatabase.IsReadOnly)
				{
					ULS.SendTraceTag(2212898u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Language and Region Sync is skipping content database {0} because it is readonly", contentDatabase.Id.ToString());
					continue;
				}
				try
				{
					Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer contentDBSynchronizer = new Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer(Microsoft.Office.Server.UserProfiles.LogObj.ELogType.LanguageAndRegionSyncLog, contentDatabase, base.JobState, Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion, null, null);
					contentDBSynchronizer.SynchContentDB();
				}
				catch (Exception ex)
				{
					if (flag)
					{
						if (!(ex is UserProfileException) && !(ex is SqlException))
						{
							ULS.SendExceptionTag(2212899u, ULSCat.msoulscat_SPS_UserProfiles, ex);
						}
						m_lastExceptionTime = DateTime.UtcNow;
					}
					ULS.SendTraceTag(2212928u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Language and Region Sync failed for content database {0}", contentDatabase.Name);
				}
			}
		}
	}
}
