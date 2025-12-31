using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.CommandLine;

internal class SyncCommands : CommandBase
{
	private string k_strSweepTimingParam = "sweeptiming";

	private string k_strSyncTimingParam = "synctiming";

	private string k_strExcludeWebAppList = "excludewebapps";

	private string k_strListOldDatabases = "listolddatabases";

	private string k_strDeleteOldDatabase = "deleteolddatabases";

	private string k_strIgnoreIsActiveFlag = "ignoreisactive";

	public override string HelpMessage => "   {-ExcludeWebApps <web applications> |\r\n            -SyncTiming <schedule(M/H/D:value)> |\r\n            -SweepTiming <schedule(M/H/D:value)> |\r\n            -ListOldDatabases <days> |\r\n            -DeleteOldDatabases <days> |\r\n            -IgnoreIsActive <0 or 1>}";

	public override void MakeDefaultParameters()
	{
		base.Parameters.Add(k_strExcludeWebAppList, new Parameter(k_strExcludeWebAppList, new Field(null, required: false), new WebApplicationsListValidator()));
		base.Parameters.Add(k_strSyncTimingParam, new Parameter(k_strSyncTimingParam, new Field(null, required: false), new ScheduleValidator()));
		base.Parameters.Add(k_strSweepTimingParam, new Parameter(k_strSweepTimingParam, new Field(null, required: false), new ScheduleValidator()));
		base.Parameters.Add(k_strListOldDatabases, new Parameter(k_strListOldDatabases, new Field(null, required: false), new IntegerValidator()));
		base.Parameters.Add(k_strDeleteOldDatabase, new Parameter(k_strDeleteOldDatabase, new Field(null, required: false), new IntegerValidator()));
		base.Parameters.Add(k_strIgnoreIsActiveFlag, new Parameter(k_strIgnoreIsActiveFlag, new Field(null, required: false), new IntegerValidator()));
	}

	private T GetParamValue<T>(string strParam)
	{
		Parameter parameter = base.Parameters[strParam];
		string value = parameter.GetValue();
		if (value == null)
		{
			return default(T);
		}
		object obj = parameter.Validator.ValidatedValue(value);
		if (obj is T)
		{
			return (T)obj;
		}
		return default(T);
	}

	public override void Execute()
	{
		m_Outcome = Result.Success;
		try
		{
			SPSchedule paramValue = GetParamValue<SPSchedule>(k_strSweepTimingParam);
			SPSchedule paramValue2 = GetParamValue<SPSchedule>(k_strSyncTimingParam);
			int? paramValue3 = GetParamValue<int?>(k_strListOldDatabases);
			int? paramValue4 = GetParamValue<int?>(k_strDeleteOldDatabase);
			int? paramValue5 = GetParamValue<int?>(k_strIgnoreIsActiveFlag);
			string value = base.Parameters[k_strExcludeWebAppList].GetValue();
			ProcessScheduleParams(value, paramValue, paramValue2);
			ProcessStaleDataParams(paramValue3, paramValue4);
			ProcessConfigurationParams(paramValue5);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1869313635u, ULSCat.msoulscat_synccommands_cs, ex);
			m_Outcome = Result.Error;
		}
	}

	private static void ProcessConfigurationParams(int? ignoreIsActive)
	{
		if (!ignoreIsActive.HasValue)
		{
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileService service = Microsoft.Office.Server.Administration.UserProfileService.Service;
		foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in service.Applications)
		{
			application.IgnoreIsActiveFlag = ignoreIsActive > 0;
			application.Update();
		}
	}

	private void ProcessStaleDataParams(int? daysOldDatabases, int? daysDeleteOldDatabases)
	{
		if (daysOldDatabases.HasValue)
		{
			foreach (SPWebApplication webApplication in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
			{
				foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
				{
					DateTime lastProfileSyncTime = contentDatabase.LastProfileSyncTime;
					if (DateTime.UtcNow.Subtract(lastProfileSyncTime).Days >= daysOldDatabases)
					{
						m_OutputBuilder.AppendFormat(CultureInfo.InstalledUICulture, StringResourceManager.GetString("SyncCommandLine_ListOldDBs_OldDBRowFormat") + "\n", new object[2] { contentDatabase.Id, lastProfileSyncTime });
					}
				}
				m_OutputBuilder.AppendLine();
			}
		}
		if (!daysDeleteOldDatabases.HasValue)
		{
			return;
		}
		foreach (SPWebApplication webApplication2 in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(webApplication2);
			foreach (SPContentDatabase contentDatabase2 in webApplication2.ContentDatabases)
			{
				DateTime lastProfileSyncTime2 = contentDatabase2.LastProfileSyncTime;
				if (DateTime.UtcNow.Subtract(lastProfileSyncTime2).Days >= daysDeleteOldDatabases)
				{
					WSSProfileSynch.ClearSyncDataForContentDatabase(contentDatabase2, proxy);
					m_OutputBuilder.AppendFormat(CultureInfo.InvariantCulture, StringResourceManager.GetString("SyncCommandLine_DeleteInformationForDB") + "\n", new object[1] { contentDatabase2.Id });
				}
			}
		}
		ULSEvent.eventSpsSyncCommandLine.Send(string.Format(CultureInfo.InvariantCulture, "-deleteolddatabases {0}", new object[1] { daysDeleteOldDatabases }));
	}

	private void ProcessScheduleParams(string multipleWebAppUrls, SPSchedule sweepSchedule, SPSchedule syncSchedule)
	{
		Microsoft.Office.Server.Administration.UserProfileServiceProxy serviceProxy = Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy;
		if (multipleWebAppUrls != null)
		{
			SPWebApplication[] array = (SPWebApplication[])base.Parameters[k_strExcludeWebAppList].Validator.ValidatedValue(multipleWebAppUrls);
			List<Guid> list = new List<Guid>();
			ULSEvent.eventSpsSyncCommandLine.Send(string.Format(CultureInfo.InvariantCulture, "-excludewebapps {0}", new object[1] { multipleWebAppUrls }));
			if (array != null)
			{
				SPWebApplication[] array2 = array;
				foreach (SPWebApplication sPWebApplication in array2)
				{
					list.Add(sPWebApplication.Id);
				}
			}
			serviceProxy.ExcludedWebApplications = list;
			serviceProxy.Update();
		}
		if (syncSchedule != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in serviceProxy.ApplicationProxies)
			{
				Microsoft.Office.Server.UserProfiles.WSSProfileSyncJob job = applicationProxy.GetJob<Microsoft.Office.Server.UserProfiles.WSSProfileSyncJob>();
				if (job != null)
				{
					job.Schedule = syncSchedule;
					job.Update();
				}
			}
		}
		if (sweepSchedule == null)
		{
			return;
		}
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy2 in serviceProxy.ApplicationProxies)
		{
			Microsoft.Office.Server.UserProfiles.WSSSweepSyncJob job2 = applicationProxy2.GetJob<Microsoft.Office.Server.UserProfiles.WSSSweepSyncJob>();
			if (job2 != null)
			{
				job2.Schedule = sweepSchedule;
				job2.Update();
			}
		}
	}
}
