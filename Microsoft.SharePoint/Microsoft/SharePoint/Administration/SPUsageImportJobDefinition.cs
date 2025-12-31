using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("705be74a-a0a3-4757-b54b-50b6acf9b87a")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPUsageImportJobDefinition : SPJobDefinition
{
	private static string s_defaultJobName = "job-usage-log-file-import";

	private static bool s_Initialized = false;

	public override string DisplayName => SPResource.GetString("SPUsageImportJobDefinitionTitle");

	public override string Description => SPResource.GetString("SPUsageImportJobDefinitionDescription");

	public static string DefaultJobName => s_defaultJobName;

	public SPUsageImportJobDefinition()
	{
	}

	public SPUsageImportJobDefinition(SPUsageService service)
		: base(DefaultJobName, service, null, SPJobLockType.None)
	{
		base.Schedule = new SPMinuteSchedule
		{
			Interval = 5,
			BeginSecond = 37
		};
	}

	public override void Execute(Guid targetInstanceId)
	{
		ULS.SendTraceTag(943010165u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Medium, "Begin usage service data import job.");
		Ensure();
		SPUsageServiceInstance serviceInstance = SPUsageServiceInstance.GetServiceInstance(SPServer.Local);
		if (null == serviceInstance)
		{
			ULS.SendTraceTag(943010166u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.High, "Skipping usage log import on server '{0}' because the Usage Service is not provisioned on this server.", Environment.MachineName);
			ULSEvent.eventWSSUsageWarning_ss.Send(string.Format(CultureInfo.InvariantCulture, "Unable to find the Usage Service running on {0}. Ensure that this service has been started on this server using the Monitoring->Usage Logging page in the SharePoint Central Administration site.", new object[1] { Environment.MachineName }));
			return;
		}
		ThreadPriority priority = Thread.CurrentThread.Priority;
		if (priority != ThreadPriority.BelowNormal)
		{
			Thread.CurrentThread.Priority = ThreadPriority.BelowNormal;
		}
		serviceInstance.UsageLogImporter.ImportUsageData();
		if (priority != ThreadPriority.BelowNormal)
		{
			Thread.CurrentThread.Priority = priority;
		}
		ULS.SendTraceTag(943010167u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Medium, "End usage service data import job.");
	}

	private void Ensure()
	{
		if (!s_Initialized)
		{
			EnsureUsage();
			s_Initialized = true;
		}
	}

	private void EnsureUsage()
	{
		SPUsageService local = SPUsageService.Local;
		if (!(null != local))
		{
			return;
		}
		foreach (SPServiceApplication application in local.Applications)
		{
			try
			{
				SPUsageApplication sPUsageApplication = application as SPUsageApplication;
				if (sPUsageApplication != null)
				{
					sPUsageApplication.ProvisionProviders(enableAll: false);
				}
			}
			catch
			{
				ULS.SendTraceTag(1667772533u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Medium, "Skipping ensuring UsageApplication");
			}
		}
	}
}
