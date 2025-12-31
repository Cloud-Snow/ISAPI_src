using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal sealed class HealthStatUpdateJobDefinition : SPJobDefinition
{
	private static readonly string ScheduleString = "every 1 minutes between 0 and 59";

	private static readonly string LogPrefix = "Health statistics updating job: ";

	private static readonly string HealthStatUpdateJobDefinitionName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.HealthStatUpdateJobDefinition_Title);

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.HealthStatUpdateJobDefinition_Title);

	public HealthStatUpdateJobDefinition()
	{
	}

	internal HealthStatUpdateJobDefinition(SearchService service)
		: base(HealthStatUpdateJobDefinitionName, service, null, SPJobLockType.Job)
	{
		base.Schedule = SPSchedule.FromString(ScheduleString);
	}

	public override void Provision()
	{
		ULS.SendTraceTag(1684829752u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision HealthStatUpdateJob: Begin ({0}).", base.IsDisabled ? "Disabled" : "Enabled");
		if (base.IsDisabled)
		{
			base.IsDisabled = false;
			Update();
		}
		ULS.SendTraceTag(1684829753u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision HealthStatUpdateJob: End.");
	}

	public override void Unprovision()
	{
		if (!base.IsDisabled)
		{
			base.IsDisabled = true;
			Update();
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		if (base.Status != SPObjectStatus.Online || base.Service.Status != SPObjectStatus.Online || base.IsDisabled)
		{
			ULS.SendTraceTag(1684830000u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "completing without doing anything since it is either not online or disabled");
			return;
		}
		TraceDiagnosticsProvider traceDiagnosticsProvider = new TraceDiagnosticsProvider();
		traceDiagnosticsProvider.UpdateServiceApplicationHealthStats();
	}

	internal static void ProvisionJob(SearchService service)
	{
		Microsoft.Office.Server.Search.Monitoring.HealthStatUpdateJobDefinition value = service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Monitoring.HealthStatUpdateJobDefinition>(HealthStatUpdateJobDefinitionName);
		if (value == null)
		{
			ULS.SendTraceTag(1684830001u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Creating new job.");
			value = new Microsoft.Office.Server.Search.Monitoring.HealthStatUpdateJobDefinition(service);
			value.Update(ensure: true);
		}
	}
}
