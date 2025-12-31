using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("9AAE1997-DC42-41d9-9237-F472A6200DDC")]
internal sealed class ChildFarmContentSourcesJobDefinition : SPJobDefinition
{
	private static readonly string ScheduleString = "every 15 minutes between 0 and 59";

	private static readonly string LogPrefix = "Child farm content source discovery: ";

	private static readonly string ChildFarmContentSourcesJobDefinitionName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.ChildFarmContentSourcesJobDefinition_Title);

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ChildFarmContentSourcesJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ChildFarmContentSourcesJobDefinition_Description);

	public ChildFarmContentSourcesJobDefinition()
	{
	}

	internal ChildFarmContentSourcesJobDefinition(SearchService service)
		: base(ChildFarmContentSourcesJobDefinitionName, service, null, SPJobLockType.Job)
	{
		base.Schedule = SPSchedule.FromString(ScheduleString);
	}

	public override void Provision()
	{
		ULS.SendTraceTag(1684681785u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision ChildFarmContentSourcesJob: Begin ({0}).", base.IsDisabled ? "Disabled" : "Enabled");
		if (base.IsDisabled)
		{
			base.IsDisabled = false;
			Update();
		}
		ULS.SendTraceTag(1684681825u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision ChildFarmContentSourcesJob: End.");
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
		ULS.SendTraceTag(1684681826u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Beginning execution.");
		ULS.SendTraceTag(1684681839u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Executed successfully.");
	}

	internal static void EnsureInstantiated(SearchService service)
	{
		Microsoft.Office.Server.Search.Administration.ChildFarmContentSourcesJobDefinition value = service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.ChildFarmContentSourcesJobDefinition>(ChildFarmContentSourcesJobDefinitionName);
		if (null == value)
		{
			ULS.SendTraceTag(1684681840u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Creating new job.");
			value = new Microsoft.Office.Server.Search.Administration.ChildFarmContentSourcesJobDefinition(service);
			value.Update(ensure: true);
		}
	}
}
