using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Guid("9B3997E1-F738-42E6-BE03-1A7070BC229D")]
internal sealed class ApplicationServerAdministrationServiceJob : SPAdministrationServiceJobDefinition
{
	internal const string DefaultName = "job-application-server-admin-service";

	public override string DisplayName => StringResourceManager.GetString("ApplicationServerAdministrationServiceJobTitle");

	public override string Description => StringResourceManager.GetString("ApplicationServerAdministrationServiceJobDescription");

	public ApplicationServerAdministrationServiceJob()
	{
	}

	internal ApplicationServerAdministrationServiceJob(SPService service)
		: base("job-application-server-admin-service", service, null, SPJobLockType.None)
	{
	}

	public override void Execute(Guid targetInstanceId)
	{
		ULS.SendTraceTag(929461873u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Verbose, "Begin ApplicationServerAdministrationServiceJob.Execute.");
		try
		{
			ApplicationServerJob.ProvisionLocalSharedServiceInstances(isAdministrationServiceJob: true);
		}
		finally
		{
			ULS.SendTraceTag(929461874u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Verbose, "End ApplicationServerAdministrationServiceJob.Execute");
		}
	}

	internal static ApplicationServerAdministrationServiceJob GetInstance(SPFarm farm)
	{
		if (null == farm)
		{
			return null;
		}
		ApplicationServerAdministrationServiceJob result = null;
		SPService value = SPFarm.Local.Services.GetValue<OfficeServerService>();
		if (null != value)
		{
			result = value.JobDefinitions.GetValue<ApplicationServerAdministrationServiceJob>("job-application-server-admin-service");
		}
		return result;
	}

	internal static void Register()
	{
		SPFarm local = SPFarm.Local;
		if (null != local)
		{
			SPService value = local.Services.GetValue<OfficeServerService>();
			if (null != value)
			{
				ApplicationServerAdministrationServiceJob value2 = value.JobDefinitions.GetValue<ApplicationServerAdministrationServiceJob>("job-application-server-admin-service");
				if (null == value2)
				{
					ULS.SendTraceTag(929461875u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Registering Office application server administration service timer job.");
					SPSchedule schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
					value2 = new ApplicationServerAdministrationServiceJob(value);
					value2.Schedule = schedule;
					value2.Update();
					ULS.SendTraceTag(929461876u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Registered Office application server administration service timer job.");
				}
				return;
			}
			ULS.SendTraceTag(929461877u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Office Server service not found in farm.");
			throw new InvalidOperationException(StringResourceManager.GetString("OfficeServerServiceNotFound"));
		}
		ULS.SendTraceTag(929461878u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Local farm not found.");
		throw new InvalidOperationException(StringResourceManager.GetString("LocalFarmNotFound"));
	}

	internal static void Unregister()
	{
		SPFarm local = SPFarm.Local;
		if (!(null != local))
		{
			return;
		}
		SPService value = local.Services.GetValue<OfficeServerService>();
		if (null != value)
		{
			ApplicationServerAdministrationServiceJob value2 = value.JobDefinitions.GetValue<ApplicationServerAdministrationServiceJob>("job-application-server-admin-service");
			if (null != value2)
			{
				ULS.SendTraceTag(929461879u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Unregistering Office application server administration service timer job '{0}'.", value2.Name);
				value2.Delete();
				ULS.SendTraceTag(929461880u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Unregistered Office application administration service server timer job.");
			}
		}
	}
}
