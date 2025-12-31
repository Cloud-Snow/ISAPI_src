using System;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Guid("03475AB2-4923-436e-BE96-B2837035E7CE")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true, ApplyToMembers = false)]
internal sealed class LicensingJob : SPJobDefinition
{
	internal const string DefaultName = "job-licensing";

	public override string Description => StringResourceManager.GetString("LicensingJobDescription");

	public override string DisplayName => StringResourceManager.GetString("LicensingJobTitle");

	public LicensingJob()
	{
	}

	internal LicensingJob(string name, SPService service)
		: base(name, service, null, SPJobLockType.None)
	{
	}

	public override void Execute(Guid targetInstanceId)
	{
		Licensing.SyncConfigurationDatabase();
	}

	internal static void Register()
	{
		SPFarm local = SPFarm.Local;
		if (local != null)
		{
			SPService value = local.Services.GetValue<OfficeServerService>();
			if (value != null)
			{
				LicensingJob value2 = value.JobDefinitions.GetValue<LicensingJob>("job-licensing");
				if (value2 == null)
				{
					ULS.SendTraceTag(913336937u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Register Licensing job", null);
					value2 = new LicensingJob("job-licensing", value);
					value2.Schedule = new SPHourlySchedule();
					value2.Update();
					ULS.SendTraceTag(913336938u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Licensing Job registered", null);
				}
				return;
			}
			ULS.SendTraceTag(926447975u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Office Server service not found in farm.");
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_LicensingJob_cs0"));
		}
		ULS.SendTraceTag(913336940u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Local farm not found.");
		throw new InvalidOperationException(StringResourceManager.GetString("Exception_LicensingJob_cs1"));
	}

	internal static void Unregister()
	{
		SPFarm local = SPFarm.Local;
		if (!(local != null))
		{
			return;
		}
		SPService value = local.Services.GetValue<OfficeServerService>();
		if (value != null)
		{
			LicensingJob value2 = value.JobDefinitions.GetValue<LicensingJob>("job-licensing");
			if (value2 != null)
			{
				ULS.SendTraceTag(913336941u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Unregistering Licensing Synchronizer timer job.");
				value2.Delete();
				ULS.SendTraceTag(913336942u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Unregistered Licensing Synchronizer timer job.");
			}
		}
	}
}
