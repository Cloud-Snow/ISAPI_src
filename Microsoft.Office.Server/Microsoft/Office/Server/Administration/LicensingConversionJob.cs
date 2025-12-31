using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Guid("52268013-F5BA-45E7-9DE1-05B26C6321B4")]
internal sealed class LicensingConversionJob : ConversionJob
{
	internal const string DefaultName = "job-licensingconversion";

	public override string DisplayName => StringResourceManager.GetString("LicensingConversionJobTitle");

	public override string Description => StringResourceManager.GetString("LicensingConversionJobDescription");

	public LicensingConversionJob()
	{
	}

	internal LicensingConversionJob(SPService service)
		: base("job-licensingconversion", service)
	{
	}

	public override void Execute(SPJobState jobState)
	{
		ULS.SendTraceTag(929462126u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Executing the Trial Conversion Job.");
		Licensing.ConvertTrialToLicensed();
		Licensing.SyncConfigurationDatabase();
		SetupLicensing.UpdateRegisteredLicenseTypeFromTrialToLicensed();
		base.Execute(jobState);
		ULS.SendTraceTag(929462127u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Successfully executed the Trial Conversion Job.");
	}

	internal static SPJobDefinition RegisterToRunNow(Guid fromProduct, Guid toProduct)
	{
		SPJobDefinition sPJobDefinition = null;
		SPFarm local = SPFarm.Local;
		if (local != null)
		{
			SPService value = local.Services.GetValue<OfficeServerService>();
			if (value != null)
			{
				ULS.SendTraceTag(929462128u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Register one-time Trial License Conversion job");
				LicensingConversionJob licensingConversionJob = new LicensingConversionJob(value);
				licensingConversionJob.Schedule = new SPOneTimeSchedule(DateTime.Now);
				licensingConversionJob.FromProduct = fromProduct;
				licensingConversionJob.ToProduct = toProduct;
				licensingConversionJob.Update();
				ULS.SendTraceTag(929462129u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "One-time Trial License Conversion Job registered");
				return licensingConversionJob;
			}
			ULS.SendTraceTag(929462130u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Office Server service not found in farm.");
			throw new InvalidOperationException(StringResourceManager.GetString("OfficeServerServiceNotFound"));
		}
		ULS.SendTraceTag(929462131u, ULSCat.msoulscat_OSRV_SetupUpgrade, ULSTraceLevel.High, "Server farm not found.");
		throw new InvalidOperationException(StringResourceManager.GetString("LocalServerFarmNotFound"));
	}
}
