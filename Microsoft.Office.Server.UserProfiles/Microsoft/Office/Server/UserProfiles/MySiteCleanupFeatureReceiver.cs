using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MySiteCleanupFeatureReceiver : SPFeatureReceiver
{
	private const string k_schedulerSchedule = "daily between 01:00:00 and 06:00:00";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1869048690u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Installing MySite Cleanup Feature");
		SPService value = SPFarm.Local.Services.GetValue<SPWebService>(string.Empty);
		ULS.SendTraceTag(1869048691u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Configuring MySiteCleanup");
		Microsoft.Office.Server.UserProfiles.MySiteCleanupJob mySiteCleanupJob = value.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.MySiteCleanupJob>(Microsoft.Office.Server.UserProfiles.MySiteCleanupJob.DefaultJobName);
		if (mySiteCleanupJob == null)
		{
			mySiteCleanupJob = new Microsoft.Office.Server.UserProfiles.MySiteCleanupJob(value);
		}
		else
		{
			ULS.SendTraceTag(1712259u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySite Cleanup Job is already installed/");
		}
		mySiteCleanupJob.Schedule = SPSchedule.FromString("daily between 01:00:00 and 06:00:00");
		mySiteCleanupJob.Update();
		ULS.SendTraceTag(1869048692u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Successfully installed MySite Cleanup Feature");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1869048693u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Uninstalling MySite Cleanup Feature");
		SPService value = SPFarm.Local.Services.GetValue<SPWebService>(string.Empty);
		Microsoft.Office.Server.UserProfiles.MySiteCleanupJob value2 = value.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.MySiteCleanupJob>(Microsoft.Office.Server.UserProfiles.MySiteCleanupJob.DefaultJobName);
		if (value2 != null)
		{
			value.JobDefinitions.Remove(value2.Id);
		}
		else
		{
			ULS.SendTraceTag(1869048930u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Skipping uninstall of MySiteCleanupScheduler because it doesn't appear to be installed.");
		}
		ULS.SendTraceTag(1869048935u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySite Cleanup Feature Uninstalled");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MySiteCleanupFeatureReceiver()
	{
	}
}
