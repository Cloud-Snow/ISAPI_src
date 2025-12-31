using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class AddWSSProfileSyncAlertJob : Microsoft.Office.Server.Upgrade.UserProfileApplicationProxyAction
{
	public override string Description => "UserProfileApplicationProxy upgrade action to add WSSProfileSyncAlertJob.";

	public override void Upgrade()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = base.UserProfileApplicationProxy;
		if (userProfileApplicationProxy != null)
		{
			if (userProfileApplicationProxy.JobExists(typeof(Microsoft.Office.Server.UserProfiles.WSSProfileSyncAlertJob)))
			{
				base.Log.DebugTag(8736981u, "Job definition for WSSProfileSyncAlertJob already exists, so skipping registration");
				return;
			}
			base.Log.DebugTag(8736982u, "Registering job definition WSSProfileSyncAlertJob");
			userProfileApplicationProxy.InstallJob(typeof(Microsoft.Office.Server.UserProfiles.WSSProfileSyncAlertJob));
		}
		else
		{
			base.Log.DebugTag(8736983u, "Unable to get UserProfileApplicationProxy");
		}
	}
}
