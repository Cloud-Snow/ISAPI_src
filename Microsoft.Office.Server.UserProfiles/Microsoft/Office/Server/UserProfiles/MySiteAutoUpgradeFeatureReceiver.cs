using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MySiteAutoUpgradeFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(4761296u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "About to run MySiteAutoUpgradeFeatureReceiver::FeatureActivated");
		if (properties == null || properties.Feature == null)
		{
			return;
		}
		SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
		if (sPWebApplication != null && !(sPWebApplication is SPAdministrationWebApplication))
		{
			TimerJobUtility.EnsureJobDefinitionSchedule(sPWebApplication, "MySiteHostAutoUpgrade", (SPWebApplication _webApp) => new Microsoft.Office.Server.UserProfiles.MySiteHostAutoUpgradeJobDefinition(_webApp), "daily between 22:00:00 and 23:59:00", fSetSchedule: false);
			TimerJobUtility.EnsureJobDefinitionSchedule(sPWebApplication, "MySitesAutoUpgrade", (SPWebApplication _webApp) => new Microsoft.Office.Server.UserProfiles.MySitesAutoUpgradeJobDefinition(_webApp), "daily between 00:00:00 and 02:00:00", fSetSchedule: false);
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(4761297u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "About to run MySiteAutoUpgradeFeatureReceiver::FeatureDeactivating");
		if (properties != null && properties.Feature != null)
		{
			SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
			if (sPWebApplication != null && !(sPWebApplication is SPAdministrationWebApplication))
			{
				TimerJobUtility.RemoveJobDefinition<Microsoft.Office.Server.UserProfiles.MySiteHostAutoUpgradeJobDefinition>(sPWebApplication, "MySiteHostAutoUpgrade");
				TimerJobUtility.RemoveJobDefinition<Microsoft.Office.Server.UserProfiles.MySitesAutoUpgradeJobDefinition>(sPWebApplication, "MySitesAutoUpgrade");
			}
		}
	}
}
