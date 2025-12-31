using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.AdministrationOperation;

namespace Microsoft.SharePoint.Upgrade;

[TargetSchemaVersion("4.0.25.0", FromBuild = "12.0.0.4518", ToBuild = "14.0.4730.1000")]
internal class EnsureVirtualDirectorySettings : SPIisWebSiteWssAction
{
	public override string Description => "Ensures virtual directory settings are correctly configured for a SharePoint site.";

	public override void Upgrade()
	{
		bool isAdminSite = base.WebApplication is SPAdministrationWebApplication;
		if (Microsoft.SharePoint.Administration.SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
		{
			Microsoft.SharePoint.Administration.SPProvisioningAssistant.UpgradeVirtualDirectorySettings(base.IisWebSite.InstanceId, isAdminSite);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		if (!administrationOperation.DoUpgradeVirtualDirectorySettings(base.IisWebSite.InstanceId, isAdminSite))
		{
			base.Log.ErrorTag(2467228u, string.Format(CultureInfo.InvariantCulture, "An error occured while updating the virtual directory settings for the site: {0}", new object[1] { base.IisWebSite.ServerComment }));
		}
	}
}
