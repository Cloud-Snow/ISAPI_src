using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.AdministrationOperation;

namespace Microsoft.SharePoint.Upgrade;

[TargetSchemaVersion("4.0.1.0", FromBuild = "12.0.0.4518", ToBuild = "13.0.1616.1000")]
internal class MajorVersionChangeIisSitePathFixUp : SPIisWebSiteWssAction
{
	public override string Description => "Fix the virtual directories to point to the latest version setup path.";

	public override void Upgrade()
	{
		bool adminSite = base.WebApplication is SPAdministrationWebApplication;
		if (Microsoft.SharePoint.Administration.SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
		{
			Microsoft.SharePoint.Administration.SPUpgradeAssistant.MajorIisWebSiteFixUp(base.IisWebSite.InstanceId, adminSite);
			return;
		}
		SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
		if (administrationOperation.DoMajorIisWebSiteFixUp(base.IisWebSite.InstanceId, adminSite))
		{
			return;
		}
		throw new SPUpgradeException(string.Format(CultureInfo.InvariantCulture, "DoMajorIisWebSiteFixUp {0} failed.", new object[1] { base.IisWebSite.InstanceId }));
	}
}
