using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles.Hybrid;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Get", "SPO365LinkSettings", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[SPCmdlet(RequireUserFarmAdmin = true, RequireUserMachineAdmin = false, RequireLocalFarmExist = true)]
internal sealed class SPO365GetLinkSettings : SPCmdlet
{
	private HybridSettingsManager m_settingsManager;

	private SPO365LinkSettings m_configuration;

	protected override void InternalProcessRecord()
	{
		m_settingsManager = new HybridSettingsManager();
		m_configuration = m_settingsManager.PersonalSiteLinkConfiguration;
		WriteObject(m_configuration);
	}
}
