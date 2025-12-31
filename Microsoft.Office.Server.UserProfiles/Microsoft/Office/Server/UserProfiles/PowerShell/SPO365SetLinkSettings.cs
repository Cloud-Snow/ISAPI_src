using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles.Hybrid;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Set", "SPO365LinkSettings", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[SPCmdlet(RequireUserFarmAdmin = true, RequireUserMachineAdmin = false, RequireLocalFarmExist = true)]
internal sealed class SPO365SetLinkSettings : SPCmdlet
{
	private HybridSettingsManager m_settingsManager;

	private SPO365LinkSettings m_configuration;

	[AllowEmptyString]
	[Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true)]
	public string MySiteHostUrl { get; set; }

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
	public string[] Audiences { get; set; }

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
	public bool RedirectSites { get; set; }

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
	public bool HybridAppLauncherEnabled { get; set; }

	protected override void InternalProcessRecord()
	{
		m_settingsManager = new HybridSettingsManager();
		m_configuration = m_settingsManager.PersonalSiteLinkConfiguration;
		m_configuration.MySiteHostUrl = MySiteHostUrl;
		m_configuration.Audiences.Clear();
		if (Audiences != null)
		{
			string[] audiences = Audiences;
			foreach (string item in audiences)
			{
				m_configuration.Audiences.Add(item);
			}
		}
		m_configuration.RedirectSites = RedirectSites;
		m_configuration.HybridAppLauncherEnabled = HybridAppLauncherEnabled;
		m_configuration.Save();
		WriteObject(m_configuration);
	}
}
