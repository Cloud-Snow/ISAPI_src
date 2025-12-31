using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles.Hybrid;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Test", "SPO365LinkSettings", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[SPCmdlet(RequireUserFarmAdmin = true, RequireUserMachineAdmin = false, RequireLocalFarmExist = true)]
internal sealed class SPO365TestLinkSettings : SPCmdlet
{
	[Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true)]
	public Uri MySiteHostUrl { get; set; }

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.UserProfiles.Hybrid.SPO365LinkSettingsValidator sPO365LinkSettingsValidator = new Microsoft.Office.Server.UserProfiles.Hybrid.SPO365LinkSettingsValidator();
		sPO365LinkSettingsValidator.ValidateSite(MySiteHostUrl);
	}
}
