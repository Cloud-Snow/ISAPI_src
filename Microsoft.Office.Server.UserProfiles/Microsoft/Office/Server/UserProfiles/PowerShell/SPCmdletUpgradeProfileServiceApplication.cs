using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Upgrade", "SPProfileServiceApplication", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletUpgradeProfileServiceApplication : SPCmdlet
{
	private SPServiceApplicationPipeBind m_ServiceApplication;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPServiceApplicationPipeBind Identity
	{
		get
		{
			return m_ServiceApplication;
		}
		set
		{
			m_ServiceApplication = value;
		}
	}

	protected override void InternalValidate()
	{
		SPServiceApplication sPServiceApplication = Identity.Read();
		if (null == sPServiceApplication || !(sPServiceApplication is Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = Identity.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
		if (ShouldProcess(userProfileApplication.ToString()))
		{
			SPManager.Instance.RunUpgradeSession(userProfileApplication.ProfileDatabase, bRecursive: true);
			SPManager.Instance.RunUpgradeSession(userProfileApplication.SocialDatabase, bRecursive: true);
			SPManager.Instance.RunUpgradeSession(userProfileApplication, bRecursive: true);
		}
	}
}
