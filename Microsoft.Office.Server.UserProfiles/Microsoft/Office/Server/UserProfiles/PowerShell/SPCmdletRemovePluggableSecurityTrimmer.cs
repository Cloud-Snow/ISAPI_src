using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Remove", "PluggableSecurityTrimmer", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemovePluggableSecurityTrimmer : SPCmdlet
{
	private Guid m_UserProfileApplicationProxyId;

	private int m_PlugInId;

	[Parameter(Mandatory = true, ValueFromPipeline = false, Position = 0)]
	[ValidateNotNull]
	public Guid UserProfileApplicationProxyId
	{
		get
		{
			return m_UserProfileApplicationProxyId;
		}
		set
		{
			m_UserProfileApplicationProxyId = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = false)]
	public int PlugInId
	{
		get
		{
			return m_PlugInId;
		}
		set
		{
			m_PlugInId = value;
		}
	}

	protected override void InternalValidate()
	{
		SPServiceApplicationProxy sPServiceApplicationProxy = SPFarm.Local.GetObject(UserProfileApplicationProxyId) as SPServiceApplicationProxy;
		if (null == sPServiceApplicationProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxyId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = sPServiceApplicationProxy as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (null == userProfileApplicationProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxyId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (PlugInId < 0)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidPlugInId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!userProfileApplicationProxy.SocialSecurityTrimmers.ContainsKey(PlugInId))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NoPlugInForSpecifiedPlugInId")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = SPFarm.Local.GetObject(UserProfileApplicationProxyId) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (ShouldProcess(userProfileApplicationProxy.ToString()))
		{
			PluggableSocialSecurityTrimmerManager.UnregisterPluggableSecurityTrimmer(UserProfileApplicationProxyId, PlugInId);
		}
	}
}
