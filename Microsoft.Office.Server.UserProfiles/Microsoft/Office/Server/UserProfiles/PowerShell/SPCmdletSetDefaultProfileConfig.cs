using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Set", "SPDefaultProfileConfig", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetDefaultProfileConfig : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_ServiceApplicationProxy;

	private bool m_MySitesPublicEnabled;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_ServiceApplicationProxy;
		}
		set
		{
			m_ServiceApplicationProxy = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = false)]
	public bool MySitesPublicEnabled
	{
		get
		{
			return m_MySitesPublicEnabled;
		}
		set
		{
			m_MySitesPublicEnabled = value;
		}
	}

	protected override void InternalValidate()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (null == userProfileApplicationProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(userProfileApplicationProxy) == SPPartitionOptions.UnPartitioned)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_UserProfileApplicationProxyNotInPartitionMode")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants))
		{
			WriteError(new UnauthorizedAccessException(), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Guid rawPartitionID = userProfileApplicationProxy.GetRawPartitionID(Guid.Empty);
		Guid partitionId = rawPartitionID;
		if (!userProfileApplicationProxy.DoesTenantExist(partitionId))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_DefaultTenantNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (ShouldProcess(userProfileApplicationProxy.ToString()))
		{
			Guid rawPartitionID = userProfileApplicationProxy.GetRawPartitionID(Guid.Empty);
			userProfileApplicationProxy.SetMySitesPublicEnabled(MySitesPublicEnabled, rawPartitionID);
		}
	}
}
