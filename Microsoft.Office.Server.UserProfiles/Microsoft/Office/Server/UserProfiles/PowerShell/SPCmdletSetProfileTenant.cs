using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Set", "SPSiteSubscriptionProfileConfig", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetProfileTenant : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_ServiceApplicationProxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

	private SPSitePipeBind m_SiteMySiteHost;

	private SPPrefixPipeBind m_MySiteManagedPath;

	private string m_SiteNamingConflictResolution;

	private string m_SynchronizationOU;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPSiteSubscriptionPipeBind Identity
	{
		get
		{
			return m_SiteSubscription;
		}
		set
		{
			m_SiteSubscription = value;
		}
	}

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

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "MySiteSettings")]
	public SPSitePipeBind MySiteHostLocation
	{
		get
		{
			return m_SiteMySiteHost;
		}
		set
		{
			m_SiteMySiteHost = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true, ParameterSetName = "MySiteSettings")]
	public SPPrefixPipeBind MySiteManagedPath
	{
		get
		{
			return m_MySiteManagedPath;
		}
		set
		{
			m_MySiteManagedPath = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false, ParameterSetName = "MySiteSettings")]
	[ValidateSet(new string[] { "None", "Resolve", "Block" }, IgnoreCase = true)]
	public string SiteNamingConflictResolution
	{
		get
		{
			return m_SiteNamingConflictResolution;
		}
		set
		{
			m_SiteNamingConflictResolution = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public string SynchronizationOU
	{
		get
		{
			return m_SynchronizationOU;
		}
		set
		{
			m_SynchronizationOU = value;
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
		SPSiteSubscription sPSiteSubscription = Identity.Read();
		if (sPSiteSubscription == null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Guid rawPartitionID = userProfileApplicationProxy.GetRawPartitionID(sPSiteSubscription.Id);
		Guid guid = rawPartitionID;
		if (!userProfileApplicationProxy.DoesTenantExist(guid))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_TenantNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (SynchronizationOU != null)
		{
			if (SynchronizationOU.Length == 0)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidSynchronizationOU")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			if (userProfileApplicationProxy.TryGetPartitionIDFromSynchronizationOU(SynchronizationOU, out var partitionId) && partitionId != guid)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_DuplicateSynchronizationOU")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteHostLocation(MySiteHostLocation, userProfileApplicationProxy, sPSiteSubscription);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteManagedPath(MySiteManagedPath, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteNamingConflictResolution(SiteNamingConflictResolution, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		SPSiteSubscription sPSiteSubscription = Identity.Read();
		SPSite siteMySiteHost = ((MySiteHostLocation != null) ? MySiteHostLocation.Read() : null);
		SPPrefix mySiteManagedPath = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetMySiteManagedPath(MySiteManagedPath, siteMySiteHost);
		SiteNameFormat siteNamingConflictResolution = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetSiteNamingConflictResolution(SiteNamingConflictResolution);
		if (ShouldProcess(sPSiteSubscription.ToString()))
		{
			userProfileApplicationProxy.UpdateTenant(sPSiteSubscription, siteMySiteHost, mySiteManagedPath, siteNamingConflictResolution, SynchronizationOU);
		}
	}
}
