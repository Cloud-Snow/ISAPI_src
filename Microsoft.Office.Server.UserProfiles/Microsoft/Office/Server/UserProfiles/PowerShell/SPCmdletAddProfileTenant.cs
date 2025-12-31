using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Add", "SPSiteSubscriptionProfileConfig", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletAddProfileTenant : SPCmdlet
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
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UserProfileCmdletsRefactored))
		{
			Exception ex = Validate();
			if (ex != null)
			{
				SkipProcessCurrentRecord();
			}
			return;
		}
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
		Guid partitionId = rawPartitionID;
		if (userProfileApplicationProxy.DoesTenantExist(partitionId))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_TenantAlreadyExists")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (SynchronizationOU != null)
		{
			if (SynchronizationOU.Length == 0)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidSynchronizationOU")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			if (userProfileApplicationProxy.TryGetPartitionIDFromSynchronizationOU(SynchronizationOU, out var _))
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_DuplicateSynchronizationOU")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		Exception ex2 = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteHostLocation(MySiteHostLocation, userProfileApplicationProxy, sPSiteSubscription);
		if (ex2 != null)
		{
			WriteError(ex2, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex2 = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteManagedPath(MySiteManagedPath, MySiteHostLocation);
		if (ex2 != null)
		{
			WriteError(ex2, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex2 = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteNamingConflictResolution(SiteNamingConflictResolution, MySiteHostLocation);
		if (ex2 != null)
		{
			WriteError(ex2, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	private Exception Validate()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		Exception ex = null;
		if (null == userProfileApplicationProxy)
		{
			ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy"));
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(userProfileApplicationProxy) == SPPartitionOptions.UnPartitioned)
		{
			ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_UserProfileApplicationProxyNotInPartitionMode"));
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		if (!userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants))
		{
			ex = new UnauthorizedAccessException();
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		SPSiteSubscription sPSiteSubscription = Identity.Read();
		if (sPSiteSubscription == null)
		{
			ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity"));
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		Guid rawPartitionID = userProfileApplicationProxy.GetRawPartitionID(sPSiteSubscription.Id);
		Guid partitionId = rawPartitionID;
		if (userProfileApplicationProxy.DoesTenantExist(partitionId))
		{
			ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_TenantAlreadyExists"));
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		if (SynchronizationOU != null)
		{
			if (SynchronizationOU.Length == 0)
			{
				ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidSynchronizationOU"));
				WriteError(ex, ErrorCategory.InvalidArgument);
				return ex;
			}
			if (userProfileApplicationProxy.TryGetPartitionIDFromSynchronizationOU(SynchronizationOU, out var _))
			{
				ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_DuplicateSynchronizationOU"));
				WriteError(ex, ErrorCategory.InvalidArgument);
				return ex;
			}
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteHostLocation(MySiteHostLocation, userProfileApplicationProxy, sPSiteSubscription);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteManagedPath(MySiteManagedPath, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteNamingConflictResolution(SiteNamingConflictResolution, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		return ex;
	}

	protected override void InternalProcessRecord()
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UserProfileCmdletsRefactored))
		{
			SPSiteSubscription sPSiteSubscription = Identity.Read();
			if (ShouldProcess(sPSiteSubscription.ToString()))
			{
				AddTenantInternal();
			}
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		SPSiteSubscription sPSiteSubscription2 = Identity.Read();
		SPSite siteMySiteHost = ((MySiteHostLocation != null) ? MySiteHostLocation.Read() : null);
		SPPrefix mySiteManagedPath = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetMySiteManagedPath(MySiteManagedPath, siteMySiteHost);
		SiteNameFormat siteNamingConflictResolution = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetSiteNamingConflictResolution(SiteNamingConflictResolution);
		if (ShouldProcess(sPSiteSubscription2.ToString()))
		{
			userProfileApplicationProxy.AddTenant(sPSiteSubscription2, siteMySiteHost, mySiteManagedPath, siteNamingConflictResolution, SynchronizationOU);
		}
	}

	private void AddTenantInternal()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		SPSiteSubscription siteSubscription = Identity.Read();
		SPSite siteMySiteHost = ((MySiteHostLocation != null) ? MySiteHostLocation.Read() : null);
		SPPrefix mySiteManagedPath = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetMySiteManagedPath(MySiteManagedPath, siteMySiteHost);
		SiteNameFormat siteNamingConflictResolution = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetSiteNamingConflictResolution(SiteNamingConflictResolution);
		userProfileApplicationProxy.AddTenant(siteSubscription, siteMySiteHost, mySiteManagedPath, siteNamingConflictResolution, SynchronizationOU);
	}

	internal void AddProfileTenant()
	{
		Exception ex = Validate();
		if (ex != null)
		{
			throw ex;
		}
		AddTenantInternal();
	}

	private void WriteError(Exception exception, ErrorCategory category)
	{
		string text = ((exception != null) ? exception.ToString() : string.Empty);
		ULS.SendTraceTag(8250713u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0} - Error: {1}", GetType().Name, text);
		if (base.Host != null)
		{
			WriteError(exception, category, this);
		}
	}
}
