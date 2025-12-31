using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Remove", "SPSiteSubscriptionProfileConfig", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemoveProfileTenant : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_ServiceApplicationProxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

	private SPServiceContextPipeBind m_ServiceContext;

	private Guid m_RawPartitionId;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileAppProxy;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Default")]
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

	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Default")]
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

	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "ServiceContext")]
	[ValidateNotNull]
	public SPServiceContextPipeBind ServiceContext
	{
		get
		{
			return m_ServiceContext;
		}
		set
		{
			m_ServiceContext = value;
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
		switch (base.ParameterSetName)
		{
		case "Default":
			userProfileAppProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
			break;
		case "ServiceContext":
		{
			SPServiceContext sPServiceContext = ServiceContext.Read();
			userProfileAppProxy = (Microsoft.Office.Server.Administration.UserProfileApplicationProxy)sPServiceContext.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy));
			break;
		}
		}
		if (null == userProfileAppProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(userProfileAppProxy) == SPPartitionOptions.UnPartitioned)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_UserProfileApplicationProxyNotInPartitionMode")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!userProfileAppProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants))
		{
			WriteError(new UnauthorizedAccessException(), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		switch (base.ParameterSetName)
		{
		case "Default":
		{
			SPSiteSubscription sPSiteSubscription = Identity.Read();
			if (sPSiteSubscription == null)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			else
			{
				m_RawPartitionId = userProfileAppProxy.GetRawPartitionID(sPSiteSubscription.Id);
			}
			break;
		}
		case "ServiceContext":
		{
			SPServiceContext sPServiceContext2 = ServiceContext.Read();
			m_RawPartitionId = sPServiceContext2.SiteSubscriptionId.Id;
			break;
		}
		}
		Guid rawPartitionId = m_RawPartitionId;
		if (!userProfileAppProxy.DoesTenantExist(rawPartitionId))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_TenantNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	private Exception Validate()
	{
		Exception result = null;
		if (ProfileServiceApplicationProxy != null)
		{
			userProfileAppProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
			SPSiteSubscription sPSiteSubscription = ((Identity != null) ? Identity.Read() : null);
			if (sPSiteSubscription == null)
			{
				result = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity"));
				WriteError(result, ErrorCategory.InvalidArgument);
				return result;
			}
			if (userProfileAppProxy != null)
			{
				m_RawPartitionId = userProfileAppProxy.GetRawPartitionID(sPSiteSubscription.Id);
			}
		}
		else if (ServiceContext != null)
		{
			SPServiceContext sPServiceContext = ServiceContext.Read();
			userProfileAppProxy = (Microsoft.Office.Server.Administration.UserProfileApplicationProxy)sPServiceContext.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy));
			m_RawPartitionId = sPServiceContext.SiteSubscriptionId.Id;
		}
		if (null == userProfileAppProxy)
		{
			result = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy"));
			WriteError(result, ErrorCategory.InvalidArgument);
			return result;
		}
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(userProfileAppProxy) == SPPartitionOptions.UnPartitioned)
		{
			result = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_UserProfileApplicationProxyNotInPartitionMode"));
			WriteError(result, ErrorCategory.InvalidArgument);
			return result;
		}
		if (!userProfileAppProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants))
		{
			result = new UnauthorizedAccessException();
			WriteError(result, ErrorCategory.InvalidArgument);
			return result;
		}
		Guid rawPartitionId = m_RawPartitionId;
		if (!userProfileAppProxy.DoesTenantExist(rawPartitionId))
		{
			result = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_TenantNotFound"));
			WriteError(result, ErrorCategory.InvalidArgument);
			return result;
		}
		return result;
	}

	protected override void InternalProcessRecord()
	{
		if (ShouldProcess(m_RawPartitionId.ToString()))
		{
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UserProfileCmdletsRefactored))
			{
				RemoveTenantInternal();
			}
			else
			{
				userProfileAppProxy.RemoveTenant(m_RawPartitionId);
			}
		}
	}

	private void RemoveTenantInternal()
	{
		userProfileAppProxy.RemoveTenant(m_RawPartitionId);
	}

	private void WriteError(Exception exception, ErrorCategory category)
	{
		string text = ((exception != null) ? exception.ToString() : string.Empty);
		ULS.SendTraceTag(8250714u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0} - Error: {1}", GetType().Name, text);
		if (base.Host != null)
		{
			WriteError(exception, category, this);
		}
	}

	internal void RemoveProfileTenant()
	{
		Exception ex = Validate();
		if (ex != null)
		{
			throw ex;
		}
		RemoveTenantInternal();
	}
}
