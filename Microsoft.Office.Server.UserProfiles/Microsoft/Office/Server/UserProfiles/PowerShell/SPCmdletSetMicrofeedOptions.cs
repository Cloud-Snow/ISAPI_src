using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Update", "SPMicrofeedOptions", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetMicrofeedOptions : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_Proxy;

	private SPSiteSubscriptionPipeBind m_siteSubscription;

	private Guid m_partitionID;

	private Microsoft.Office.Server.UserProfiles.PowerShell.SPCmdletMicrofeedOptions m_microfeedOptions;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	internal int m_MaxPostLength;

	internal int m_MaxMentions;

	internal int m_MaxTags;

	internal bool? m_AsyncRefs;

	internal int m_CacheLookupMs;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_Proxy;
		}
		set
		{
			m_Proxy = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPSiteSubscriptionPipeBind SiteSubscription
	{
		get
		{
			return m_siteSubscription;
		}
		set
		{
			m_siteSubscription = value;
		}
	}

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public int MaxPostLength
	{
		get
		{
			return m_MaxPostLength;
		}
		set
		{
			m_MaxPostLength = value;
		}
	}

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public int MaxMentions
	{
		get
		{
			return m_MaxMentions;
		}
		set
		{
			m_MaxMentions = value;
		}
	}

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public int MaxTags
	{
		get
		{
			return m_MaxTags;
		}
		set
		{
			m_MaxTags = value;
		}
	}

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public bool? AsyncRefs
	{
		get
		{
			return m_AsyncRefs;
		}
		set
		{
			m_AsyncRefs = value.Value;
		}
	}

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public int MaxCacheMs
	{
		get
		{
			return m_CacheLookupMs;
		}
		set
		{
			m_CacheLookupMs = value;
		}
	}

	protected override void InternalValidate()
	{
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (null == m_userProfileApplicationProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteSubscription(m_userProfileApplicationProxy, SiteSubscription, out m_partitionID);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!m_userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants))
		{
			WriteError(new UnauthorizedAccessException(), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		m_microfeedOptions = new Microsoft.Office.Server.UserProfiles.PowerShell.SPCmdletMicrofeedOptions(m_userProfileApplicationProxy, m_partitionID);
	}

	protected override void InternalProcessRecord()
	{
		m_microfeedOptions.Update(AsyncRefs, MaxPostLength, MaxMentions, MaxTags, MaxCacheMs, out var result);
		WriteResult(result.ToString());
	}
}
