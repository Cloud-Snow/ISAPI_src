using System;
using System.Collections.Generic;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Get", "SPProfileLeader", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletGetLeader : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_profileServiceApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private SPSiteSubscriptionPipeBind m_siteSubscription;

	private Guid m_partitionID;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_profileServiceApplicationProxy;
		}
		set
		{
			m_profileServiceApplicationProxy = value;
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

	protected override void InternalValidate()
	{
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (m_profileServiceApplicationProxy == null)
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
	}

	protected override void InternalProcessRecord()
	{
		UserProfileManager userProfileManager = new UserProfileManager(m_userProfileApplicationProxy, m_partitionID);
		List<Leader> leaders = userProfileManager.GetLeaders();
		if (leaders == null)
		{
			return;
		}
		foreach (Leader item in leaders)
		{
			if (item != null)
			{
				WriteObject(item);
			}
		}
	}
}
