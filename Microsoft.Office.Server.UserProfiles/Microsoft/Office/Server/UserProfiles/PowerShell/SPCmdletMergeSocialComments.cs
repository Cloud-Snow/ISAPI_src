using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Move", "SPSocialComment", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletMergeSocialComments : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_profileServiceApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

	private Guid m_PartitionID;

	private string m_oldUrl;

	private string m_newUrl;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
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
	public SPSiteSubscriptionPipeBind SiteSubscription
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

	[Parameter(Mandatory = false)]
	public string OldUrl
	{
		get
		{
			return m_oldUrl;
		}
		set
		{
			m_oldUrl = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string NewUrl
	{
		get
		{
			return m_newUrl;
		}
		set
		{
			m_newUrl = value;
		}
	}

	protected override void InternalValidate()
	{
		Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.TagsAndNotesDeprecationStub("Move-SocialComment");
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (m_profileServiceApplicationProxy == null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteSubscription(m_userProfileApplicationProxy, SiteSubscription, out m_PartitionID);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!m_userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_WrongPermissions")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		if (!SocialDataManager.MergeSocialNotes(m_userProfileApplicationProxy.UserProfileApplication, m_PartitionID, m_oldUrl, m_newUrl))
		{
			WriteResult(StringResourceManager.GetString("CommandLine_GenericFailure"));
		}
	}
}
