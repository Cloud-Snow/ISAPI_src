using System;
using System.Globalization;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Add", "SPProfileLeader", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletAddLeader : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_profileServiceApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private SPSiteSubscriptionPipeBind m_siteSubscription;

	private Guid m_partitionID;

	private Microsoft.Office.Server.UserProfiles.PowerShell.SPProfileLeaderPipeBind m_name;

	private string m_accountName;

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

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 1)]
	[ValidateNotNull]
	public Microsoft.Office.Server.UserProfiles.PowerShell.SPProfileLeaderPipeBind Name
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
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
		Leader leader = Name.Read();
		if (leader != null)
		{
			m_accountName = leader.AccountName;
		}
		if (string.IsNullOrEmpty(m_accountName))
		{
			WriteError(new ArgumentException(StringResourceManager.GetString("ParamNotNullOrEmpty"), "Name"), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		if (ShouldProcess(m_accountName))
		{
			UserProfileManager userProfileManager = new UserProfileManager(m_userProfileApplicationProxy, m_partitionID);
			try
			{
				userProfileManager.AddLeader(m_accountName);
				WriteObject(string.Format(CultureInfo.InvariantCulture, "User '{0}' added as a leader.", new object[1] { m_accountName }));
			}
			catch (DuplicateEntryException ex)
			{
				WriteObject(ex.Message);
			}
			catch (UserNotFoundException ex2)
			{
				WriteObject(ex2.Message);
			}
			catch (AccountNotValidatedException ex3)
			{
				WriteObject(ex3.Message);
			}
		}
	}
}
