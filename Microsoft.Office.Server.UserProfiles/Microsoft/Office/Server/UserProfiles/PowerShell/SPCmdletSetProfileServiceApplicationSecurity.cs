using System;
using System.Management.Automation;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Set", "SPProfileServiceApplicationSecurity", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetProfileServiceApplicationSecurity : SPCmdlet
{
	private SPObjectSecurity m_ObjectSecurity;

	private SPServiceApplicationProxyPipeBind m_Proxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

	private Guid m_PartitionID;

	private string m_Type = "UserACL";

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPObjectSecurity Identity
	{
		get
		{
			return m_ObjectSecurity;
		}
		set
		{
			m_ObjectSecurity = value;
		}
	}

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
	[ValidateSet(new string[] { "UserACL", "MySiteReaderACL" }, IgnoreCase = true)]
	public string Type
	{
		get
		{
			return m_Type;
		}
		set
		{
			m_Type = value;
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
		SPObjectSecurity identity = Identity;
		if ((Type.Equals("UserACL", StringComparison.OrdinalIgnoreCase) && !(identity is SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>)) || (Type.Equals("MySiteReaderACL", StringComparison.OrdinalIgnoreCase) && !(identity is SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>)))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		SPServiceApplicationProxy sPServiceApplicationProxy = ProfileServiceApplicationProxy.Read();
		if (null == sPServiceApplicationProxy || !(sPServiceApplicationProxy is Microsoft.Office.Server.Administration.UserProfileApplicationProxy))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex2 = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteSubscription(sPServiceApplicationProxy, SiteSubscription, out m_PartitionID);
		if (ex2 != null)
		{
			WriteError(ex2, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	private Exception Validate()
	{
		SPObjectSecurity identity = Identity;
		Exception ex = null;
		if ((Type.Equals("UserACL", StringComparison.OrdinalIgnoreCase) && !(identity is SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>)) || (Type.Equals("MySiteReaderACL", StringComparison.OrdinalIgnoreCase) && !(identity is SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>)))
		{
			ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity"));
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		SPServiceApplicationProxy sPServiceApplicationProxy = ProfileServiceApplicationProxy.Read();
		if (null == sPServiceApplicationProxy || !(sPServiceApplicationProxy is Microsoft.Office.Server.Administration.UserProfileApplicationProxy))
		{
			ex = new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy"));
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteSubscription(sPServiceApplicationProxy, SiteSubscription, out m_PartitionID);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument);
			return ex;
		}
		return ex;
	}

	protected override void InternalProcessRecord()
	{
		SPObjectSecurity identity = Identity;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (!ShouldProcess(userProfileApplicationProxy.Name))
		{
			return;
		}
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UserProfileCmdletsRefactored))
		{
			SetProfileServiceApplicationSecurityInternal();
		}
		else if (Type.Equals("UserACL", StringComparison.OrdinalIgnoreCase))
		{
			SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> sPAclSecurity = identity as SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>;
			SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl = sPAclSecurity.ToAcl();
			userProfileApplicationProxy.SetUserAcl(m_PartitionID, acl);
		}
		else
		{
			if (!Type.Equals("MySiteReaderACL", StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> sPAclSecurity2 = identity as SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>;
			StringBuilder stringBuilder = new StringBuilder();
			foreach (SPAclAccessRule<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> accessRule in sPAclSecurity2.GetAccessRules())
			{
				if ((accessRule.AllowedRights & Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read) == Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read)
				{
					stringBuilder.Append(accessRule.Name + ",");
				}
			}
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
			}
			userProfileApplicationProxy.SetMySiteReaders(m_PartitionID, stringBuilder.ToString());
		}
	}

	private void SetProfileServiceApplicationSecurityInternal()
	{
		SPObjectSecurity identity = Identity;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (Type.Equals("UserACL", StringComparison.OrdinalIgnoreCase))
		{
			SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> sPAclSecurity = identity as SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>;
			SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl = sPAclSecurity.ToAcl();
			userProfileApplicationProxy.SetUserAcl(m_PartitionID, acl);
		}
		else
		{
			if (!Type.Equals("MySiteReaderACL", StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> sPAclSecurity2 = identity as SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>;
			StringBuilder stringBuilder = new StringBuilder();
			foreach (SPAclAccessRule<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> accessRule in sPAclSecurity2.GetAccessRules())
			{
				if ((accessRule.AllowedRights & Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read) == Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read)
				{
					stringBuilder.Append(accessRule.Name + ",");
				}
			}
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
			}
			userProfileApplicationProxy.SetMySiteReaders(m_PartitionID, stringBuilder.ToString());
		}
	}

	internal void SetProfileServiceApplicationSecurity()
	{
		Exception ex = Validate();
		if (ex != null)
		{
			throw ex;
		}
		SetProfileServiceApplicationSecurityInternal();
	}

	private void WriteError(Exception exception, ErrorCategory category)
	{
		string text = ((exception != null) ? exception.ToString() : string.Empty);
		ULS.SendTraceTag(8250716u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0} - Error: {1}", GetType().Name, text);
		if (base.Host != null)
		{
			WriteError(exception, category, this);
		}
	}
}
