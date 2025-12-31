using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Get", "SPProfileServiceApplicationSecurity", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletGetProfileServiceApplicationSecurity : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_Proxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

	private Guid m_PartitionID;

	private string m_Type = "UserACL";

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
		Exception ex = null;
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
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UserProfileCmdletsRefactored))
		{
			SPObjectSecurity profileServiceApplicationSecurityInternal = GetProfileServiceApplicationSecurityInternal();
			WriteObject(profileServiceApplicationSecurityInternal);
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		SPObjectSecurity sendToPipeline = null;
		if (Type.Equals("UserACL", StringComparison.OrdinalIgnoreCase))
		{
			SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> userAcl = userProfileApplicationProxy.GetUserAcl(m_PartitionID);
			SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>[] namedAccessRights = new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>[4]
			{
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("Use Personal Features", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UsePersonalFeatures),
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("Create Personal Site", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.CreatePersonalSite | Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing),
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("Use Social Features", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures),
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("All", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.All)
			};
			SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> sPAclSecurity = new SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>(namedAccessRights, userAcl);
			sendToPipeline = sPAclSecurity;
		}
		else if (Type.Equals("MySiteReaderACL", StringComparison.OrdinalIgnoreCase))
		{
			SPAcl<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> sPAcl = new SPAcl<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>();
			string personalSiteReaders = userProfileApplicationProxy.GetPersonalSiteConfiguration(m_PartitionID).PersonalSiteReaders;
			string[] array = personalSiteReaders.Split(',');
			foreach (string principalName in array)
			{
				sPAcl.Add(principalName, Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read, Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.None);
			}
			SPNamedAclRights<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>[] namedAccessRights2 = new SPNamedAclRights<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>[1]
			{
				new SPNamedAclRights<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>("Read", Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read)
			};
			SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> sPAclSecurity2 = new SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>(namedAccessRights2, sPAcl);
			sendToPipeline = sPAclSecurity2;
		}
		WriteObject(sendToPipeline);
	}

	private SPObjectSecurity GetProfileServiceApplicationSecurityInternal()
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		SPObjectSecurity result = null;
		if (Type.Equals("UserACL", StringComparison.OrdinalIgnoreCase))
		{
			SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> userAcl = userProfileApplicationProxy.GetUserAcl(m_PartitionID);
			SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>[] namedAccessRights = new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>[4]
			{
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("Use Personal Features", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UsePersonalFeatures),
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("Create Personal Site", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.CreatePersonalSite | Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing),
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("Use Social Features", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures),
				new SPNamedAclRights<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>("All", Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.All)
			};
			SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> sPAclSecurity = new SPAclSecurity<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>(namedAccessRights, userAcl);
			result = sPAclSecurity;
		}
		else if (Type.Equals("MySiteReaderACL", StringComparison.OrdinalIgnoreCase))
		{
			SPAcl<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> sPAcl = new SPAcl<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>();
			string personalSiteReaders = userProfileApplicationProxy.GetPersonalSiteConfiguration(m_PartitionID).PersonalSiteReaders;
			string[] array = personalSiteReaders.Split(',');
			foreach (string principalName in array)
			{
				sPAcl.Add(principalName, Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read, Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.None);
			}
			SPNamedAclRights<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>[] namedAccessRights2 = new SPNamedAclRights<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>[1]
			{
				new SPNamedAclRights<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>("Read", Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights.Read)
			};
			SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights> sPAclSecurity2 = new SPAclSecurity<Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.AclRights>(namedAccessRights2, sPAcl);
			result = sPAclSecurity2;
		}
		return result;
	}

	internal SPObjectSecurity GetProfileServiceApplicationSecurity()
	{
		Exception ex = Validate();
		if (ex != null)
		{
			throw ex;
		}
		return GetProfileServiceApplicationSecurityInternal();
	}

	private void WriteError(Exception exception, ErrorCategory category)
	{
		string text = ((exception != null) ? exception.ToString() : string.Empty);
		ULS.SendTraceTag(8250715u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0} - Error: {1}", GetType().Name, text);
		if (base.Host != null)
		{
			WriteError(exception, category, this);
		}
	}
}
