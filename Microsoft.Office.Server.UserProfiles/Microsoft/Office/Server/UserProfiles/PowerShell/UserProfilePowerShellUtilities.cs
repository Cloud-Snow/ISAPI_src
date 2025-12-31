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

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal static class UserProfilePowerShellUtilities
{
	[Flags]
	internal enum AclRights : ulong
	{
		None = 0uL,
		Read = 1uL
	}

	internal const string SiteNameFormatNone = "None";

	internal const string SiteNameFormatResolve = "Resolve";

	internal const string SiteNameFormatBlock = "Block";

	internal const string UserACL = "UserACL";

	internal const string MySiteReaderACL = "MySiteReaderACL";

	internal static Exception ValidateMySiteHostLocation(SPSitePipeBind sitePipeBind)
	{
		return ValidateMySiteHostLocation(sitePipeBind, null, null);
	}

	internal static Exception ValidateMySiteHostLocation(SPSitePipeBind sitePipeBind, SPServiceApplicationProxy serviceAppProxy, SPSiteSubscription siteSubscription)
	{
		if (sitePipeBind != null)
		{
			SPSite sPSite = sitePipeBind.Read();
			if (sPSite == null)
			{
				return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidMySiteHostLocation"));
			}
			using (SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(sPSite.ID))
			{
				if (sPSiteAdministration.RootWebProvisioned && !sPSiteAdministration.RootWebTemplate.Equals("SPSMSITEHOST", StringComparison.OrdinalIgnoreCase))
				{
					return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidMySiteHostLocationTemplate"));
				}
			}
			if (serviceAppProxy != null)
			{
				SPServiceContext context = SPServiceContext.GetContext(sPSite);
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = context.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy)) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
				if (userProfileApplicationProxy == null || userProfileApplicationProxy.Id != serviceAppProxy.Id)
				{
					return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_WrongProxyForMySiteHostLocation"));
				}
			}
			if (siteSubscription != null && sPSite.SiteSubscription != null && sPSite.SiteSubscription.Id != siteSubscription.Id)
			{
				return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_WrongSiteSubscriptionForMySiteHostLocation"));
			}
		}
		return null;
	}

	internal static void TagsAndNotesDeprecationStub(string operationName)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
		{
			ULS.SendTraceTag(6689234u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, operationName);
			throw new InvalidOperationException("Tags and notes feature is being deprecated. Please remove all calls to this cmdlet by December 1st");
		}
	}

	internal static Exception ValidateMySiteManagedPath(SPPrefixPipeBind prefixPipeBind, SPSitePipeBind sitePipeBind)
	{
		if (prefixPipeBind != null)
		{
			SPSite sPSite = sitePipeBind?.Read();
			if (sPSite == null)
			{
				return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidMySiteHostLocation"));
			}
			SPPrefix sPPrefix = (sPSite.HostHeaderIsSiteName ? prefixPipeBind.Read(SPWebService.ContentService) : prefixPipeBind.Read(sPSite.WebApplication));
			if (sPPrefix == null)
			{
				return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidMySitesManagedPath"));
			}
			if (sPPrefix.PrefixType != SPPrefixType.WildcardInclusion)
			{
				return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NonWildcardInclusionMySitesManagedPath"));
			}
		}
		return null;
	}

	internal static SPPrefix GetMySiteManagedPath(SPPrefixPipeBind prefixPipeBind, SPSite siteMySiteHost)
	{
		SPPrefix result = null;
		if (prefixPipeBind != null)
		{
			result = (siteMySiteHost.HostHeaderIsSiteName ? prefixPipeBind.Read(SPWebService.ContentService) : prefixPipeBind.Read(siteMySiteHost.WebApplication));
		}
		return result;
	}

	internal static Exception ValidateSiteNamingConflictResolution(string siteNamingConflictResolution, SPSitePipeBind sitePipeBind)
	{
		if (siteNamingConflictResolution != null && (sitePipeBind == null || sitePipeBind.Read() == null))
		{
			return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidMySitesManagedPath"));
		}
		return null;
	}

	internal static SiteNameFormat GetSiteNamingConflictResolution(string siteNamingConflictResolution)
	{
		SiteNameFormat result = SiteNameFormat.UNKNOWN;
		if (siteNamingConflictResolution != null)
		{
			if (siteNamingConflictResolution.Equals("None", StringComparison.OrdinalIgnoreCase))
			{
				result = SiteNameFormat.Username_CollisionError;
			}
			else if (siteNamingConflictResolution.Equals("Resolve", StringComparison.OrdinalIgnoreCase))
			{
				result = SiteNameFormat.Username_CollisionDomain;
			}
			else if (siteNamingConflictResolution.Equals("Block", StringComparison.OrdinalIgnoreCase))
			{
				result = SiteNameFormat.Domain_Username;
			}
		}
		return result;
	}

	internal static Exception ValidateSiteSubscription(SPServiceApplicationProxy serviceApplicationProxy, SPSiteSubscriptionPipeBind siteSubscriptionPipeBind, out Guid partitionID)
	{
		partitionID = SPServiceApplicationUtilities.DefaultPartitionId;
		SPSiteSubscription sPSiteSubscription = siteSubscriptionPipeBind?.Read();
		SPPartitionOptions partitionOptions = SPServiceApplicationProxyUtilities.GetPartitionOptions(serviceApplicationProxy);
		if (partitionOptions == SPPartitionOptions.UnPartitioned && sPSiteSubscription != null)
		{
			return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_UserProfileApplicationProxyNotInPartitionMode"));
		}
		if (partitionOptions != SPPartitionOptions.UnPartitioned && sPSiteSubscription == null)
		{
			return new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidSiteSubscription"));
		}
		Guid siteSubscriptionId = ((sPSiteSubscription != null) ? ((Guid)sPSiteSubscription.Id) : SPSiteSubscriptionIdentifier.Default.Id);
		Guid rawPartitionId = SPServiceApplicationProxyUtilities.GetRawPartitionId(serviceApplicationProxy, siteSubscriptionId);
		partitionID = rawPartitionId;
		return null;
	}

	internal static string GetPSCredentialUserName(PSCredential credential)
	{
		if (credential == null)
		{
			throw new ArgumentNullException("credential");
		}
		if (!credential.UserName.Contains("@"))
		{
			return credential.GetNetworkCredential().UserName;
		}
		return credential.UserName;
	}
}
