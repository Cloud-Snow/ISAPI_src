using System;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Administration.SPOnlineProvisioning;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SiteProvisioning;

internal class SiteProvisioningUtility
{
	internal static bool DoesSiteMasterExist(SPSite rootSite, string siteUrl, string webTemplate, out SPContentDatabase contentDatabase)
	{
		bool result = false;
		contentDatabase = rootSite.WebApplication.Sites.GetContentDatabaseForSiteCreation(rootSite.SiteSubscription, useHostHeaderAsSiteName: false, new Uri(siteUrl));
		if (contentDatabase != null)
		{
			result = contentDatabase.DoesSiteMasterExist(webTemplate, rootSite.RootWeb.Language, rootSite.CompatibilityLevel);
		}
		else
		{
			ULS.SendTraceTag(7223255u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "SiteProvisioningUtility:DoesSiteMasterExist: No content database found. Root site: [{0}] Web Template: [{1}].", rootSite.Url, webTemplate);
		}
		return result;
	}

	internal static string EnsureLeadingSlash(string url)
	{
		if (url[0] != '/')
		{
			return '/' + url;
		}
		return url;
	}

	internal static string EnsureTrailingAndLeadingSlash(string url)
	{
		return EnsureLeadingSlash(UrlUtility.EnsureTrailingSlash(url));
	}

	internal static string GetServerRelativeUrl(Uri siteUri)
	{
		HttpUrlBuilder httpUrlBuilder = new HttpUrlBuilder(siteUri);
		if (!httpUrlBuilder.TryChangeRelativityTo(HttpUrlRelativity.ServerRelative))
		{
			ULS.SendTraceTag(7632217u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "SiteProvisioningUtility.GetServerRelativeUrl: failed to get server relative url from absolute site uri {0}", siteUri.ToString());
			throw new UriFormatException();
		}
		return UrlUtility.EnsureTrailingSlash(httpUrlBuilder.ToString());
	}

	internal static string StripVersionFromWebTemplateId(string webTemplateWithVersion)
	{
		return webTemplateWithVersion.Substring(0, webTemplateWithVersion.LastIndexOf('#'));
	}

	internal static void RunWithCorrelationId(Guid correlationId, Microsoft.Office.Server.UserProfiles.Helpers.CodeToRunWithCorrelation delegateToRunWithCorrelation)
	{
		Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(correlationId, delegateToRunWithCorrelation);
	}

	internal static bool CompareSids(string username, string userSid, bool userSidIsWindowsAccount, SPUser objOwner, SPSite site)
	{
		bool flag = false;
		if (!site.WebApplication.UseClaimsAuthentication)
		{
			ULS.SendTraceTag(7223256u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "WebApplication is in legacy mode.");
			string sid = objOwner.Sid;
			flag = string.Equals(userSid, sid, StringComparison.OrdinalIgnoreCase);
		}
		else
		{
			ULS.SendTraceTag(7223257u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "WebAppliccation is in claims mode.");
			string systemUserKey = objOwner.SystemUserKey;
			if (string.IsNullOrEmpty(systemUserKey))
			{
				ULS.SendTraceTag(7223258u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "SystemUserKey is null or empty.");
			}
			else if (string.IsNullOrEmpty(userSid))
			{
				ULS.SendTraceTag(7223259u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "UserProfile Sid is null or empty.");
			}
			else if (!SPClaimProviderManager.IsEncodedClaim(systemUserKey))
			{
				ULS.SendTraceTag(7223260u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "SPUser.SystemUserKey is not an encoded claim which shouldn't happen on a claims auth WebApp. Value: '{0}'.", systemUserKey);
			}
			else if (SPClaimProviderManager.IsEncodedClaim(userSid))
			{
				flag = string.Equals(systemUserKey, userSid, StringComparison.OrdinalIgnoreCase);
				ULS.SendTraceTag(7223261u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SPUser.SystemUserKey and UserProfile.SID are both claims so compare them. SPUser.SystemUserKey: '{0}', UserProfile.SidString: '{1}'.", systemUserKey, userSid);
			}
			else if (userSidIsWindowsAccount)
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(systemUserKey);
				if (SPClaimTypes.Equals("http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid", sPClaim.ClaimType) && SPClaimTypes.Equals("http://www.w3.org/2001/XMLSchema#string", sPClaim.ValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, sPClaim.OriginalIssuer))
				{
					ULS.SendTraceTag(7223262u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SPUser.SystemUserKey is a windows account and so is UserProfile so comparing their SID values. UserProfile.AccountName: '{0}', UserProfile.SidString: '{1}'.", username, userSid);
					flag = string.Equals(userSid, sPClaim.Value, StringComparison.OrdinalIgnoreCase);
				}
				else
				{
					ULS.SendTraceTag(7223263u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SPUser is not a windows account but UserProfile is a windows account so it's a mismatch. SPUser.SystemUserKey: '{0}', UserProfile.SidString: '{1}'.", systemUserKey, userSid);
				}
			}
			else
			{
				ULS.SendTraceTag(7223264u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "SPUser.SystemUserKey was not a windows account but UserProfile is not a windows account but it's also not a claims account. UserProfile.AccountName: '{0}', UserProfile.SidString: '{1}'.", username, userSid);
			}
		}
		ULS.SendTraceTag(7223265u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Result of comparison. Result: '{0}'.", flag);
		return flag;
	}

	internal static long GetExecutionTime(SPMonitoredScope scope)
	{
		long result = 0L;
		try
		{
			SPExecutionTimeCounter monitor = scope.GetMonitor<SPExecutionTimeCounter>();
			if (monitor != null)
			{
				result = checked((long)monitor.ElapsedTime.TotalMilliseconds);
			}
		}
		catch
		{
		}
		return result;
	}

	internal static bool IsExistingSiteException(Exception ex)
	{
		bool result = false;
		if (ex is ArgumentException && ex.InnerException != null && ex.InnerException is SqlException ex2)
		{
			if (ex2.Number == 2601 || ex2.Number == 2627)
			{
				result = true;
			}
			else
			{
				ULS.SendTraceTag(7223266u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Encountered SQL exception while creating site: SqlExceptionNumber: [{0}], error: [{1}].", ex2.Number, ex.ToString());
			}
		}
		return result;
	}

	internal static string GetTenantAdminLoginName(SPSite rootSite)
	{
		using SPTenantWorkManager sPTenantWorkManager = SPTenantWorkManager.LoadFromSiteSubscriptionId(rootSite.SiteSubscription.Id);
		string tenantAdminSid = sPTenantWorkManager.GetTenantAdminSid();
		SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(rootSite.RootWeb, tenantAdminSid, SPPrincipalType.SecurityGroup, SPPrincipalSource.RoleProvider, null, inputIsEmailOnly: false);
		if (sPPrincipalInfo == null)
		{
			ULS.SendTraceTag(7632218u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Could not resolve tenant admin principal. Failed to set owner to tenant admin for site:{0}", rootSite.Url);
			throw new InvalidOperationException();
		}
		return sPPrincipalInfo.LoginName;
	}

	internal static string GetClaimsEnabledOwnerLogin(string owner, SPSite rootSite)
	{
		string result = owner;
		if (rootSite.WebApplication.UseClaimsAuthentication && !SPClaimProviderManager.IsEncodedClaim(owner))
		{
			SPClaim sPClaim = SPActiveDirectoryClaimProvider.CreateUserClaim(owner);
			if (sPClaim != null)
			{
				result = sPClaim.ToEncodedString();
			}
		}
		return result;
	}

	internal static SPCompatibilityRange GetCompatibilityRange(SPSite rootSite)
	{
		CommonUtility.ConfirmNotNull(rootSite, "rootSite");
		SPWebApplication webApplication = rootSite.WebApplication;
		SPSiteSubscription siteSubscription = rootSite.SiteSubscription;
		if (ServerApplication.IsSPO)
		{
			return SPTenantAdmin.GetEffectiveCompatibilityRange(webApplication, siteSubscription);
		}
		return webApplication.CompatibilityRange;
	}

	internal static void SetLocaleToRootSiteLocale(CultureInfo rootSiteLocale, ref string strError, SPWeb newRootWeb)
	{
		try
		{
			newRootWeb.Locale = rootSiteLocale;
		}
		catch (Exception ex)
		{
			strError = strError + " Failed to set the locale to match the My Site host. " + ex.ToString();
		}
	}

	internal static void SetOwnerAsSiteCollectionAdmin(string owner, ref string strError, SPWeb newRootWeb)
	{
		try
		{
			foreach (SPUser user in newRootWeb.Users)
			{
				if (user.LoginName.Equals(owner, StringComparison.OrdinalIgnoreCase))
				{
					user.IsSiteAdmin = true;
				}
				else
				{
					user.IsSiteAdmin = false;
				}
			}
		}
		catch (Exception ex)
		{
			strError = strError + " Failed to set owner as site admin for dead web notification. " + ex.ToString();
		}
	}

	internal static string ClaimsEncodeCreatorLoginIfPossible(string creatorUpn, SPSite rootSite)
	{
		string text = creatorUpn;
		if (!rootSite.WebApplication.UseClaimsAuthentication)
		{
			ULS.SendTraceTag(7976274u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Received creator login of {0} in non-claims auth mode", creatorUpn);
		}
		else if (SPClaimProviderManager.IsEncodedClaim(creatorUpn))
		{
			ULS.SendTraceTag(7976275u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Received creator login of {0}, which is an encoded claim in claims mode", creatorUpn);
		}
		else if (SPClaimUserUtility.IsClaimUserNameSuffix(creatorUpn))
		{
			ULS.SendTraceTag(7976276u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Received creator login of {0}, which is a claims username suffix in claims mode", creatorUpn);
			text = SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(creatorUpn);
		}
		else
		{
			try
			{
				SPClaim sPClaim = SPFormsClaimProvider.CreateMembershipClaim(SPUtility.FormatAccountName("membership", creatorUpn));
				text = sPClaim.ToEncodedString();
				ULS.SendTraceTag(7976277u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Received creator login of {0}, which is a UPN", creatorUpn);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(7976278u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "ClaimsEncodeCreatorLogin: Unknown creator login input of {0} in claims mode which caused exception {1}", text, ex.ToString());
			}
		}
		return text;
	}
}
