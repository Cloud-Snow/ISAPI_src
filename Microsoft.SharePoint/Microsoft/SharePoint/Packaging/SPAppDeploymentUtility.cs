using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Security;
using System.Security.Principal;
using System.Threading;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Packaging;

internal static class SPAppDeploymentUtility
{
	internal static void WriteConnectionStringPartsToSecureStore(string targetApplicationId, Guid appInstanceId, SPSite site, NetworkCredential dboCredential, NetworkCredential loginCredential, string groupAccount)
	{
		if (string.IsNullOrEmpty(targetApplicationId))
		{
			throw new ArgumentNullException("targetApplicationId");
		}
		if (dboCredential == null)
		{
			throw new ArgumentNullException("dboCredential");
		}
		SecureStoreHelper secureStoreHelper = new SecureStoreHelper(site);
		SecureStoreHelper.TargetApplication targetApplication = new SecureStoreHelper.TargetApplication();
		targetApplication.Name = targetApplicationId;
		targetApplication.FriendlyName = string.Format(CultureInfo.InvariantCulture, "Credentials for App instance '{0}'", new object[1] { appInstanceId });
		targetApplication.Type = TargetApplicationType.RestrictedGroup;
		targetApplication.ContactEmail = "admin@admin.com";
		List<ITargetApplicationField> list = new List<ITargetApplicationField>(2);
		SecureStoreHelper.TargetApplicationField targetApplicationField = new SecureStoreHelper.TargetApplicationField();
		targetApplicationField.Name = "DBO UserName";
		targetApplicationField.CredentialType = SecureStoreCredentialType.UserName;
		targetApplicationField.IsMasked = false;
		SecureStoreHelper.TargetApplicationField targetApplicationField2 = new SecureStoreHelper.TargetApplicationField();
		targetApplicationField2.Name = "DBO Password";
		targetApplicationField2.CredentialType = SecureStoreCredentialType.Password;
		targetApplicationField2.IsMasked = true;
		list.Add(targetApplicationField);
		list.Add(targetApplicationField2);
		if (loginCredential != null)
		{
			SecureStoreHelper.TargetApplicationField targetApplicationField3 = new SecureStoreHelper.TargetApplicationField();
			targetApplicationField3.Name = "Login UserName";
			targetApplicationField3.CredentialType = SecureStoreCredentialType.Generic;
			targetApplicationField3.IsMasked = false;
			SecureStoreHelper.TargetApplicationField targetApplicationField4 = new SecureStoreHelper.TargetApplicationField();
			targetApplicationField4.Name = "Login Password";
			targetApplicationField4.CredentialType = SecureStoreCredentialType.Generic;
			targetApplicationField4.IsMasked = true;
			list.Add(targetApplicationField3);
			list.Add(targetApplicationField4);
		}
		List<SPClaim> adminClaims = new List<SPClaim>();
		List<SPClaim> list2 = new List<SPClaim>(1);
		SPClaim currentUserClaim = GetCurrentUserClaim();
		list2.Add(currentUserClaim);
		if (!string.IsNullOrEmpty(groupAccount))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.ConvertIdentifierToClaim(groupAccount, SPIdentifierTypes.WindowsSamAccountName);
			if (!currentUserClaim.Equals(sPClaim))
			{
				list2.Add(sPClaim);
			}
		}
		secureStoreHelper.EnsureTargetApplication(targetApplication, list, adminClaims, list2, addSystemClaim: true, out var _);
		List<ISecureStoreCredential> list3 = new List<ISecureStoreCredential>(1);
		using SecureStoreHelper.SecureStoreCredential secureStoreCredential = new SecureStoreHelper.SecureStoreCredential();
		using SecureStoreHelper.SecureStoreCredential secureStoreCredential2 = new SecureStoreHelper.SecureStoreCredential();
		using SecureStoreHelper.SecureStoreCredential secureStoreCredential3 = new SecureStoreHelper.SecureStoreCredential();
		using SecureStoreHelper.SecureStoreCredential secureStoreCredential4 = new SecureStoreHelper.SecureStoreCredential();
		secureStoreCredential.Credential = SPSecureString.FromString(dboCredential.UserName);
		secureStoreCredential.CredentialType = SecureStoreCredentialType.UserName;
		secureStoreCredential2.Credential = dboCredential.SecurePassword;
		secureStoreCredential2.CredentialType = SecureStoreCredentialType.Password;
		list3.Add(secureStoreCredential);
		list3.Add(secureStoreCredential2);
		if (loginCredential != null)
		{
			secureStoreCredential3.Credential = SPSecureString.FromString(loginCredential.UserName);
			secureStoreCredential3.CredentialType = SecureStoreCredentialType.Generic;
			secureStoreCredential4.Credential = loginCredential.SecurePassword;
			secureStoreCredential4.CredentialType = SecureStoreCredentialType.Generic;
			list3.Add(secureStoreCredential3);
			list3.Add(secureStoreCredential4);
		}
		secureStoreHelper.SetGroupCredentials(targetApplicationId, list3);
	}

	internal static void GetConnectionStringPartsFromSecureStore(string targetApplicationId, SPSite site, out string userName, out SecureString password)
	{
		userName = null;
		password = null;
		SecureStoreHelper secureStoreHelper = new SecureStoreHelper(site);
		using SecureStoreCredentialCollection secureStoreCredentialCollection = secureStoreHelper.GetRestrictedCredentials(targetApplicationId);
		if (secureStoreCredentialCollection == null)
		{
			return;
		}
		foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
		{
			if (item != null)
			{
				switch (item.CredentialType)
				{
				case SecureStoreCredentialType.UserName:
					userName = SPSecureString.ToString(item.Credential);
					break;
				case SecureStoreCredentialType.Password:
					password = item.Credential.Copy();
					break;
				case SecureStoreCredentialType.Generic:
					ULS.SendTraceTag(2146321u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Verbose, "SPAppDeploymentUtility: GetConnectionStringPartsFromSecureStore: found generic credential.");
					break;
				}
			}
		}
	}

	internal static void DeleteSecureStoreTargetApplication(string sssTargetAppId, SPServiceContext context)
	{
		SecureStoreHelper secureStoreHelper = new SecureStoreHelper(context);
		secureStoreHelper.DeleteTargetApplication(sssTargetAppId);
	}

	internal static SPClaim GetCurrentUserClaim()
	{
		SPClaim result = null;
		if (Thread.CurrentPrincipal.Identity is IClaimsIdentity identity)
		{
			result = SPClaimProviderManager.Local.DecodeClaim(SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(identity));
		}
		else if (!string.IsNullOrEmpty(Thread.CurrentPrincipal.Identity.Name))
		{
			result = SPClaimProviderManager.Local.ConvertIdentifierToClaim(Thread.CurrentPrincipal.Identity.Name, SPIdentifierTypes.WindowsSamAccountName);
		}
		else if (!string.IsNullOrEmpty(WindowsIdentity.GetCurrent().Name))
		{
			result = SPClaimProviderManager.Local.ConvertIdentifierToClaim(WindowsIdentity.GetCurrent().Name, SPIdentifierTypes.WindowsSamAccountName);
		}
		return result;
	}

	internal static bool ArePreviewFeaturesEnabled(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		using (new SPMonitoredScope("SPAppDeploymentUtility: ArePreviewFeaturesEnabled"))
		{
			bool result;
			if (site.SiteSubscription == null)
			{
				ULS.SendTraceTag(2429329u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "SPAppDeploymentUtility: ArePreviewFeaturesEnabled: site.SiteSubscription is null, returning true.");
				result = true;
			}
			else
			{
				ULS.SendTraceTag(2429330u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "SPAppDeploymentUtility: ArePreviewFeaturesEnabled: site.SiteSubscription is not null, checking tenant admin.");
				result = SPTenantAdmin.CheckTenantPreviewFeaturesEnabled(site.SiteSubscription);
			}
			ULS.SendTraceTag(2429331u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "SPAppDeploymentUtility: ArePreviewFeaturesEnabled: enabled={0}.", result.ToString());
			return result;
		}
	}

	internal static bool IsDatabaseProviderEnabled(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		bool result = DatabaseProviderSettings.IsEnabled(site.SiteSubscription);
		ULS.SendTraceTag(4485155u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "SPAppDeploymentUtility: IsDatabaseProviderEnabled: enabled={0}.", result.ToString());
		return result;
	}
}
