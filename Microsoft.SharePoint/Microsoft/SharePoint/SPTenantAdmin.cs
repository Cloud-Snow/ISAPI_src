using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Administration.SPOnlineProvisioning;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

public static class SPTenantAdmin
{
	public enum ReleaseTrack
	{
		Default,
		FirstRelease
	}

	private const char TenantLicenseDelimiter = ',';

	private const string TraceSetTenantAdministrationSiteGuid = "SPTenantAdmin:SetTenantAdministrationSiteId - Setting tenant administration site Id to {0} on subscription {1}.";

	private const string TraceRemoveTenantAdministrationSiteGuid = "SPTenantAdmin:RemoveTenantAdministrationSiteId - Removing tenant administration site Id from subscription {0}.";

	internal static void IsTenantAdminSite(string rootWebUrl, out bool result)
	{
		result = false;
		using SPSite sPSite = new SPSite(rootWebUrl);
		if (sPSite != null)
		{
			result = SPAdministrationSiteType.TenantAdministration == sPSite.AdministrationSiteType;
		}
	}

	public static bool IsCurrentUserTenantAdministrator()
	{
		ULS.SendTraceTag(5894495u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantAdmin.IsCurrentUserTenantAdministrator: Entered this method.");
		if (SPContext.Current != null && SPContext.Current.SiteSubscription != null)
		{
			ULS.SendTraceTag(5894496u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: SPContext.Current and SPContext.Current.SiteSubscription are both not null.");
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				ULS.SendTraceTag(5894497u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantAdmin.IsCurrentUserTenantAdministrator: Inside using SPSecurity.SuppressAccessDeniedRedirectInScope().");
				try
				{
					if (!TryGetTenantAdministrationSiteGuid(SPContext.Current.SiteSubscription, out var tenantAdministrationSiteId))
					{
						ULS.SendTraceTag(5894533u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: TryGetTenantAdministrationSiteGuid was not success.");
						return IsCurrentUserMemberOfTenantAdminsGroup();
					}
					ULS.SendTraceTag(5894498u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: TryGetTenantAdministrationSiteGuid was success. tenantAdministrationSiteId={0}", tenantAdministrationSiteId);
					using SPSite sPSite = new SPSite(tenantAdministrationSiteId);
					ULS.SendTraceTag(5894528u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: SPContext.Current.SiteSubscription.Id={0}, tenantAdministrationSite.SiteSubscription.Id={1}, tenantAdministrationSite.AdministrationSiteType={2}, SPAdministrationSiteType.TenantAdministration={3}", SPContext.Current.SiteSubscription.Id, sPSite.SiteSubscription.Id, sPSite.AdministrationSiteType.ToString(), SPAdministrationSiteType.TenantAdministration.ToString());
					if (SPContext.Current.SiteSubscription.Id == sPSite.SiteSubscription.Id && sPSite.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration)
					{
						ULS.SendTraceTag(6121028u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: tenantAdministrationSite.RootWeb.EffectiveBasePermissions={0}", sPSite.RootWeb.EffectiveBasePermissions);
						if (sPSite.RootWeb.DoesUserHavePermissions(SPBasePermissions.EditListItems))
						{
							ULS.SendTraceTag(5894530u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: tenantAdministrationSite.RootWeb.DoesUserHavePermissions(SPBasePermissions.EditListItems) is true.");
							return true;
						}
						ULS.SendTraceTag(5894531u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: tenantAdministrationSite.RootWeb.DoesUserHavePermissions(SPBasePermissions.EditListItems) is false.");
					}
					else
					{
						ULS.SendTraceTag(5894532u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: SPContext.Current.SiteSubscription.Id == tenantAdministrationSite.SiteSubscription.Id && tenantAdministrationSite.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration is false.");
					}
				}
				catch (UnauthorizedAccessException ex)
				{
					ULS.SendTraceTag(2450442u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: UnauthorizedAccessException in IsCurrentUserTenantAdministrator(). Exception={0}", ex.ToString());
					return false;
				}
			}
		}
		else
		{
			ULS.SendTraceTag(5894534u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: One or both of SPContext.Current and SPContext.Current.SiteSubscription is/are null.");
		}
		ULS.SendTraceTag(5894535u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantAdmin.IsCurrentUserTenantAdministrator: Returning false.");
		return false;
	}

	internal static bool IsCurrentUserMemberOfTenantAdminsGroup()
	{
		if (SPGlobal.IsSPO)
		{
			if (!SPContext.IsCurrentContextInitialized)
			{
				ULS.SendTraceTag(7389775u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Current SPContext is not initialized");
				return false;
			}
			if (SPAppRequestContext.Current != null)
			{
				ULS.SendTraceTag(7389776u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Request is an app request, returning false");
				return false;
			}
			if (SPContext.Current.SiteSubscription == null)
			{
				ULS.SendTraceTag(7389777u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SiteSubscription is null");
				return false;
			}
			if (SPUtilityInternal.CurrentUserIdentity == null)
			{
				ULS.SendTraceTag(7389778u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CurrentUserIdentity is null");
				return false;
			}
			try
			{
				string text = null;
				using (SecurityContext.RevertToSelf())
				{
					ULS.SendTraceTag(7455629u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "RevertToSelf to get TenantAdmin sid");
					SPTenantWorkManager sPTenantWorkManager = SPTenantWorkManager.LoadFromSiteSubscriptionId(SPContext.Current.SiteSubscription.Id);
					text = sPTenantWorkManager.GetTenantAdminSid();
				}
				if (string.IsNullOrWhiteSpace(text))
				{
					ULS.SendTraceTag(7389779u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Did not find TenantAdmin sid for tenant '{0}'", SPContext.Current.SiteSubscription.Id);
				}
				else
				{
					string[] rolesForUser = SPClaimsAuthRoleProvider.GetRolesForUser(SPUtilityInternal.CurrentUserIdentity as IClaimsIdentity);
					if (rolesForUser != null && rolesForUser.Length > 0)
					{
						string[] array = rolesForUser;
						foreach (string encodedValue in array)
						{
							SPClaim sPClaim = SPClaimEncodingManager.DecodeClaimFromFormsSuffix(encodedValue);
							if (sPClaim.Value.Length == text.Length && string.Compare(sPClaim.Value, text, StringComparison.OrdinalIgnoreCase) == 0)
							{
								ULS.SendTraceTag(7389780u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "User role matched with tenantAdmin sid.");
								return true;
							}
						}
					}
				}
				ULS.SendTraceTag(7389781u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "User roles did not have tenantAdmin sid.");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7389782u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error in IsCurrentUserMemberOfTenantAdminsGroup, '{0}'", ex);
			}
		}
		return false;
	}

	public static bool TryGetTenantAdministrationSiteGuid(SPSiteSubscription siteSubscription, out Guid tenantAdministrationSiteId)
	{
		if (siteSubscription == null)
		{
			tenantAdministrationSiteId = Guid.Empty;
			return false;
		}
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		if (!settings.TryGetAdminProperty("TenantAdministrationSiteId", out tenantAdministrationSiteId))
		{
			tenantAdministrationSiteId = Guid.Empty;
			return false;
		}
		return true;
	}

	internal static void SetTenantAdministrationSiteId(SPSiteSubscription siteSubscription, Guid tenantAdministrationSiteId)
	{
		if (siteSubscription == null)
		{
			throw new ArgumentNullException("siteSubscription");
		}
		if (tenantAdministrationSiteId == Guid.Empty)
		{
			throw new ArgumentOutOfRangeException("tenantAdministrationSiteId");
		}
		SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
		if (local != null)
		{
			ULS.SendTraceTag(2396706u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPTenantAdmin:SetTenantAdministrationSiteId - Setting tenant administration site Id to {0} on subscription {1}.", tenantAdministrationSiteId.ToString(), siteSubscription.Id.Id.ToString());
			SPSiteSubscriptionPropertyCollection adminProperties = local.GetAdminProperties(siteSubscription);
			adminProperties.SetValue("TenantAdministrationSiteId", tenantAdministrationSiteId);
			adminProperties.Update();
		}
	}

	internal static void RemoveTenantAdministrationSiteId(SPSiteSubscription siteSubscription)
	{
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
			if (local != null)
			{
				ULS.SendTraceTag(2396707u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantAdmin:RemoveTenantAdministrationSiteId - Removing tenant administration site Id from subscription {0}.", siteSubscription.Id.Id.ToString());
				SPSiteSubscriptionPropertyCollection adminProperties = local.GetAdminProperties(siteSubscription);
				adminProperties.Remove("TenantAdministrationSiteId");
				adminProperties.Update();
			}
		}
	}

	public static bool CheckTenantLicenses(SPSiteSubscription siteSubscription, params string[] licenses)
	{
		VerifyTenantLicenses(licenses);
		string value = "";
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		settings.TryGetAdminProperty("TenantLicenses", out value);
		bool result = true;
		if (string.IsNullOrEmpty(value))
		{
			result = false;
		}
		else
		{
			HashSet<string> hashSet = new HashSet<string>(value.Split(','), StringComparer.OrdinalIgnoreCase);
			foreach (string item in licenses)
			{
				if (!hashSet.Contains(item))
				{
					result = false;
					break;
				}
			}
		}
		return result;
	}

	private static void VerifyTenantLicenses(string[] licenses)
	{
		if (licenses == null || licenses.Length == 0)
		{
			throw new ArgumentException(SPResource.GetString("SPTenantLicenseInvalidParamNoLicense"));
		}
		foreach (string text in licenses)
		{
			if (text.IndexOf(',') > -1 || string.IsNullOrEmpty(text))
			{
				throw new ArgumentException(SPResource.GetString("SPTenantLicenseInvalidLicenseName", ','));
			}
		}
	}

	private static void ValidateIsTenantAdmin()
	{
		if (SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration)
		{
			return;
		}
		throw new UnauthorizedAccessException();
	}

	private static void SetCompatibilityRange(SPSiteSubscription siteSubscription, bool setAdminProperty, SPCompatibilityRange compatibilityRange)
	{
		SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
		SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection = (setAdminProperty ? localOrThrow.GetAdminProperties(siteSubscription) : localOrThrow.GetProperties(siteSubscription));
		if (compatibilityRange != null)
		{
			if (SPUtility.Block14ModeSite() && !SPCompatibilityRange.NewVersion.Equals(compatibilityRange))
			{
				throw new ArgumentOutOfRangeException("compatibilityRange");
			}
			sPSiteSubscriptionPropertyCollection.SetValue("CompatRangeKey", compatibilityRange.Serialize());
		}
		else
		{
			sPSiteSubscriptionPropertyCollection.Remove("CompatRangeKey");
		}
		sPSiteSubscriptionPropertyCollection.Update();
	}

	internal static SPCompatibilityRange GetCompatibilityRange(SPSiteSubscriptionSettings settings, bool getAdminProperty)
	{
		string value = null;
		bool flag = (getAdminProperty ? settings.TryGetAdminProperty("CompatRangeKey", out value) : settings.TryGetProperty("CompatRangeKey", out value));
		SPCompatibilityRange result = null;
		if (flag)
		{
			result = new SPCompatibilityRange(value);
		}
		return result;
	}

	public static SPCompatibilityRange GetEffectiveCompatibilityRange(SPWebApplication webapp, SPSiteSubscription siteSubscription)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		SPCompatibilityRange compatibilityRange = GetCompatibilityRange(settings, getAdminProperty: false);
		SPCompatibilityRange compatibilityRange2 = GetCompatibilityRange(settings, getAdminProperty: true);
		if (compatibilityRange2 == null)
		{
			compatibilityRange2 = webapp.CompatibilityRange;
		}
		if (compatibilityRange != null)
		{
			return compatibilityRange2.ImposeOnRange(compatibilityRange);
		}
		return compatibilityRange2;
	}

	public static SPCompatibilityRange GetAdminCompatibilityRange(SPWebApplication webapp, SPSiteSubscription siteSubscription)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		SPCompatibilityRange compatibilityRange = GetCompatibilityRange(settings, getAdminProperty: true);
		if (compatibilityRange == null)
		{
			compatibilityRange = webapp.CompatibilityRange;
		}
		return compatibilityRange;
	}

	public static SPCompatibilityRange GetPreferredCompatibilityRange(SPWebApplication webapp, SPSiteSubscription siteSubscription)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		return GetCompatibilityRange(settings, getAdminProperty: false);
	}

	public static void SetAdminCompatibilityRange(SPSiteSubscription siteSubscription, SPCompatibilityRange compatibilityRange)
	{
		SetCompatibilityRange(siteSubscription, setAdminProperty: true, compatibilityRange);
	}

	public static void SetPreferredCompatibilityRange(SPWebApplication webapp, SPSiteSubscription siteSubscription, SPCompatibilityRange compatibilityRange)
	{
		if (!webapp.Farm.CurrentUserIsAdministrator())
		{
			throw new UnauthorizedAccessException();
		}
		SetCompatibilityRange(siteSubscription, setAdminProperty: false, compatibilityRange);
	}

	public static void SetPreferredCompatibilityRange(SPSiteSubscription siteSubscription, SPCompatibilityRange compatibilityRange)
	{
		ValidateIsTenantAdmin();
		SetCompatibilityRange(siteSubscription, setAdminProperty: false, compatibilityRange);
	}

	public static bool CheckTenantPreviewFeaturesEnabled(SPSiteSubscription siteSubscription)
	{
		if (CheckAutoDisablePreviewFeatures(siteSubscription))
		{
			return false;
		}
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		if (!settings.TryGetProperty("TenantPreview", out bool value))
		{
			return true;
		}
		return value;
	}

	public static void SetTenantPreviewFeaturesEnabled(SPSiteSubscription siteSubscription, bool previewMode)
	{
		SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
		SPSiteSubscriptionPropertyCollection properties = localOrThrow.GetProperties(siteSubscription);
		properties.SetValue("TenantPreview", previewMode);
		properties.Update();
	}

	public static bool CheckLegacyWorkflowEnabled(SPSite site)
	{
		bool value = true;
		if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.LegacyWorkflowDeprecated) && site.SiteSubscription != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(site.SiteSubscription);
			bool flag = settings.TryGetProperty("LegacyWorkflow", out value);
			SPContentDatabase contentDatabase = site.ContentDatabase;
			if (!flag)
			{
				if (contentDatabase.StoredProceduresSchemaVersion >= new Version("16.0.23.0"))
				{
					ULS.SendTraceTag(5261518u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Running legacy workflow deprecation for the first time. Checking DB for workflow associations.");
					SqlParameter WorkflowCount;
					using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetTenantWorkflowCount(site.ID, out WorkflowCount);
					site.SqlSession.ExecuteNonQuery(sPSqlCommand);
					int num = 1;
					if (!DBNull.Value.Equals(WorkflowCount.Value))
					{
						num = (int)WorkflowCount.Value;
					}
					ULS.SendTraceTag(5261519u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "{0} associations found for tenant with site {1}.", num, site.Url.Replace('/', '|'));
					value = num != 0;
					SetTenantLegacyWorkflow(site, value);
				}
				else
				{
					value = true;
				}
			}
		}
		ULS.SendTraceTag(5261520u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Legacy workflow is enabled in tenant = {0} on site {1}", value, site.Url.Replace('/', '|'));
		return value;
	}

	public static void SetTenantLegacyWorkflow(SPSite site, bool enabled)
	{
		SPSiteSubscription siteSubscription = site.SiteSubscription;
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
			SPSiteSubscriptionPropertyCollection properties = localOrThrow.GetProperties(siteSubscription);
			properties.SetValue("LegacyWorkflow", enabled);
			properties.Update();
			ULS.SendTraceTag(5261521u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Legacy workflow enabled for tenant set to {0} from site {1}", enabled, site.Url.Replace('/', '|'));
		}
		else
		{
			ULS.SendTraceTag(5261522u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Site subscription settings not found on site {0}.", site.Url.Replace('/', '|'));
		}
	}

	public static bool CheckTenantIsAccessOn(SPSiteSubscription siteSubscription)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		bool value;
		if (CheckAutoDisablePreviewFeatures(siteSubscription))
		{
			if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.AccessForGov))
			{
				return settings.TryGetProperty("TenantIsAccessOn", out value) && value;
			}
			return false;
		}
		return !settings.TryGetProperty("TenantIsAccessOn", out value) || value;
	}

	public static void SetTenantIsAccessOn(SPSiteSubscription siteSubscription, bool isAccessOn)
	{
		SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
		SPSiteSubscriptionPropertyCollection properties = localOrThrow.GetProperties(siteSubscription);
		properties.SetValue("TenantIsAccessOn", isAccessOn);
		properties.Update();
	}

	public static bool CheckAutoDisablePreviewFeatures(SPSiteSubscription siteSubscription)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		if (!settings.TryGetProperty("AutoDisablePreviewFeatures", out bool value))
		{
			return false;
		}
		return value;
	}

	public static DateTime GetUpgradeDate(SPSiteSubscription siteSubscription)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
		DateTime value = default(DateTime);
		settings.TryGetAdminProperty("UpgradeDateKey", out value);
		return value;
	}

	public static void SetUpgradeDate(SPSiteSubscription siteSubscription, DateTime upgradeDate)
	{
		SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
		SPSiteSubscriptionPropertyCollection adminProperties = localOrThrow.GetAdminProperties(siteSubscription);
		adminProperties.SetValue("UpgradeDateKey", upgradeDate);
		adminProperties.Update();
	}

	public static ReleaseTrack GetReleaseTrack(SPTenantStore tenantStore)
	{
		if (tenantStore == null)
		{
			ULS.SendTraceTag(6654178u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "No release track value is retrieved because SP tenant store is null");
			return ReleaseTrack.Default;
		}
		string property = tenantStore.GetProperty("ReleaseTrack");
		if (string.IsNullOrWhiteSpace(property))
		{
			ULS.SendTraceTag(6398741u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "Release track retrieved from SP tenant store (subscription id: {0}) is null or empty", tenantStore.SiteSubscriptionId);
			return ReleaseTrack.Default;
		}
		ReleaseTrack result = ReleaseTrack.Default;
		if (!Enum.TryParse<ReleaseTrack>(property, ignoreCase: true, out result))
		{
			ULS.SendTraceTag(6398742u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Release track retrieved from SP tenant store (subscription id: {0}) is invalid: '{1}'", tenantStore.SiteSubscriptionId, property);
			return ReleaseTrack.Default;
		}
		ULS.SendTraceTag(6398743u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "Release track retrieved from SP tenant store (subscription id: {0}) is '{1}'", tenantStore.SiteSubscriptionId, result.ToString());
		return result;
	}

	public static bool IsAutoStorageLimitEnabled(SPTenantStore tenantStore)
	{
		if (tenantStore == null)
		{
			ULS.SendTraceTag(6840320u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "No Auto Storage Limit value is retrieved from SP tenant store due to a missing fundamental site.");
			return false;
		}
		if (!bool.TryParse(tenantStore.GetProperty("AutoQuotaEnabled"), out var result))
		{
			return false;
		}
		return result;
	}

	public static void SetReleaseTrack(SPSiteSubscription siteSubscription, ReleaseTrack releaseTrack)
	{
		using SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(siteSubscription.Id.Id);
		sPTenantStore.AddOrUpdateProperty("ReleaseTrack", releaseTrack.ToString());
	}
}
