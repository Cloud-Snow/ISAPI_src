using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPSiteSubscriptionCache
{
	private SPWeb m_web;

	private ulong m_cacheFlags;

	private int m_cacheAgeMinutes = -1;

	private bool m_isTenantStore;

	internal bool IsEnabled
	{
		get
		{
			if (IsEnabledCore && m_cacheAgeMinutes != -1)
			{
				return m_web.Site.SiteSubscription != null;
			}
			return false;
		}
	}

	private bool IsEnabledCore => m_web.Site.ContentDatabase.SupportsSubSettingsCache;

	internal bool RoamingAppsEnabled => (m_cacheFlags & 1) != 0;

	internal bool ExcludeOfflineClient
	{
		get
		{
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.EnableTenantLevelClientSyncFlag))
			{
				return (m_cacheFlags & 8) != 0;
			}
			return false;
		}
	}

	internal bool CheckDomainJoined => (m_cacheFlags & 0x20) != 0;

	internal bool OptOutOfGrooveBlock => (m_cacheFlags & 0x200) != 0;

	internal bool InfoPathFormBrowserDisabled => (m_cacheFlags & 0x10) != 0;

	internal bool ThirdPartyMdmEnabled => (m_cacheFlags & 0x40) != 0;

	internal bool OfficeClientADALDisabled => (m_cacheFlags & 0x80) != 0;

	internal bool OptOutObjectCachePerRequest => (m_cacheFlags & 0x100) != 0;

	internal SPTenantAdmin.ReleaseTrack ReleaseTrack
	{
		get
		{
			if ((m_cacheFlags & 2) != 0)
			{
				return SPTenantAdmin.ReleaseTrack.FirstRelease;
			}
			return SPTenantAdmin.ReleaseTrack.Default;
		}
	}

	internal SPSiteSubscriptionCache(SPWeb web, ulong cacheFlags, int cacheAgeMinutes, bool isTenantStore)
	{
		m_web = web;
		m_cacheFlags = cacheFlags;
		m_cacheAgeMinutes = cacheAgeMinutes;
		m_isTenantStore = isTenantStore;
	}

	internal void EnsureCache()
	{
		if (!IsEnabledCore)
		{
			return;
		}
		double totalMinutes = m_web.Site.WebApplication.WebService.SiteSubscriptionCacheRefreshInterval.TotalMinutes;
		bool flag = m_cacheAgeMinutes == -1 || (double)m_cacheAgeMinutes > totalMinutes;
		ULS.SendTraceTag(5017873u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "For web '{0}' the sub settings were cached {1} minutes ago with value 0x{2}. The service's refresh interval is {3} minutes.", m_web.Url, m_cacheAgeMinutes, m_cacheFlags.ToString("X", CultureInfo.InvariantCulture), (totalMinutes + 1.0).ToString(CultureInfo.InvariantCulture));
		SPSite site = m_web.Site;
		bool flag2 = (site.Flags & SPSite.BitField.readOnlyLock) != 0;
		ULS.SendTraceTag(5017874u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Web '" + m_web.Url + "' is " + (flag2 ? string.Empty : "not") + " in a read-only state.");
		bool flag3 = site.SiteSubscription != null;
		if (flag3)
		{
			ULS.SendTraceTag(6919184u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Web '{0}' has a subscription with id {1}.", m_web.Url, site.SiteSubscription.Id.Id);
		}
		else
		{
			ULS.SendTraceTag(6919185u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Web '{0}' has NO subscription", m_web.Url);
		}
		ULS.SendTraceTag(5601096u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Web '" + m_web.Url + "' is " + (m_isTenantStore ? string.Empty : "not") + " a tenant store.");
		if (flag && !flag2 && flag3 && !m_isTenantStore)
		{
			ulong cacheFlags = 0uL;
			if (FGetFlagsFromSubSettingsService(out cacheFlags))
			{
				SaveFlagsToDatabase(cacheFlags);
			}
		}
	}

	private bool FGetFlagsFromSubSettingsService(out ulong cacheFlags)
	{
		cacheFlags = 0uL;
		bool result = false;
		if (m_web.Site.SiteSubscription != null)
		{
			try
			{
				SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(m_web.Site.SiteSubscription);
				if (settings != null)
				{
					bool value = false;
					cacheFlags = m_cacheFlags;
					if (settings.TryGetProperty("RoamApps", out value))
					{
						if (value)
						{
							cacheFlags |= 1uL;
						}
						else
						{
							cacheFlags &= 18446744073709551614uL;
						}
					}
					else
					{
						cacheFlags |= 1uL;
					}
					using (SPTenantStore sPTenantStore = SPTenantStore.TryLoadFromSiteSubscriptionId(m_web.Site.SiteSubscription.Id.Id))
					{
						if (sPTenantStore != null)
						{
							SPTenantAdmin.ReleaseTrack releaseTrack = SPTenantAdmin.GetReleaseTrack(sPTenantStore);
							if (releaseTrack == SPTenantAdmin.ReleaseTrack.FirstRelease)
							{
								cacheFlags |= 2uL;
							}
							else
							{
								cacheFlags &= 18446744073709551613uL;
							}
						}
					}
					value = false;
					if (settings.TryGetProperty("ExcludeOfflineClientSync", out value))
					{
						if (value)
						{
							cacheFlags |= 8uL;
						}
						else
						{
							cacheFlags &= 18446744073709551607uL;
						}
					}
					else
					{
						cacheFlags &= 18446744073709551607uL;
					}
					value = false;
					if (settings.TryGetProperty("OptOutOfGrooveBlock", out value))
					{
						if (value)
						{
							cacheFlags |= 512uL;
						}
						else
						{
							cacheFlags &= 18446744073709551103uL;
						}
					}
					else
					{
						cacheFlags &= 18446744073709551103uL;
					}
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AccessDeprecateIPFS))
					{
						bool value2 = true;
						if (!settings.TryGetProperty("InfoPath_AllowUserFormBrowser_Enabling", out value2))
						{
							value2 = true;
						}
						if (value2)
						{
							cacheFlags &= 18446744073709551599uL;
						}
						else
						{
							cacheFlags |= 16uL;
						}
					}
					value = false;
					if (settings.TryGetProperty("RestrictUnmanagedSyncClientForTenant", out value))
					{
						if (value)
						{
							cacheFlags |= 32uL;
						}
						else
						{
							cacheFlags &= 18446744073709551583uL;
						}
					}
					else
					{
						cacheFlags &= 18446744073709551583uL;
					}
					value = false;
					if (settings.TryGetProperty("ThirdPartyMdmEnabled", out value))
					{
						if (value)
						{
							cacheFlags |= 64uL;
						}
						else
						{
							cacheFlags &= 18446744073709551551uL;
						}
					}
					else
					{
						cacheFlags &= 18446744073709551551uL;
					}
					value = false;
					if (settings.TryGetProperty("OptOutObjectCachePerRequest", out value))
					{
						if (value)
						{
							cacheFlags |= 256uL;
						}
						else
						{
							cacheFlags &= 18446744073709551359uL;
						}
					}
					else
					{
						cacheFlags &= 18446744073709551359uL;
					}
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOfficeClientADAL))
					{
						value = false;
						if (settings.TryGetProperty("OfficeClientADALDisabled", out value))
						{
							ULS.SendTraceTag(7680461u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Found OfficeClientADALDisabled Property. Value: '{0}'", value);
							if (value)
							{
								cacheFlags |= 128uL;
							}
							else
							{
								cacheFlags &= 18446744073709551487uL;
							}
						}
						else
						{
							ULS.SendTraceTag(7680462u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Can't find OfficeClientADALDisabled Property");
							cacheFlags &= 18446744073709551487uL;
						}
					}
					ULS.SendTraceTag(5017876u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Called the subscription settings service and cached flags 0x{0} for subscription {1}", cacheFlags.ToString("X", CultureInfo.InvariantCulture), m_web.Site.SiteSubscription.Id.Id);
					result = true;
				}
				else
				{
					ULS.SendTraceTag(5017877u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "We got a null getting the subscription settings for subscription: {0}", m_web.Site.SiteSubscription.Id.Id);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5017878u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Calling the subscription settings service failed in a bad way. Site: {0} Subscription: {1} - {2}", m_web.Site.ID, m_web.Site.SiteSubscription.Id.Id, ex.ToString());
			}
		}
		else
		{
			ULS.SendTraceTag(5017879u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "The site subscription is null. How did we here?");
		}
		return result;
	}

	private void SaveFlagsToDatabase(ulong cacheFlags)
	{
		try
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SaveSubSettingsCache(m_web.Site.ID, (long)cacheFlags);
			m_web.Site.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue == 0)
			{
				ULS.SendTraceTag(5017880u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Success calling proc_SaveSubSettingsCache site: {0} cache: 0x{1}", m_web.Site.ID, cacheFlags.ToString("X", CultureInfo.InvariantCulture));
			}
			else
			{
				ULS.SendTraceTag(5017881u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed calling proc_SaveSubSettingsCache site: {0} cache: 0x{1} ReturnValue: {2}", m_web.Site.ID, cacheFlags.ToString("X", CultureInfo.InvariantCulture), sPSqlCommand.ReturnValue);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5017882u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed updating sub settings cache for site: {0} cache: 0x{1} - {2}", m_web.Site.ID, cacheFlags.ToString("X", CultureInfo.InvariantCulture), ex.ToString());
		}
		m_cacheFlags = cacheFlags;
		m_cacheAgeMinutes = 0;
	}
}
