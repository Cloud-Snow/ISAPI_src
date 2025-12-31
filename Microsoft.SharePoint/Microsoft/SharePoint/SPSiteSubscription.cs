using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.SPOnlineProvisioning;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSiteSubscription
{
	private Guid m_Id;

	private SPFarm m_Farm;

	private SPUrlZone m_Zone;

	private bool m_WasDeleted;

	private bool m_HasMultipleTenantInstances;

	private bool m_HasMultipleTenantInstancesInitialized;

	private SPSiteSubscriptionCollection m_subscriptions;

	private SPSiteSubscriptionQuotaUsage m_quotaUsage;

	public SPSiteSubscriptionIdentifier Id => new SPSiteSubscriptionIdentifier(m_Id);

	public SPSiteSubscriptionSiteCollection Sites => new SPSiteSubscriptionSiteCollection(this, m_Farm, m_Zone);

	internal bool HasMultipleTenantInstances
	{
		get
		{
			if (m_HasMultipleTenantInstancesInitialized)
			{
				return m_HasMultipleTenantInstances;
			}
			m_HasMultipleTenantInstances = false;
			if (SPGlobal.IsSPO && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.XGeoEnabled))
			{
				using SPTenantStore sPTenantStore = SPTenantStore.TryLoadFromSiteSubscriptionId(Id.Id);
				if (sPTenantStore != null)
				{
					SPTenantWorkManager sPTenantWorkManager = new SPTenantWorkManager(sPTenantStore);
					m_HasMultipleTenantInstances = sPTenantWorkManager.HasMultipleInstances;
				}
			}
			m_HasMultipleTenantInstancesInitialized = true;
			return m_HasMultipleTenantInstances;
		}
	}

	internal Guid TenantInstanceId
	{
		get
		{
			if (SPGlobal.IsSPO)
			{
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.XGeoEnabled))
				{
					using SPTenantStore sPTenantStore = SPTenantStore.TryLoadFromSiteSubscriptionId(Id.Id);
					if (sPTenantStore != null)
					{
						SPTenantWorkManager sPTenantWorkManager = new SPTenantWorkManager(sPTenantStore);
						return sPTenantWorkManager.InstanceId;
					}
				}
				return Guid.Empty;
			}
			return Guid.Empty;
		}
	}

	public long DiskUsedMB => GetQuotaExcludingSDPFreeQuota().DiskUsed;

	public long StoragePurchasedMB
	{
		get
		{
			long result = 0L;
			try
			{
				using SPTenantWorkManager sPTenantWorkManager = SPTenantWorkManager.LoadFromSiteSubscriptionId(Id.Id);
				long storageLimitMB = sPTenantWorkManager.StorageLimitMB;
				long additionalStorageLimitMB = sPTenantWorkManager.AdditionalStorageLimitMB;
				long customStorageLimitMB = sPTenantWorkManager.CustomStorageLimitMB;
				result = storageLimitMB + additionalStorageLimitMB + customStorageLimitMB;
			}
			catch (FileNotFoundException)
			{
				LogMissingFunSite("get_StoragePurchasedMB");
			}
			return result;
		}
	}

	public bool LockedDueToUsageOverage
	{
		get
		{
			bool result = false;
			string property;
			using (SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(Id.Id))
			{
				property = sPTenantStore.GetProperty("SubscriptionLockedDueToOverUsage");
			}
			bool flag = !string.IsNullOrEmpty(property);
			if (!flag)
			{
				result = false;
			}
			if (flag && !bool.TryParse(property, out result))
			{
				ULS.SendTraceTag(6666136u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.Verbose, "Failed to retreive lock property for subscription {0}. {1} was stored in the property bag instead of a bool", Id.ToString(), property);
				result = false;
			}
			return result;
		}
		set
		{
			using SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(Id.Id);
			sPTenantStore.AddOrUpdateProperty("SubscriptionLockedDueToOverUsage", value.ToString());
		}
	}

	public long FreeOneDriveQuotaMB => 1048576L;

	public bool IsAutoStorageLimitEnabled
	{
		get
		{
			using SPTenantStore sPTenantStore = SPTenantStore.TryLoadFromSiteSubscriptionId(Id.Id);
			if (sPTenantStore == null)
			{
				LogMissingFunSite("get_IsAutoStorageLimitEnabled");
				return false;
			}
			return SPTenantAdmin.IsAutoStorageLimitEnabled(sPTenantStore);
		}
		set
		{
			try
			{
				using SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(Id.Id);
				if (!sPTenantStore.IsNewTenant)
				{
					SPUserEngagement.WriteLog("QuotaChangeAutomaticStorageMode", new Dictionary<string, object> { { "enabled", value } });
				}
				sPTenantStore.AddOrUpdateProperty("AutoQuotaEnabled", value.ToString());
			}
			catch (FileNotFoundException)
			{
				LogMissingFunSite("set_IsAutoStorageLimitEnabled");
			}
		}
	}

	internal bool WasDeleted => m_WasDeleted;

	internal SPSiteSubscription(SPSiteSubscriptionCollection subscriptions, Guid id, SPFarm farm)
		: this(subscriptions, id, farm, SPUrlZone.Default)
	{
	}

	internal SPSiteSubscription(SPSiteSubscriptionCollection subscriptions, Guid id, SPFarm farm, SPUrlZone zone)
	{
		if (id == Guid.Empty)
		{
			throw new ArgumentException(SPResource.GetString("InvalidSubscriptionId", id), "id");
		}
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		m_subscriptions = subscriptions;
		m_Id = id;
		m_Farm = farm;
		m_Zone = zone;
	}

	public static SPSiteSubscription Create()
	{
		return Create(Guid.NewGuid());
	}

	internal static bool AreSubscriptionsCompatible(SPSite site1, SPSite site2, bool bThrowIfNotCompatible)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableSubscriptionCompatiblityCheck))
		{
			return true;
		}
		if (site1 == null)
		{
			throw new ArgumentNullException("site1");
		}
		if (site2 == null)
		{
			throw new ArgumentNullException("site2");
		}
		return AreSubscriptionsCompatible(site1.SiteSubscription, site2.SiteSubscription, bThrowIfNotCompatible);
	}

	internal static bool AreSubscriptionsCompatible(SPSiteSubscription sub1, SPSiteSubscription sub2, bool bThrowIfNotCompatible)
	{
		if (sub1 == null || sub2 == null)
		{
			return true;
		}
		if (sub1.Id == sub2.Id)
		{
			return true;
		}
		if (bThrowIfNotCompatible)
		{
			ULS.SendTraceTag(8131399u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.Medium, "SPSiteSubscription.AreSubscriptionsCompatible: Throwing UnauthorizedAccessException due to mismatched site subscription IDs");
			throw new UnauthorizedAccessException();
		}
		return false;
	}

	public static SPSiteSubscription Create(Guid siteSubscriptionId)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new InvalidOperationException(SPResource.GetString("NoFarmObject"));
		}
		SPSiteSubscription sPSiteSubscription = new SPSiteSubscription(null, siteSubscriptionId, local);
		ULS.SendTraceTag(896169570u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully created '{0}'.", sPSiteSubscription.ToString());
		return sPSiteSubscription;
	}

	private long GetLongProperty(SPTenantStore store, string propertyName)
	{
		if (!long.TryParse(store.GetProperty(propertyName), out var result))
		{
			return 0L;
		}
		return result;
	}

	private void LogMissingFunSite(string property)
	{
		if (!Id.Id.Equals(Guid.Empty))
		{
			ULS.SendTraceTag(6390542u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.Medium, "Unable to locate fun site for subscription {0} when accessing property {1}.", Id.ToString(), property);
		}
	}

	public void Add(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (m_WasDeleted)
		{
			throw new InvalidOperationException(SPResource.GetString("UpdatingDeletedObject"));
		}
		if (site.WebApplication.IsAdministrationWebApplication)
		{
			throw new InvalidOperationException(SPResource.GetString("AdminWebApplicationSitesCannotBeAddedToSiteSubscriptions", site.Url));
		}
		string siteSubscriptionName = site.SiteSubscriptionName;
		bool flag = !string.IsNullOrEmpty(siteSubscriptionName);
		string text = null;
		SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
		if (flag && local != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(Id);
			text = settings.Name;
		}
		bool flag2 = !string.IsNullOrEmpty(text);
		if (flag && !flag2)
		{
			throw new SPException(SPResource.GetString("CannotAddSiteToSubscriptionNoSubscriptionName", site.Url, "Set-SPAppSiteSubscriptionName"));
		}
		site.SetSiteSubscription(m_Id);
		m_Farm.ConfigurationDatabase.SetSiteSubscription(site.ID, m_Id);
		if (flag && flag2 && string.Compare(siteSubscriptionName, text, StringComparison.OrdinalIgnoreCase) != 0)
		{
			site.EnsureAppSiteDomainPrefix(overwrite: true);
		}
		SPSite.InvalidateCacheEntry(new Uri(site.Url), site.ID);
		ULS.SendTraceTag(896169571u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Added site '{0}' to '{1}'.", site.ToString(), ToString());
	}

	public void Delete()
	{
		if (m_WasDeleted)
		{
			throw new InvalidOperationException(SPResource.GetString("UpdatingDeletedObject"));
		}
		ULS.SendTraceTag(964125797u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Starting deletion of '{0}'.", ToString());
		foreach (Guid item in SPSiteSubscriptionSiteCollection.GetSiteIDsInScope(m_Farm, m_Id))
		{
			using SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(item);
			string url = sPSiteAdministration.Url;
			sPSiteAdministration.Delete();
			ULS.SendTraceTag(964125798u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Deleted site '{0}' during deletion of '{1}'.", url, ToString());
		}
		ULS.SendTraceTag(896169572u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully deleted all sites belonging to '{0}'.", ToString());
		ULS.SendTraceTag(7868816u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Calling SPServiceDataMap.ResetServiceData on '{0}'.", ToString());
		SPServiceDataMap.ResetDsnAndDeleteServiceData(m_Id);
		ULS.SendTraceTag(7868817u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully called SPServiceDataMap.ResetServiceData on '{0}'.", ToString());
		try
		{
			SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
			if (local != null)
			{
				SPSiteSubscriptionPropertyCollection properties = local.GetProperties(this);
				properties.Delete();
				ULS.SendTraceTag(1634297140u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully deleted property collection for '{0}'.", ToString());
				SPSiteSubscriptionPropertyCollection adminProperties = local.GetAdminProperties(this);
				adminProperties.Delete();
				ULS.SendTraceTag(1651341874u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully deleted administrative property collection for '{0}'.", ToString());
				local.AssignFeaturePackToSiteSubscription(null, this);
				ULS.SendTraceTag(1634297141u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully unmapped feature pack for '{0}'.", ToString());
				local.DeleteMetadata(Id);
				ULS.SendTraceTag(1413963u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Successfully deleted site subscription metadata for '{0}'.", ToString());
			}
			else
			{
				ULS.SendTraceTag(1634297142u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "No site subscription settings to delete for '{0}'.", ToString());
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1634297143u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Failed to delete site subscription settings for '{0}'. Exception details: {1}", ToString(), ex.ToString());
		}
		m_WasDeleted = true;
		ULS.SendTraceTag(964125800u, ULSCat.msoulscat_WSS_SiteSubscription, ULSTraceLevel.High, "Completed deletion of '{0}'.", ToString());
	}

	public SPSiteSubscriptionSiteCollection GetSites(SPWebApplication webApplication)
	{
		if (null == webApplication)
		{
			throw new ArgumentNullException("webApplication");
		}
		return new SPSiteSubscriptionSiteCollection(this, webApplication, m_Zone);
	}

	public SPSiteSubscriptionSiteCollection GetSites(SPContentDatabase contentDatabase)
	{
		if (null == contentDatabase)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		return new SPSiteSubscriptionSiteCollection(this, contentDatabase, m_Zone);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} Id={1}", new object[2]
		{
			GetType().Name,
			Id
		});
	}

	internal SPSiteSubscriptionQuotaUsage GetQuotaExcludingSDPFreeQuota()
	{
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.QuotaToUsage))
		{
			m_quotaUsage = SPQuotaJobHelper.GetCachedDiskValues(Id.Id);
		}
		else
		{
			m_quotaUsage = SPQuotaJobHelper.GetSubscriptionQuota(this);
		}
		return m_quotaUsage;
	}

	internal void ValidateAsMigrationTarget(ServiceExtensionType serviceType)
	{
		ULS.SendTraceTag(5309531u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Validating site subscription with ID {0} as migration target for service type '{1}'", Id, serviceType);
		if (WasDeleted)
		{
			throw new InvalidOperationException(SPResource.GetString("SiteSubscriptionCannotBeUsedForMigration", Id, "WasDeleted"));
		}
	}

	internal List<SPContentDatabase> GetDiskUsedDatabases()
	{
		if (m_Farm == null)
		{
			throw new InvalidOperationException(SPResource.GetString("NoFarmObject"));
		}
		return (from dbId in m_Farm.ConfigurationDatabase.GetDiskUsedDatabases(null, null, m_Id)
			select m_Farm.GetObject(dbId) as SPContentDatabase).ToList();
	}
}
