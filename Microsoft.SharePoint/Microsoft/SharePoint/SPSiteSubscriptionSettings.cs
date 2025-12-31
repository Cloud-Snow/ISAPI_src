using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary> The runtime site subscription settings object.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSiteSubscriptionSettings
{
	private const string SiteSubscriptionSettingsCacheKeyPrefix = "Microsoft.SharePoint.SPSiteSubscriptionSettings";

	internal const string UserAccountDirectoryPathKey = "UserAccountDirectoryPath";

	internal const string TenantLicenseKey = "TenantLicenses";

	internal const string TenantAdministrationSiteId = "TenantAdministrationSiteId";

	internal const string TenantPortalUrl = "PortalUrl";

	internal const string TenantIsAccessOnKey = "TenantIsAccessOn";

	internal const string TenantPreviewModeKey = "TenantPreview";

	internal const string LegacyWorkflowKey = "LegacyWorkflow";

	internal const string AutoDisablePreviewFeaturesKey = "AutoDisablePreviewFeatures";

	internal const string ExcludeOfflineClientSyncKey = "ExcludeOfflineClientSync";

	internal const string OptOutOfGrooveBlockKey = "OptOutOfGrooveBlock";

	internal const string InfoPathAllowUserFormBrowserEnabling = "InfoPath_AllowUserFormBrowser_Enabling";

	internal const string RestrictUnmanagedSyncClientForTenant = "RestrictUnmanagedSyncClientForTenant";

	internal const string AllowedDomainListForSyncClient = "AllowedDomainListForSyncClient";

	internal const string ThirdPartyMdmEnabled = "ThirdPartyMdmEnabled";

	internal const string OptOutObjectCachePerRequest = "OptOutObjectCachePerRequest";

	internal const string CompatRangeKey = "CompatRangeKey";

	internal const string UpgradeDateKey = "UpgradeDateKey";

	private SPSiteSubscriptionMetadata m_subscriptionMetadata;

	private SPSubscriptionSettingsServiceApplicationProxy m_applicationProxy;

	private bool m_UseTenantStore;

	private bool m_BypassSubscriptionSettingsServiceOnWrite;

	private bool m_IsSubscriptionSettingsServiceMigrated;

	private bool m_ShouldReadFromTenantStore;

	private bool m_UseTenantStoreForFeaturePacks;

	private Guid m_siteSubscriptionId;

	private Dictionary<string, object> m_AdminProperties;

	private Dictionary<string, object> m_Properties;

	private HashSet<SPFeatureDefinition> m_FeatureDefinitions;

	public string Name
	{
		get
		{
			EnsureSubscriptionMetadata();
			return m_subscriptionMetadata.Name;
		}
	}

	internal bool MetadataExists
	{
		get
		{
			EnsureSubscriptionMetadata();
			return m_subscriptionMetadata.Exists;
		}
	}

	/// <summary> Gets the site subscription settings for a particular SPServiceContext object. </summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.SPSiteSubscriptionSettings" /> with the site subscription settings.</returns>
	/// <param name="serviceContext"></param>
	public static SPSiteSubscriptionSettings GetSettings(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		return GetSettings(serviceContext.SiteSubscriptionId);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPSiteSubscriptionSettings" />.</returns>
	/// <param name="siteSubscription"></param>
	public static SPSiteSubscriptionSettings GetSettings(SPSiteSubscription siteSubscription)
	{
		if (siteSubscription == null)
		{
			throw new ArgumentNullException("siteSubscription");
		}
		return GetSettings(siteSubscription.Id);
	}

	internal static SPSiteSubscriptionSettings GetSettings(SPSiteSubscriptionIdentifier siteSubscriptionId)
	{
		SPSiteSubscriptionSettings sPSiteSubscriptionSettings = GetCachedSettings(siteSubscriptionId);
		if (sPSiteSubscriptionSettings == null)
		{
			sPSiteSubscriptionSettings = new SPSiteSubscriptionSettings(siteSubscriptionId);
			SetCachedSettings(siteSubscriptionId, sPSiteSubscriptionSettings);
		}
		return sPSiteSubscriptionSettings;
	}

	private static SPSiteSubscriptionSettings GetCachedSettings(Guid siteSubscriptionId)
	{
		SPSiteSubscriptionSettings result = null;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			string key = string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				"Microsoft.SharePoint.SPSiteSubscriptionSettings",
				siteSubscriptionId.ToString("N")
			});
			result = (SPSiteSubscriptionSettings)current.Items[key];
		}
		return result;
	}

	private static void SetCachedSettings(Guid siteSubscriptionId, SPSiteSubscriptionSettings siteSubscriptionSettings)
	{
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			string key = string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				"Microsoft.SharePoint.SPSiteSubscriptionSettings",
				siteSubscriptionId.ToString("N")
			});
			current.Items[key] = siteSubscriptionSettings;
		}
	}

	internal void CheckFlightAndInitializeTenantStore(Guid siteSubscriptionId)
	{
		m_siteSubscriptionId = siteSubscriptionId;
		m_UseTenantStore = false;
		if (siteSubscriptionId != Guid.Empty)
		{
			try
			{
				ULS.SendTraceTag(4747277u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSiteSubscriptionSettings: Checking TenantStore flight to decide whether to initilize TenantStore for SubscriptionId '{0}'...", m_siteSubscriptionId);
				m_UseTenantStore = SPSiteSubscriptionSettingsManager.UseTenantStoreForTenantMetadata(m_siteSubscriptionId, ref m_BypassSubscriptionSettingsServiceOnWrite, ref m_IsSubscriptionSettingsServiceMigrated, ref m_ShouldReadFromTenantStore);
			}
			catch (Exception ex)
			{
				if (m_UseTenantStore)
				{
					ULS.SendTraceTag(4747279u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSiteSubscriptionSettings: Error checking flight or creating TenantStore for SubscriptionId '{0}'.", m_siteSubscriptionId);
					if (m_IsSubscriptionSettingsServiceMigrated)
					{
						throw;
					}
				}
				ULS.SendTraceTag(4747280u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSiteSubscriptionSettings: Error checking flight for TenantStore for SubscriptionId '{0}', Exception: '{1}'. Reverting to SiteSubscriptionService...", m_siteSubscriptionId, ex.ToString());
				m_UseTenantStore = false;
			}
		}
		else
		{
			ULS.SendTraceTag(4747281u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSiteSubscriptionSettings: Constructor did not get a valid SiteSubscriptionId: not checking for flight or initializing TenantStore just yet...", m_siteSubscriptionId);
		}
		if (m_UseTenantStore)
		{
			try
			{
				m_UseTenantStoreForFeaturePacks = SPTenantStore.UseTenantStoreForFeaturePacks;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(5284870u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSiteSubscriptionSettings: Error checking flight for UseTenantStoreForFeaturePack, not using Farm store for FeaturePacks. Exception '{0}'. Reverting to SiteSubscriptionService...", ex2.ToString());
				m_UseTenantStoreForFeaturePacks = false;
			}
		}
	}

	private SPSiteSubscriptionSettings(Guid siteSubscriptionId)
	{
		m_siteSubscriptionId = siteSubscriptionId;
		m_applicationProxy = SPSubscriptionSettingsServiceApplicationProxy.Local;
		if (null == m_applicationProxy)
		{
			m_AdminProperties = new Dictionary<string, object>();
			m_Properties = new Dictionary<string, object>();
		}
		CheckFlightAndInitializeTenantStore(siteSubscriptionId);
	}

	internal HashSet<SPFeatureDefinition> GetFeaturePackFeatureDefinitions()
	{
		if (m_FeatureDefinitions == null)
		{
			if (m_UseTenantStore && m_UseTenantStoreForFeaturePacks)
			{
				SPSiteSubscriptionFeaturePack sPSiteSubscriptionFeaturePack = SPSiteSubscriptionFeaturePack.CreateExistingWithSiteSubscription(m_applicationProxy, m_siteSubscriptionId);
				if (sPSiteSubscriptionFeaturePack != null)
				{
					ULS.SendTraceTag(4747282u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSiteSubscriptionSettings: GetFeaturePackFeatureDefinitions: Feature pack with Id '{0}' is avalable for SiteSubscription Id '{1}'.", sPSiteSubscriptionFeaturePack.Id, m_siteSubscriptionId);
					foreach (SPFeatureDefinition featureDefinition in sPSiteSubscriptionFeaturePack.FeatureDefinitions)
					{
						if (m_FeatureDefinitions == null)
						{
							m_FeatureDefinitions = new HashSet<SPFeatureDefinition>();
						}
						m_FeatureDefinitions.Add(featureDefinition);
					}
				}
				else
				{
					ULS.SendTraceTag(4747283u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSiteSubscriptionSettings: GetFeaturePackFeatureDefinitions: NO Feature pack avalable for SiteSubscription '{0}': assuming all features can be activated.", m_siteSubscriptionId);
				}
			}
			else if (null != m_applicationProxy)
			{
				SPSubscriptionSettingsPropertySetResult subscriptionPropertySet = m_applicationProxy.GetSubscriptionPropertySet(m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.FeaturePack);
				if (subscriptionPropertySet != null && subscriptionPropertySet.Exists)
				{
					SPSiteSubscriptionFeaturePack sPSiteSubscriptionFeaturePack2 = SPSiteSubscriptionFeaturePack.CreateExisting(m_applicationProxy, subscriptionPropertySet.PropertySetId, subscriptionPropertySet.Version, subscriptionPropertySet.Xml);
					m_FeatureDefinitions = new HashSet<SPFeatureDefinition>();
					foreach (SPFeatureDefinition featureDefinition2 in sPSiteSubscriptionFeaturePack2.FeatureDefinitions)
					{
						m_FeatureDefinitions.Add(featureDefinition2);
					}
				}
			}
		}
		return m_FeatureDefinitions;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetAdminProperty(string key, out string value)
	{
		value = null;
		if (!EnsureAdminProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_AdminProperties.TryGetValue(key, out value2))
		{
			value = (string)value2;
			return true;
		}
		return false;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetAdminProperty(string key, out int value)
	{
		value = 0;
		if (!EnsureAdminProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_AdminProperties.TryGetValue(key, out value2))
		{
			value = (int)value2;
			return true;
		}
		return false;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetAdminProperty(string key, out long value)
	{
		value = 0L;
		if (!EnsureAdminProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_AdminProperties.TryGetValue(key, out value2))
		{
			value = (long)value2;
			return true;
		}
		return false;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetAdminProperty(string key, out bool value)
	{
		value = false;
		if (!EnsureAdminProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_AdminProperties.TryGetValue(key, out value2))
		{
			value = (bool)value2;
			return true;
		}
		return false;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetAdminProperty(string key, out Guid value)
	{
		value = default(Guid);
		if (!EnsureAdminProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_AdminProperties.TryGetValue(key, out value2))
		{
			value = (Guid)value2;
			return true;
		}
		return false;
	}

	/// <returns>
	///   <see cref="T:System.Boolean" />
	/// </returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetAdminProperty(string key, out DateTime value)
	{
		value = default(DateTime);
		if (!EnsureAdminProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_AdminProperties.TryGetValue(key, out value2))
		{
			value = (DateTime)value2;
			return true;
		}
		return false;
	}

	/// <summary> Returns the string associated with the setting key. </summary>
	/// <returns> Returns a  <see cref="T:System.Boolean" /> indicating whether the setting was found.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetProperty(string key, out string value)
	{
		value = null;
		if (!EnsureProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_Properties.TryGetValue(key, out value2))
		{
			value = (string)value2;
			return true;
		}
		return false;
	}

	/// <summary> Returns the integer associated with the setting key. </summary>
	/// <returns> Returns a <see cref="T:System.Boolean" /> indicating whether the setting was found.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetProperty(string key, out int value)
	{
		value = 0;
		if (!EnsureProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_Properties.TryGetValue(key, out value2))
		{
			value = (int)value2;
			return true;
		}
		return false;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetProperty(string key, out long value)
	{
		value = 0L;
		if (!EnsureProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_Properties.TryGetValue(key, out value2))
		{
			value = (long)value2;
			return true;
		}
		return false;
	}

	/// <summary> Returns the Boolean value associated with the key. </summary>
	/// <returns> Returns a <see cref="T:System.Boolean" /> indicating whether the setting was found.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetProperty(string key, out bool value)
	{
		value = false;
		if (!EnsureProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_Properties.TryGetValue(key, out value2))
		{
			value = (bool)value2;
			return true;
		}
		return false;
	}

	/// <summary> Returns the Guid associated with the setting   key.</summary>
	/// <returns> Returns a <see cref="T:System.Boolean" /> indicating whether the setting was found.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetProperty(string key, out Guid value)
	{
		value = default(Guid);
		if (!EnsureProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_Properties.TryGetValue(key, out value2))
		{
			value = (Guid)value2;
			return true;
		}
		return false;
	}

	/// <summary> Returns the date and time setting associated with the key. </summary>
	/// <returns> Returns a <see cref="T:System.Boolean" /> indicating whether the setting was found.</returns>
	/// <param name="key"></param>
	/// <param name="value"></param>
	public bool TryGetProperty(string key, out DateTime value)
	{
		value = default(DateTime);
		if (!EnsureProperties())
		{
			return false;
		}
		object value2 = null;
		if (m_Properties.TryGetValue(key, out value2))
		{
			value = (DateTime)value2;
			return true;
		}
		return false;
	}

	private void EnsureSubscriptionMetadata()
	{
		if (m_subscriptionMetadata != null)
		{
			return;
		}
		if (m_UseTenantStore && m_ShouldReadFromTenantStore)
		{
			using (SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(m_siteSubscriptionId))
			{
				m_subscriptionMetadata = SPSiteSubscriptionMetadata.CreateNewOrExistingWithTenantStore(m_siteSubscriptionId, sPTenantStore.GetProperty("SubscriptionName"), m_applicationProxy);
				return;
			}
		}
		SPSubscriptionMetadata subscriptionMetadata = m_applicationProxy.GetSubscriptionMetadata(m_siteSubscriptionId);
		if (subscriptionMetadata != null)
		{
			m_subscriptionMetadata = SPSiteSubscriptionMetadata.CreateExisting(subscriptionMetadata, m_applicationProxy);
		}
		else
		{
			m_subscriptionMetadata = SPSiteSubscriptionMetadata.CreateNew(m_siteSubscriptionId, m_applicationProxy);
		}
	}

	private bool EnsureProperties()
	{
		if (m_Properties == null)
		{
			if (m_UseTenantStore && m_ShouldReadFromTenantStore)
			{
				string propertyNameFromTypeId = SPTenantStore.GetPropertyNameFromTypeId(SPSiteSubscriptionSettingsObjectType.Properties);
				using SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(m_siteSubscriptionId);
				ULS.SendTraceTag(4747286u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSiteSubscriptionSettings: EnsureProperties: Invoking GetProperty for Tenant '{0}'.", m_siteSubscriptionId);
				string property = sPTenantStore.GetProperty(propertyNameFromTypeId);
				if (!string.IsNullOrEmpty(property))
				{
					ULS.SendTraceTag(4747287u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSiteSubscriptionSettings: EnsureProperties: Invoking CreateExisting property collection for Tenant '{0}' with xmlData '{1}'.", m_siteSubscriptionId, property);
					SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection = SPSiteSubscriptionPropertyCollection.CreateExisting(m_applicationProxy, m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.Properties, SPTenantStore.DefaultPropertySetId, SPTenantStore.DefaultVersion, property);
					m_Properties = sPSiteSubscriptionPropertyCollection.Entries;
				}
				else
				{
					ULS.SendTraceTag(4747288u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSiteSubscriptionSettings: EnsureProperties: Creating brand new property collection for Tenant '{0}' with no xmlData.", m_siteSubscriptionId);
					m_Properties = new Dictionary<string, object>();
				}
			}
			else
			{
				try
				{
					SPSubscriptionSettingsPropertySetResult subscriptionPropertySet = m_applicationProxy.GetSubscriptionPropertySet(m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.Properties);
					if (subscriptionPropertySet.Exists)
					{
						SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection2 = SPSiteSubscriptionPropertyCollection.CreateExisting(m_applicationProxy, m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.Properties, subscriptionPropertySet.PropertySetId, subscriptionPropertySet.Version, subscriptionPropertySet.Xml);
						m_Properties = sPSiteSubscriptionPropertyCollection2.Entries;
					}
					else
					{
						m_Properties = new Dictionary<string, object>();
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4265031u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Failed to retrive SPSiteSubscriptionSettings: {0}", ex.ToString());
					return false;
				}
			}
		}
		return true;
	}

	private bool EnsureAdminProperties()
	{
		if (m_AdminProperties == null)
		{
			if (m_UseTenantStore && m_ShouldReadFromTenantStore)
			{
				string propertyNameFromTypeId = SPTenantStore.GetPropertyNameFromTypeId(SPSiteSubscriptionSettingsObjectType.AdminProperties);
				using SPTenantStore sPTenantStore = SPTenantStore.LoadFromSiteSubscriptionId(m_siteSubscriptionId);
				ULS.SendTraceTag(4747289u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSiteSubscriptionSettings: EnsureAdminProperties: Invoking GetProperty for Tenant '{0}'.", m_siteSubscriptionId);
				string property = sPTenantStore.GetProperty(propertyNameFromTypeId);
				if (!string.IsNullOrEmpty(property))
				{
					ULS.SendTraceTag(4747290u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSiteSubscriptionSettings: EnsureAdminProperties: Invoking CreateExisting property collection for Tenant '{0}' with xmlData '{1}'.", m_siteSubscriptionId, property);
					SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection = SPSiteSubscriptionPropertyCollection.CreateExisting(m_applicationProxy, m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.AdminProperties, SPTenantStore.DefaultPropertySetId, SPTenantStore.DefaultVersion, property);
					m_AdminProperties = sPSiteSubscriptionPropertyCollection.Entries;
				}
				else
				{
					ULS.SendTraceTag(4747291u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSiteSubscriptionSettings: EnsureAdminProperties: Creating brand new property collection for Tenant '{0}' with no xmlData.", m_siteSubscriptionId);
					m_AdminProperties = new Dictionary<string, object>();
				}
			}
			else
			{
				try
				{
					SPSubscriptionSettingsPropertySetResult subscriptionPropertySet = m_applicationProxy.GetSubscriptionPropertySet(m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.AdminProperties);
					if (subscriptionPropertySet.Exists)
					{
						SPSiteSubscriptionPropertyCollection sPSiteSubscriptionPropertyCollection2 = SPSiteSubscriptionPropertyCollection.CreateExisting(m_applicationProxy, m_siteSubscriptionId, SPSiteSubscriptionSettingsObjectType.AdminProperties, subscriptionPropertySet.PropertySetId, subscriptionPropertySet.Version, subscriptionPropertySet.Xml);
						m_AdminProperties = sPSiteSubscriptionPropertyCollection2.Entries;
					}
					else
					{
						m_AdminProperties = new Dictionary<string, object>();
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4265032u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Failed to retrive admin SPSiteSubscriptionSettings: {0}", ex.ToString());
					return false;
				}
			}
		}
		return true;
	}
}
