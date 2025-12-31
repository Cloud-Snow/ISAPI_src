using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.Linq;
using System.Security.Principal;
using System.Text.RegularExpressions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

public class SPTenantWorkManager : ITenantLifeCycleWorkItem, ISiteCollectionLifeCycleWorkItem, IAsyncTenantWorkItem, IDisposable
{
	private const string HeartbeatTenantSubstring = "SPOProvHeartbeat";

	private const string LDAPFilter_SecurityGroupFormat = "(&(objectCategory=group)(groupType:1.2.840.113556.1.4.803:=-2147483648)(msOnline-WellKnownObject={0}))";

	private const string TenantAdminsGroupName = "tenantadmins";

	protected SPTenantStore m_tenantStore;

	protected Guid m_companyId;

	private string m_tenantAdminSid;

	public Guid SiteSubscriptionId
	{
		get
		{
			if (m_tenantStore != null && m_tenantStore.SiteSubscription != null)
			{
				return m_tenantStore.SiteSubscription.Id.Id;
			}
			throw new ApplicationException(string.Format(CultureInfo.InvariantCulture, "There is no site subscription id defined for this tenant object [CompanyId={0}].", new object[1] { CompanyId }));
		}
	}

	public Guid CompanyId => m_companyId;

	public string AdOU
	{
		get
		{
			return GetStringProperty("AdOU");
		}
		private set
		{
			ParameterValidater.ValidateString("value", value);
			string adOU = AdOU;
			if (!string.IsNullOrEmpty(adOU))
			{
				bool flag = true;
				try
				{
					if (string.Compare(value, adOU, StringComparison.OrdinalIgnoreCase) != 0)
					{
						string text = SPTenantHelper.ParseFirstOUFromADOU(value);
						string text2 = SPTenantHelper.ParseFirstOUFromADOU(adOU);
						if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2) && string.Compare(text, text2, StringComparison.OrdinalIgnoreCase) == 0)
						{
							ULS.SendTraceTag(6587280u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "ADOU_set: Detected TenantIdentityMove (FirstOU does not change): Allowing ADOU change from [" + adOU + "] to [" + value + "]");
							flag = false;
						}
						else
						{
							ULS.SendTraceTag(6587281u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "ADOU_set: Detected TenantTakeOver (FirstOU also changed): Disallowing ADOU change from [" + adOU + "] to [" + value + "]");
							flag = true;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6587282u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "ADOU_set: Exception in parsing FirstOU for Tenant: " + ex.ToString());
					flag = true;
				}
				if (flag)
				{
					ThrowIfNotEqualForImmutableProperties("AdOU", adOU, value);
					return;
				}
			}
			AddOrUpdateProperty("AdOU", value);
		}
	}

	public string DsFqdn
	{
		get
		{
			return GetStringProperty("DsFqdn");
		}
		private set
		{
			ParameterValidater.ValidateString("value", value);
			AddOrUpdateProperty("DsFqdn", value.ToString());
		}
	}

	public bool IsSynthetic => !string.IsNullOrEmpty(SyntheticContext);

	public SPTenantStore TenantStore => m_tenantStore;

	public SPSiteSubscription SiteSubscription => TenantStore.SiteSubscription;

	public Guid SubscriptionID => TenantStore.SiteSubscriptionId;

	public Guid CustomDbId => TenantStore.DatabaseId;

	public SPContentDatabase Database => TenantStore.Database;

	public string InitialDomain
	{
		get
		{
			string text = string.Empty;
			foreach (KeyValuePair<string, VerifiedDomain> verifiedDomain in VerifiedDomains)
			{
				if (verifiedDomain.Value.IsInitialDomain)
				{
					if (!string.IsNullOrEmpty(text))
					{
						throw new ApplicationException(string.Format(CultureInfo.InvariantCulture, "Multiple initial domains not allowed.  Invalid state. [CompanyId={0}].", new object[1] { CompanyId }));
					}
					text = verifiedDomain.Value.Domain;
				}
			}
			return text;
		}
	}

	public string CompanyDomainPrefix
	{
		get
		{
			if (!string.IsNullOrEmpty(CustomSitePrefix))
			{
				return CustomSitePrefix;
			}
			string empty = string.Empty;
			string initialDomain = InitialDomain;
			int num = initialDomain.IndexOf('.');
			empty = ((num != -1) ? initialDomain.Substring(0, num) : initialDomain);
			if (string.IsNullOrEmpty(empty))
			{
				throw new ApplicationException(string.Format(CultureInfo.InvariantCulture, "Failed to parse domain prefix from initial domain. [CompanyId={0}].", new object[1] { CompanyId }));
			}
			return empty;
		}
	}

	public string RootVanityDomain
	{
		get
		{
			foreach (KeyValuePair<string, VerifiedDomain> verifiedDomain in VerifiedDomains)
			{
				if (verifiedDomain.Value.IsRootVanityDomain)
				{
					return verifiedDomain.Value.Domain;
				}
			}
			return null;
		}
	}

	public string PublicVanityDomain
	{
		get
		{
			foreach (KeyValuePair<string, VerifiedDomain> verifiedDomain in VerifiedDomains)
			{
				if (verifiedDomain.Value.IsPublicVanityDomain)
				{
					return verifiedDomain.Value.Domain;
				}
			}
			return null;
		}
	}

	public bool HasMultipleInstances
	{
		get
		{
			return GetBoolProperty("HasMultipleInstances");
		}
		set
		{
			AddOrUpdateProperty("HasMultipleInstances", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public Guid InstanceId
	{
		get
		{
			return GetGuidProperty("InstanceId");
		}
		private set
		{
			AddOrUpdateProperty("InstanceId", value.ToString());
		}
	}

	public string DisplayName
	{
		get
		{
			return GetStringProperty("DisplayName");
		}
		private set
		{
			ParameterValidater.ValidateString("value", value);
			string displayName = DisplayName;
			if (!string.IsNullOrEmpty(displayName))
			{
				if (!displayName.Equals(value))
				{
					string output = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: Cannot change [PropertyName={0}] [Current={1}], [Target={2}], [CompanyId={3}], ignoring request.", "DisplayName", displayName, value, CompanyId);
					ULS.SendTraceTag(6154193u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, output);
				}
			}
			else
			{
				AddOrUpdateProperty("DisplayName", value);
			}
		}
	}

	public string PreferredLanguage
	{
		get
		{
			return GetStringProperty("PreferredLanguage");
		}
		private set
		{
			ParameterValidater.ValidateString("value", value);
			string preferredLanguage = PreferredLanguage;
			if (!string.IsNullOrEmpty(preferredLanguage))
			{
				if (!preferredLanguage.Equals(value))
				{
					string output = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: Cannot change [PropertyName={0}] [Current={1}], [Target={2}], [CompanyId={3}], ignoring request.", "PreferredLanguage", preferredLanguage, value, CompanyId);
					ULS.SendTraceTag(6154194u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, output);
				}
			}
			else
			{
				if (value.Equals("sr-latn-cs", StringComparison.OrdinalIgnoreCase) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.EnableNewSerbianLocale))
				{
					value = "sr-latn-rs";
				}
				AddOrUpdateProperty("PreferredLanguage", value);
			}
		}
	}

	public DateTime CreatedTime
	{
		get
		{
			string stringProperty = GetStringProperty("CreatedTime");
			if (!string.IsNullOrEmpty(stringProperty))
			{
				return DateTime.ParseExact(stringProperty, CultureInfo.InvariantCulture.DateTimeFormat.UniversalSortableDateTimePattern, CultureInfo.InvariantCulture);
			}
			return DateTime.MinValue;
		}
		private set
		{
			ParameterValidater.ValidateNotNull("value", value);
			DateTime createdTime = CreatedTime;
			if (!createdTime.Equals(DateTime.MinValue))
			{
				if (!createdTime.Equals(value) && !createdTime.Equals(DateTime.MinValue))
				{
					string output = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: Cannot change [PropertyName={0}] [Current={1}], [Target={2}], [CompanyId={3}], ignoring request.", "CreatedTime", createdTime, value, CompanyId);
					ULS.SendTraceTag(6154195u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, output);
				}
			}
			else
			{
				AddOrUpdateProperty("CreatedTime", value.ToString(CultureInfo.InvariantCulture.DateTimeFormat.UniversalSortableDateTimePattern, CultureInfo.InvariantCulture));
			}
		}
	}

	public string RoutingTag
	{
		get
		{
			return GetStringProperty("RoutingTag");
		}
		private set
		{
			ParameterValidater.ValidateString("value", value);
			string routingTag = RoutingTag;
			if (!string.IsNullOrEmpty(routingTag))
			{
				if (!routingTag.Equals(value))
				{
					string output = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: Cannot change [PropertyName={0}] [Current={1}], [Target={2}], [CompanyId={3}], ignoring request.", "RoutingTag", routingTag, value, CompanyId);
					ULS.SendTraceTag(6154196u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, output);
				}
			}
			else
			{
				AddOrUpdateProperty("RoutingTag", value);
			}
		}
	}

	public string ReleaseTrack
	{
		get
		{
			return GetStringProperty("ReleaseTrack");
		}
		private set
		{
			if (!string.IsNullOrEmpty(value))
			{
				AddOrUpdateProperty("ReleaseTrack", value);
			}
			else
			{
				AddOrUpdateProperty("ReleaseTrack", string.Empty);
			}
		}
	}

	public string TenantTypeTag
	{
		get
		{
			return GetStringProperty(PropertyConstants.TenantTypeTag);
		}
		private set
		{
			ParameterValidater.ValidateString("value", value);
			string tenantTypeTag = TenantTypeTag;
			if (!string.IsNullOrEmpty(tenantTypeTag))
			{
				if (!tenantTypeTag.Equals(value))
				{
					string output = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: Cannot change [PropertyName={0}] [Current={1}], [Target={2}], [CompanyId={3}], ignoring request.", PropertyConstants.TenantTypeTag, tenantTypeTag, value, CompanyId);
					ULS.SendTraceTag(6154197u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, output);
				}
			}
			else
			{
				AddOrUpdateProperty(PropertyConstants.TenantTypeTag, value);
			}
		}
	}

	public string TenantVersion
	{
		get
		{
			return GetStringProperty("TenantVersion");
		}
		internal set
		{
			ParameterValidater.ValidateString("value", value);
			Version version = SPTenantHelper.ParseVersionFromString(value);
			ParameterValidater.ValidateNotNull("targetVersion", version);
			string tenantVersion = TenantVersion;
			if (!string.IsNullOrEmpty(tenantVersion) && !tenantVersion.Equals(value) && version.CompareTo(SPTenantHelper.ParseVersionFromString(tenantVersion)) < 0)
			{
				string message = string.Format(CultureInfo.InvariantCulture, "TenantVersion cannot be change to an earlier version [Current={0}], [Target={1}], [CompanyId={2}]", new object[3] { tenantVersion, version, CompanyId });
				throw new ApplicationException(message);
			}
			AddOrUpdateProperty("TenantVersion", value);
			SetTenantAdminCompatibilityRange();
		}
	}

	public long StorageLimitMB
	{
		get
		{
			return GetLongProperty("StorageLimitMB");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("StorageLimitMB", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public long AdditionalStorageLimitMB
	{
		get
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.Default1TBQuota, new KeyValuePair<string, string>[0]);
			if (expFeature.Enabled)
			{
				return 1038336L;
			}
			return GetLongProperty("AdditionalStorageLimitMB");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("AdditionalStorageLimitMB", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public long CustomStorageLimitMB
	{
		get
		{
			return GetLongProperty("CustomStorageLimitMB");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("CustomStorageLimitMB", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public double ResourceUsageLimit
	{
		get
		{
			return GetDoubleProperty("ResourceUsageLimit");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("ResourceUsageLimit", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public double AdditionalResourceUsageLimit
	{
		get
		{
			return GetDoubleProperty("AdditionalResourceUsageLimit");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("AdditionalResourceUsageLimit", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public double AppSeatsQuota
	{
		get
		{
			return GetDoubleProperty("AppSeatsQuota");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("AppSeatsQuota", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public double AppInstanceCountQuota
	{
		get
		{
			return GetDoubleProperty("AppInstanceCountQuota");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("AppInstanceCountQuota", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public double WebSpaceQuota
	{
		get
		{
			return GetDoubleProperty("WebSpaceQuota");
		}
		set
		{
			ParameterValidater.ValidateDoubleAgainstNegative("value", value);
			AddOrUpdateProperty("WebSpaceQuota", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public string SyntheticContext
	{
		get
		{
			return GetStringProperty("SyntheticContext");
		}
		set
		{
			AddOrUpdateProperty("SyntheticContext", string.IsNullOrEmpty(value) ? string.Empty : value);
		}
	}

	public int ExpectedUserLicenses
	{
		get
		{
			return GetIntegerProperty("ExpectedUserLicenses");
		}
		set
		{
			ParameterValidater.ValidateIntegerAgainstNegative("ExpectedUserLicenses", value);
			AddOrUpdateProperty("ExpectedUserLicenses", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	[Obsolete("The FeaturePack property is obsolete in O15.  Use TenantLicenses for checks")]
	public string FeaturePack
	{
		get
		{
			return GetStringProperty("FeaturePack");
		}
		set
		{
			ParameterValidater.ValidateString("FeaturePack", value);
			AddOrUpdateProperty("FeaturePack", value);
		}
	}

	public long BandwidthLimitMB
	{
		get
		{
			return GetLongProperty("BandwidthLimitMB");
		}
		set
		{
			ParameterValidater.ValidateIntegerAgainstNegative("BandwidthLimitMB", value);
			AddOrUpdateProperty("BandwidthLimitMB", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public ICollection<string> TenantLicenses => new List<string>(from tenantLicense in AllTenantLicenses
		where !tenantLicense.Value.State.Equals("Deleted", StringComparison.OrdinalIgnoreCase)
		select tenantLicense.Key);

	public IDictionary<string, TenantLicense> AllTenantLicenses
	{
		get
		{
			SPList sPList = TenantStore.TryGetList("TenantLicensesList");
			IDictionary<string, TenantLicense> dictionary = new Dictionary<string, TenantLicense>();
			if (sPList != null)
			{
				foreach (SPListItem item in sPList.GetItems())
				{
					string text = (string)item["LicenseType"];
					string state = (item.Fields.ContainsField("LicenseState") ? ((string)item["LicenseState"]) : "Enabled");
					if (!string.IsNullOrEmpty(text))
					{
						dictionary.Add(text, new TenantLicense
						{
							Name = text,
							State = state
						});
					}
				}
			}
			return dictionary;
		}
		set
		{
			SPList sPList = TenantStore.TryGetList("TenantLicensesList");
			if (sPList == null || IsTenantLicenseListOldVersion(sPList))
			{
				if (sPList != null)
				{
					ULS.SendTraceTag(6154198u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Old Version Tenant License List found for tenant {0}, removing the old list {1}.", CompanyId, sPList.ID);
					sPList.Delete();
				}
				sPList = TenantStore.AddGenericList("TenantLicensesList", "A list of all the tenantContext licenses for the tenantContext");
				sPList.Fields.Add("LicenseType", SPFieldType.Text, bRequired: true);
				sPList.Fields.Add("LicenseState", SPFieldType.Text, bRequired: true);
				sPList.Update();
			}
			SPListItemCollection items = sPList.GetItems();
			Dictionary<string, TenantLicense> dictionary = new Dictionary<string, TenantLicense>(value, StringComparer.OrdinalIgnoreCase);
			List<SPListItem> list = new List<SPListItem>();
			foreach (SPListItem item in items)
			{
				string text = (string)item["LicenseType"];
				if (!dictionary.ContainsKey(text))
				{
					ULS.SendTraceTag(6154199u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Plan to remove TenantLicense [Tenant={0}] [License={1}].", CompanyId, text);
					list.Add(item);
				}
				else
				{
					item["LicenseState"] = dictionary[text].State;
					ULS.SendTraceTag(6154200u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Updating an existing TenantLicense value [Tenant={0}] [License={1}]", CompanyId, text);
					item.Update();
				}
				dictionary.Remove(text);
			}
			foreach (SPListItem item2 in list)
			{
				item2.Delete();
			}
			foreach (KeyValuePair<string, TenantLicense> item3 in dictionary)
			{
				ULS.SendTraceTag(6154201u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Adding a new Tenant License value [Tenant={0}] [License={1}]", CompanyId, item3);
				SPListItem sPListItem2 = sPList.AddItem();
				sPListItem2["LicenseType"] = item3.Key;
				sPListItem2["LicenseState"] = item3.Value.State;
				sPListItem2.Update();
			}
			sPList.Update();
		}
	}

	public string TenantLicensesString => string.Join(",", TenantLicenses);

	public bool Migrating
	{
		get
		{
			return GetBoolProperty("Migrating");
		}
		set
		{
			AddOrUpdateProperty("Migrating", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public int ProjectDBLimit
	{
		get
		{
			return GetIntegerProperty("ProjectDBLimit");
		}
		set
		{
			ParameterValidater.ValidateIntegerAgainstNegative("ProjectDBLimit", value);
			AddOrUpdateProperty("ProjectDBLimit", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public int ProjectDBSizeQuota
	{
		get
		{
			return GetIntegerProperty("ProjectDBSizeQuota");
		}
		set
		{
			ParameterValidater.ValidateIntegerAgainstNegative("ProjectDBSizeQuota", value);
			AddOrUpdateProperty("ProjectDBSizeQuota", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public string SpoDedicatedVanityDomainRoot
	{
		get
		{
			return GetStringProperty("SpoDedicatedVanityDomainRoot");
		}
		set
		{
			AddOrUpdateProperty("SpoDedicatedVanityDomainRoot", string.IsNullOrEmpty(value) ? string.Empty : value);
		}
	}

	public bool PendingDeletion
	{
		get
		{
			return GetBoolProperty("PendingDeletion");
		}
		set
		{
			AddOrUpdateProperty("PendingDeletion", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public LicenseTypeCode LicenseType
	{
		get
		{
			string stringProperty = GetStringProperty("LicenseType");
			if (string.IsNullOrEmpty(stringProperty))
			{
				return LicenseTypeCode.None;
			}
			return (LicenseTypeCode)Enum.Parse(typeof(LicenseTypeCode), stringProperty);
		}
		set
		{
			AddOrUpdateProperty("LicenseType", value.ToString());
		}
	}

	public string LicenseStatus
	{
		get
		{
			return GetStringProperty("LicenseStatus");
		}
		set
		{
			ParameterValidater.ValidateString("LicenseStatus", value);
			AddOrUpdateProperty("LicenseStatus", value);
		}
	}

	public IDictionary<string, VerifiedDomain> VerifiedDomains
	{
		get
		{
			SPList sPList = TenantStore.TryGetList("TenantVerifiedDomains");
			IDictionary<string, VerifiedDomain> dictionary = new Dictionary<string, VerifiedDomain>();
			if (sPList != null)
			{
				foreach (SPListItem item in sPList.GetItems())
				{
					string text = (string)item["VerifiedDomainsDomainName"];
					if (dictionary.ContainsKey(text))
					{
						ULS.SendTraceTag(7451928u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPTenantWorkManager: Duplicate Verified Domain found for tenant [Tenant={0}] [Domain={1}]", CompanyId, text);
						continue;
					}
					dictionary.Add(text, new VerifiedDomain
					{
						Domain = text,
						DomainType = (string)item["VerifiedDomainsDomainType"],
						IsInitialDomain = (bool)item["VerifiedDomainsIsInitialDomain"],
						IsRootVanityDomain = (bool)item["VerifiedDomainsIsRootVanityDomain"],
						IsPublicVanityDomain = (bool)item["VerifiedDomainsIsPublicVanityDomain"],
						IsFullyRedelegatedDomain = (bool)item["VerifiedDomainsIsFullyRedelegatedField"],
						IsOwnedByTenant = (bool)item["VerifiedDomainsIsOwnedByTenant"],
						IsYammerActivated = (bool)item["VerifiedDomainsIsYammerActivatedField"]
					});
				}
			}
			return dictionary;
		}
		set
		{
			SPList sPList = TenantStore.TryGetList("TenantVerifiedDomains");
			if (sPList == null)
			{
				sPList = TenantStore.AddGenericList("TenantVerifiedDomains", "A list of all the verified domains for the tenantContext");
				sPList.Fields.Add("VerifiedDomainsDomainName", SPFieldType.Text, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsDomainType", SPFieldType.Text, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsIsInitialDomain", SPFieldType.Boolean, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsIsRootVanityDomain", SPFieldType.Boolean, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsIsPublicVanityDomain", SPFieldType.Boolean, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsIsFullyRedelegatedField", SPFieldType.Boolean, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsIsOwnedByTenant", SPFieldType.Boolean, bRequired: true);
				sPList.Fields.Add("VerifiedDomainsIsYammerActivatedField", SPFieldType.Boolean, bRequired: true);
				sPList.Update();
			}
			if (sPList != null && !sPList.Fields.ContainsField("VerifiedDomainsIsFullyRedelegatedField"))
			{
				sPList.Fields.Add("VerifiedDomainsIsFullyRedelegatedField", SPFieldType.Boolean, bRequired: true);
			}
			if (sPList != null && !sPList.Fields.ContainsField("VerifiedDomainsIsOwnedByTenant"))
			{
				sPList.Fields.Add("VerifiedDomainsIsOwnedByTenant", SPFieldType.Boolean, bRequired: true);
			}
			if (sPList != null && !sPList.Fields.ContainsField("VerifiedDomainsIsYammerActivatedField"))
			{
				sPList.Fields.Add("VerifiedDomainsIsYammerActivatedField", SPFieldType.Boolean, bRequired: true);
			}
			SPListItemCollection items = sPList.GetItems();
			Dictionary<string, VerifiedDomain> dictionary = new Dictionary<string, VerifiedDomain>(value, StringComparer.OrdinalIgnoreCase);
			new List<SPListItem>();
			foreach (SPListItem item in items)
			{
				string text = (string)item["VerifiedDomainsDomainName"];
				if (!dictionary.ContainsKey(text))
				{
					ULS.SendTraceTag(6154202u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Updating a verified domain that the tenant no longer owns [Tenant={0}] [Domain={1}]", CompanyId, text);
					item["VerifiedDomainsDomainType"] = "NoneSpecified";
					item["VerifiedDomainsIsInitialDomain"] = false;
					item["VerifiedDomainsIsRootVanityDomain"] = false;
					item["VerifiedDomainsIsPublicVanityDomain"] = false;
					item["VerifiedDomainsIsFullyRedelegatedField"] = false;
					item["VerifiedDomainsIsOwnedByTenant"] = false;
					item["VerifiedDomainsIsYammerActivatedField"] = false;
					item.Update();
				}
				else
				{
					VerifiedDomain verifiedDomain = dictionary[text];
					item["VerifiedDomainsDomainType"] = verifiedDomain.DomainType;
					item["VerifiedDomainsIsInitialDomain"] = verifiedDomain.IsInitialDomain;
					item["VerifiedDomainsIsRootVanityDomain"] = verifiedDomain.IsRootVanityDomain;
					item["VerifiedDomainsIsPublicVanityDomain"] = verifiedDomain.IsPublicVanityDomain;
					item["VerifiedDomainsIsFullyRedelegatedField"] = verifiedDomain.IsFullyRedelegatedDomain;
					item["VerifiedDomainsIsOwnedByTenant"] = verifiedDomain.IsOwnedByTenant;
					item["VerifiedDomainsIsYammerActivatedField"] = verifiedDomain.IsYammerActivated;
					ULS.SendTraceTag(6154203u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Updating an existing verified domain value [Tenant={0}] New Values - [Domain={1}] [Type={2}] [IsInitialDomain={3}] [IsRootVanityDomain={4}] [IsPublicVanityDomain={5}] [IsFullyRedelegatedDomain={6}] [IsYammerActivated={7}]", CompanyId, text, verifiedDomain.DomainType, verifiedDomain.IsInitialDomain, verifiedDomain.IsRootVanityDomain, verifiedDomain.IsPublicVanityDomain, verifiedDomain.IsFullyRedelegatedDomain, verifiedDomain.IsYammerActivated);
					item.Update();
				}
				dictionary.Remove(text);
			}
			foreach (KeyValuePair<string, VerifiedDomain> item2 in dictionary)
			{
				ULS.SendTraceTag(6154204u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Adding a new verified domain value [Tenant={0}] [Domain={1}]", CompanyId, item2);
				SPListItem sPListItem2 = sPList.AddItem();
				sPListItem2["VerifiedDomainsDomainName"] = item2.Key;
				sPListItem2["VerifiedDomainsDomainType"] = item2.Value.DomainType;
				sPListItem2["VerifiedDomainsIsInitialDomain"] = item2.Value.IsInitialDomain;
				sPListItem2["VerifiedDomainsIsRootVanityDomain"] = item2.Value.IsRootVanityDomain;
				sPListItem2["VerifiedDomainsIsPublicVanityDomain"] = item2.Value.IsPublicVanityDomain;
				sPListItem2["VerifiedDomainsIsFullyRedelegatedField"] = item2.Value.IsFullyRedelegatedDomain;
				sPListItem2["VerifiedDomainsIsOwnedByTenant"] = item2.Value.IsOwnedByTenant;
				sPListItem2["VerifiedDomainsIsYammerActivatedField"] = item2.Value.IsYammerActivated;
				sPListItem2.Update();
			}
			ULS.SendTraceTag(6154205u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Committing verified domain values [Tenant={0}]", CompanyId);
			sPList.Update();
		}
	}

	public string PortalUrl
	{
		get
		{
			return GetStringProperty("PortalUrl");
		}
		set
		{
			ParameterValidater.ValidateString("PortalUrl", value);
			AddOrUpdateProperty("PortalUrl", value);
		}
	}

	public string State
	{
		get
		{
			return GetStringProperty("State");
		}
		set
		{
			ParameterValidater.ValidateString("value", value);
			ParameterValidater.ValidateEnumValueDefined(typeof(TenantState), "value", value);
			AddOrUpdateProperty("State", value);
		}
	}

	public string VerifiedDomainName
	{
		get
		{
			return GetStringProperty("VerifiedDomainName");
		}
		set
		{
			ParameterValidater.ValidateString("value", value);
			AddOrUpdateProperty("VerifiedDomainName", value);
		}
	}

	public DNSSettings DNSSettings
	{
		get
		{
			if (TestLicense("SPO_Dedicated") && !IsSynthetic)
			{
				string stringProperty = GetStringProperty("DNSSettings");
				if (string.IsNullOrEmpty(stringProperty))
				{
					return DNSSettings.None;
				}
				return (DNSSettings)Enum.Parse(typeof(DNSSettings), stringProperty);
			}
			return DNSSettings.CoreSites | DNSSettings.VanityDomains | DNSSettings.AppsDomain;
		}
		set
		{
			if (!TestLicense("SPO_Dedicated"))
			{
				throw new ApplicationException("DNSSettings can only be set for dedicated tenants");
			}
			AddOrUpdateProperty("DNSSettings", value.ToString());
		}
	}

	public string CustomSitePrefix
	{
		get
		{
			return GetStringProperty("CustomSitePrefix");
		}
		set
		{
			ParameterValidater.ValidateString("value", value);
			AddOrUpdateProperty("CustomSitePrefix", value);
		}
	}

	[Obsolete("The HasProject property is obsolete in O15.  All code calling this should eventually switch over to checking licenses.")]
	public bool HasProject => TestLicense("SPO_Project");

	[Obsolete("The HasDeskless property is obsolete in O15.  All code calling this should eventually switch over to checking licenses.")]
	public bool HasDeskless => TestLicense("SPO_Deskless");

	public List<string> AssignedPlans
	{
		get
		{
			SPList sPList = TenantStore.TryGetList("AssignedPlanList");
			List<string> list = new List<string>();
			if (sPList != null)
			{
				foreach (SPListItem item in sPList.GetItems())
				{
					string text = (string)item["Plan"];
					if (!string.IsNullOrEmpty(text))
					{
						list.Add(text);
					}
				}
			}
			return list;
		}
		set
		{
			SPList sPList = TenantStore.TryGetList("AssignedPlanList");
			if (sPList == null)
			{
				sPList = TenantStore.AddGenericList("AssignedPlanList", "A list of all SPO plans assigned to the tenant");
				sPList.Fields.Add("Plan", SPFieldType.Text, bRequired: true);
				sPList.Update();
			}
			SPListItemCollection items = sPList.GetItems();
			List<SPListItem> list = new List<SPListItem>();
			foreach (SPListItem item in items)
			{
				string text = (string)item["Plan"];
				if (!value.Contains(text))
				{
					ULS.SendTraceTag(6296094u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Plan to remove AssignedPlan [Tenant={0}] [Plan={1}].", CompanyId, text);
					list.Add(item);
				}
				else
				{
					ULS.SendTraceTag(6296095u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unchanged AssignedPlan [Tenant={0}] [Plan={1}].", CompanyId, text);
				}
				value.Remove(text);
			}
			foreach (SPListItem item2 in list)
			{
				item2.Delete();
			}
			foreach (string item3 in value)
			{
				ULS.SendTraceTag(6296096u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Adding a new Assigned Plan value [Tenant={0}] [Plan={1}]", CompanyId, item3);
				SPListItem sPListItem2 = sPList.AddItem();
				sPListItem2["Plan"] = item3;
				sPListItem2.Update();
			}
			sPList.Update();
		}
	}

	public bool PublicSiteDisabled
	{
		get
		{
			return GetBoolProperty("PublicSiteDisabled");
		}
		internal set
		{
			AddOrUpdateProperty("PublicSiteDisabled", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public bool EdgeEnabled
	{
		get
		{
			return GetBoolProperty("EdgeEnabled");
		}
		set
		{
			AddOrUpdateProperty("EdgeEnabled", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	public int CompatibilityLevel => int.Parse(TenantVersion.Substring(0, 2), CultureInfo.InvariantCulture);

	public bool IsInBackwardCompatibilityMode => SPTenantHelper.MatchesBackwardCompatibilityMode(CompatibilityLevel);

	public bool IsInNativeCompatibilityMode => SPTenantHelper.MatchesNativeCompatibilityMode(CompatibilityLevel);

	public bool IsNewTenant => m_tenantStore.IsNewTenant;

	public SPTenantWorkManager(SPTenantStore tenantStore)
	{
		ParameterValidater.ValidateNotNull("tenantStore", tenantStore);
		m_companyId = tenantStore.CompanyId;
		m_tenantStore = tenantStore;
	}

	public static SPTenantWorkManager LoadFromCompanyId(Guid companyId)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("companyId", companyId);
		return new SPTenantWorkManager(SPTenantStore.LoadFromCompanyId(companyId));
	}

	public static SPTenantWorkManager LoadFromSiteSubscriptionId(Guid siteSubscriptionId)
	{
		return new SPTenantWorkManager(SPTenantStore.LoadFromSiteSubscriptionId(siteSubscriptionId));
	}

	public static SPTenantWorkManager LoadFromWorkItem(SPWorkItem workItem)
	{
		ParameterValidater.ValidateNotNull("workItem", workItem);
		return new SPTenantWorkManager(SPTenantStore.LoadFromWorkItem(workItem));
	}

	public static SPTenantWorkManager CreateOrLoad(Guid companyId)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("companyId", companyId);
		SPTenantStore tenantStore = SPTenantStore.CreateOrLoad(companyId);
		return new SPTenantWorkManager(tenantStore);
	}

	public static SPTenantWorkManager CreateOrLoad(Guid companyId, Guid siteSubscriptionId)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("companyId", companyId);
		SPTenantStore tenantStore = SPTenantStore.CreateOrLoad(companyId, siteSubscriptionId);
		return new SPTenantWorkManager(tenantStore);
	}

	public void UpdateTenant(SPTenantInfo spTenantInfo)
	{
		ParameterValidater.ValidateNotNull("spTenantInfo", spTenantInfo);
		ParameterValidater.ValidateString("adOU", spTenantInfo.AdOU);
		ParameterValidater.ValidateString("displayName", spTenantInfo.DisplayName);
		ParameterValidater.ValidateString("dsFqdn", spTenantInfo.DsFqdn);
		ParameterValidater.ValidateGuidAgainstEmpty("companyId", spTenantInfo.CompanyId);
		ParameterValidater.ValidateString("featurePack", spTenantInfo.FeaturePack);
		ParameterValidater.ValidateString("preferredLanguage", spTenantInfo.PreferredLanguage);
		ParameterValidater.ValidateString("tenantVersion", spTenantInfo.TenantVersion);
		ParameterValidater.ValidateIntegerAgainstNegative("storageLimitMB", spTenantInfo.StorageLimitMB);
		ParameterValidater.ValidateDoubleAgainstNegative("resourceUsageLimit", spTenantInfo.ResourceUsageLimit);
		ParameterValidater.ValidateDoubleAgainstNegative("appSeatsQuota", spTenantInfo.AppSeatsQuota);
		ParameterValidater.ValidateDoubleAgainstNegative("appInstanceCountQuota", spTenantInfo.AppInstanceCountQuota);
		ParameterValidater.ValidateDoubleAgainstNegative("webSpaceQuota", spTenantInfo.WebSpaceQuota);
		ParameterValidater.ValidateIntegerAgainstNegative("expectedUserLicenses", spTenantInfo.ExpectedUserLicenses);
		ParameterValidater.ValidateIntegerAgainstNegative("bandwidthLimitMB", spTenantInfo.BandwidthLimitMB);
		ParameterValidater.ValidateNotNull("AllTenantLicenses", spTenantInfo.AllTenantLicenses);
		ParameterValidater.ValidateIntegerAgainstNegative("projectDBLimit", spTenantInfo.ProjectDBLimit);
		ParameterValidater.ValidateIntegerAgainstNegative("projectDBSizeQuota", spTenantInfo.ProjectDBSizeQuota);
		ParameterValidater.ValidateString("licenseStatus", spTenantInfo.LicenseStatus);
		ULS.SendTraceTag(6154190u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Entering SPTenantWorkManager UpdateTenant [CompanyId={0}]", spTenantInfo.CompanyId);
		if (ShouldSetSiteSubscriptionDSN(spTenantInfo))
		{
			if (SPSiteSubscriptionSettingsManager.LocalOrThrow.HasDataInSettingsDatabase(SiteSubscriptionId))
			{
				ULS.SendTraceTag(6154191u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Tenant [CompanyId={0}] already have Data in Settings Database, skip setting up Service DSN for SiteSubscription.", spTenantInfo.CompanyId);
			}
			else
			{
				ULS.SendTraceTag(6154192u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Setup SiteSubscriptionDSN for tenant [Companyid={0}].", spTenantInfo.CompanyId);
				try
				{
					SPServiceDataMap.SetServiceDataDsn(SiteSubscriptionId, ServiceExtensionType.SiteSubscription, Database);
				}
				catch (InvalidOperationException)
				{
					if (!IsNewTenant)
					{
						throw;
					}
					ULS.SendTraceTag(7214465u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Try auto fixup the ServiceDataDSN for tenant [SiteSubscriptionId={0}].", SiteSubscriptionId);
					List<SPContentDatabase> serviceDataDsn = SPServiceDataMap.GetServiceDataDsn(SiteSubscriptionId, ServiceExtensionType.SiteSubscription, ServiceExtensionOption.NoCache);
					if (serviceDataDsn != null)
					{
						foreach (SPContentDatabase item in serviceDataDsn)
						{
							ULS.SendTraceTag(7214466u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Reset the ServiceDataDSN for tenant [SiteSubscriptionId={0}] and DB [Name={1}].", SiteSubscriptionId, item.Name);
							SPServiceDataMap.ResetServiceDataDsn(SiteSubscriptionId, ServiceExtensionType.SiteSubscription, item);
						}
					}
					ULS.SendTraceTag(7214467u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Retry seting up ServiceDataDSN for tenant [SiteSubscriptionId={0}].", SiteSubscriptionId);
					SPServiceDataMap.SetServiceDataDsn(SiteSubscriptionId, ServiceExtensionType.SiteSubscription, Database);
				}
			}
		}
		if (IsNewTenant)
		{
			ULS.SendTraceTag(7215249u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: New tenant detected [Companyid={0}]; public site is defaulting to state 'disabled'.", spTenantInfo.CompanyId);
			PublicSiteDisabled = true;
		}
		AdOU = spTenantInfo.AdOU;
		DisplayName = spTenantInfo.DisplayName;
		DsFqdn = spTenantInfo.DsFqdn;
		PreferredLanguage = spTenantInfo.PreferredLanguage;
		TenantVersion = spTenantInfo.TenantVersion;
		StorageLimitMB = spTenantInfo.StorageLimitMB;
		ResourceUsageLimit = spTenantInfo.ResourceUsageLimit;
		AppSeatsQuota = spTenantInfo.AppSeatsQuota;
		AppInstanceCountQuota = spTenantInfo.AppInstanceCountQuota;
		WebSpaceQuota = spTenantInfo.WebSpaceQuota;
		SyntheticContext = spTenantInfo.SyntheticContext;
		ExpectedUserLicenses = spTenantInfo.ExpectedUserLicenses;
		BandwidthLimitMB = spTenantInfo.BandwidthLimitMB;
		AllTenantLicenses = CreateTenantLicenseDictionary(spTenantInfo);
		Migrating = spTenantInfo.Migrating;
		ProjectDBLimit = spTenantInfo.ProjectDBLimit;
		ProjectDBSizeQuota = spTenantInfo.ProjectDBSizeQuota;
		SpoDedicatedVanityDomainRoot = spTenantInfo.SpoDedicatedVanityDomainRoot;
		PendingDeletion = spTenantInfo.PendingDeletion;
		LicenseTypeCode licenseTypeCode = (LicenseTypeCode)Enum.Parse(typeof(LicenseTypeCode), spTenantInfo.LicenseType);
		if (licenseTypeCode == LicenseTypeCode.Standard && TenantLicenses.Contains("SPO_Professional") && TenantLicenses.Contains("SPO_OneDrive"))
		{
			licenseTypeCode = LicenseTypeCode.Lite;
		}
		LicenseType = licenseTypeCode;
		LicenseStatus = spTenantInfo.LicenseStatus;
		if (LicenseType == LicenseTypeCode.None && LicenseStatus == "Enabled")
		{
			LicenseStatus = "Suspended";
		}
		CreatedTime = spTenantInfo.CreatedTime;
		if (!string.IsNullOrEmpty(spTenantInfo.RoutingTag))
		{
			RoutingTag = spTenantInfo.RoutingTag;
		}
		ReleaseTrack = spTenantInfo.ReleaseTrack;
		if (!string.IsNullOrEmpty(spTenantInfo.TenantTypeTag))
		{
			TenantTypeTag = spTenantInfo.TenantTypeTag;
		}
		VerifiedDomains = CreateVerifiedDomainDictionary(spTenantInfo);
		FeaturePack = spTenantInfo.FeaturePack;
		if (spTenantInfo.AssignedPlans != null)
		{
			AssignedPlans = new List<string>(spTenantInfo.AssignedPlans);
		}
		EdgeEnabled = spTenantInfo.EdgeEnabled;
		HasMultipleInstances = spTenantInfo.HasMultipleInstances;
		InstanceId = spTenantInfo.InstanceId;
	}

	public void Update()
	{
	}

	protected static Dictionary<string, VerifiedDomain> CreateVerifiedDomainDictionary(SPTenantInfo spTenantInfo)
	{
		ParameterValidater.ValidateNotNull("spTenantInfo", spTenantInfo);
		Dictionary<string, VerifiedDomain> dictionary = new Dictionary<string, VerifiedDomain>();
		VerifiedDomainInfo[] verifiedDomains = spTenantInfo.VerifiedDomains;
		for (int i = 0; i < verifiedDomains.Length; i++)
		{
			VerifiedDomainInfo verifiedDomainInfo = verifiedDomains[i];
			dictionary.Add(verifiedDomainInfo.Domain, new VerifiedDomain
			{
				Domain = verifiedDomainInfo.Domain,
				DomainType = verifiedDomainInfo.DomainType,
				IsInitialDomain = verifiedDomainInfo.IsInitialDomain,
				IsPublicVanityDomain = verifiedDomainInfo.IsPublicVanityDomain,
				IsRootVanityDomain = verifiedDomainInfo.IsRootVanityDomain,
				IsFullyRedelegatedDomain = verifiedDomainInfo.IsFullyRedelegatedDomain,
				IsOwnedByTenant = true,
				IsYammerActivated = verifiedDomainInfo.IsYammerActivated
			});
		}
		return dictionary;
	}

	protected static Dictionary<string, TenantLicense> CreateTenantLicenseDictionary(SPTenantInfo spTenantInfo)
	{
		ParameterValidater.ValidateNotNull("spTenantInfo", spTenantInfo);
		Dictionary<string, TenantLicense> dictionary = new Dictionary<string, TenantLicense>();
		TenantLicense[] allTenantLicenses = spTenantInfo.AllTenantLicenses;
		for (int i = 0; i < allTenantLicenses.Length; i++)
		{
			TenantLicense value = allTenantLicenses[i];
			dictionary.Add(value.Name, value);
		}
		return dictionary;
	}

	protected static bool IsTenantLicenseListOldVersion(SPList spList)
	{
		ParameterValidater.ValidateNotNull("spList", spList);
		string[] source = new string[2] { "LicenseType", "LicenseState" };
		return source.Any((string var) => !spList.Fields.ContainsField(var));
	}

	protected bool IsSubdomainAllowed(string subdomainString)
	{
		string[] array = subdomainString.Split('.');
		Regex regex = new Regex("^(?:[A-Za-z0-9][A-Za-z0-9\\-]{0,61}[A-Za-z0-9]|[A-Za-z0-9])$");
		string[] array2 = array;
		foreach (string text in array2)
		{
			Match match = regex.Match(text);
			if (!match.Success)
			{
				ULS.SendTraceTag(6154206u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Invalid subdomain: {0} [Tenant {1}]", text, CompanyId);
				return false;
			}
		}
		if (!SPTenantHelper.ContainsLicense(TenantLicenses, "SPO_Dedicated") || IsSynthetic)
		{
			string companyDomainPrefix = CompanyDomainPrefix;
			string text2 = array[array.Length - 1];
			if (!text2.Equals(companyDomainPrefix, StringComparison.OrdinalIgnoreCase) && !text2.StartsWith(companyDomainPrefix + "-", StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(6154207u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Subdomain {0} does not start with tenant's URL prefix {1} [Tenant {2}]", text2, companyDomainPrefix, CompanyId);
				return false;
			}
		}
		return true;
	}

	protected void AddOrUpdateProperty(string propertyName, string targetValue)
	{
		TenantStore.AddOrUpdateProperty(propertyName, targetValue);
	}

	protected string GetStringProperty(string propertyName)
	{
		return TenantStore.GetProperty(propertyName);
	}

	protected bool GetBoolProperty(string propertyName)
	{
		string property = TenantStore.GetProperty(propertyName);
		if (string.IsNullOrEmpty(property))
		{
			return false;
		}
		return ParameterValidater.ParseBoolean(property);
	}

	protected int GetIntegerProperty(string propertyName)
	{
		string property = TenantStore.GetProperty(propertyName);
		if (string.IsNullOrEmpty(property))
		{
			return 0;
		}
		return ParameterValidater.ParseInt32(property);
	}

	protected long GetLongProperty(string propertyName)
	{
		string property = TenantStore.GetProperty(propertyName);
		if (string.IsNullOrEmpty(property))
		{
			return 0L;
		}
		return ParameterValidater.ParseInt64(property);
	}

	protected double GetDoubleProperty(string propertyName)
	{
		string property = TenantStore.GetProperty(propertyName);
		if (string.IsNullOrEmpty(property))
		{
			return 0.0;
		}
		return ParameterValidater.ParseDouble(property);
	}

	protected Guid GetGuidProperty(string propertyName)
	{
		string property = TenantStore.GetProperty(propertyName);
		if (string.IsNullOrEmpty(property))
		{
			return Guid.Empty;
		}
		return Guid.Parse(property);
	}

	protected void ThrowIfNotEqualForImmutableProperties<T>(string propertyName, T currentValue, T targetValue)
	{
		ParameterValidater.ValidateNotNull("currentValue", currentValue);
		ParameterValidater.ValidateNotNull("targetValue", targetValue);
		if (currentValue.Equals(targetValue))
		{
			return;
		}
		string text = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: Unable to set property on tenant [Id={0}], it already has a value - this is not a mutable property [currentValue={1}],[targetValue={2}].", new object[3]
		{
			CompanyId.ToString(),
			currentValue,
			targetValue
		});
		ULS.SendTraceTag(6154208u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text);
		throw new ApplicationException(text);
	}

	protected void SetTenantAdminCompatibilityRange()
	{
		SPWebApplication defaultContentWebApplicationOrThrow = SPTenantStore.GetDefaultContentWebApplicationOrThrow();
		SPCompatibilityRange adminCompatibilityRange = SPTenantAdmin.GetAdminCompatibilityRange(defaultContentWebApplicationOrThrow, SiteSubscription);
		if (adminCompatibilityRange == null || adminCompatibilityRange.Equals(defaultContentWebApplicationOrThrow.CompatibilityRange))
		{
			ULS.SendTraceTag(6154209u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Setting Tenant {0} CompatibilityRange to [{1}, {2}].", CompanyId, CompatibilityLevel, CompatibilityLevel);
			SPTenantAdmin.SetAdminCompatibilityRange(SiteSubscription, new SPCompatibilityRange(CompatibilityLevel, CompatibilityLevel));
		}
		else
		{
			ULS.SendTraceTag(6154210u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Skipping the CompatibilityRange set up for Tenant {0} because of a value already exist.", CompanyId);
		}
	}

	public void Dispose()
	{
		m_tenantStore.Dispose();
	}

	public bool IsInState(string state)
	{
		ParameterValidater.ValidateString("state", state);
		return SPTenantHelper.MatchesState(State, state);
	}

	protected bool ShouldSetSiteSubscriptionDSN(SPTenantInfo spTenantInfo)
	{
		if (IsNewTenant)
		{
			if (SPTenantStore.UseTenantStoreForTenantMetadata)
			{
				if (SPTenantStore.UseTenantStoreForHeartbeatTenantsOnly)
				{
					if (spTenantInfo.DisplayName != null)
					{
						return spTenantInfo.DisplayName.Contains("SPOProvHeartbeat");
					}
					return false;
				}
				return true;
			}
			return false;
		}
		return false;
	}

	public bool TestLicense(string license)
	{
		ParameterValidater.ValidateString("license", license);
		return SPTenantHelper.ContainsLicense(TenantLicenses, license);
	}

	public bool IsS0LicenseOnly()
	{
		return IsS0LicenseOnly(TenantLicenses);
	}

	public static bool IsS0LicenseOnly(ICollection<string> tenantLicenses)
	{
		if ((tenantLicenses.Contains("SPO_OneDrive") || tenantLicenses.Contains("SPO_OneDrive_Lite") || tenantLicenses.Contains("SPO_OneDrive_Viral")) && !tenantLicenses.Contains("SPO_Professional") && !tenantLicenses.Contains("SPO_Enterprise") && !tenantLicenses.Contains("SPO_Midsize"))
		{
			return !tenantLicenses.Contains("SPO_Standard");
		}
		return false;
	}

	public string GetTenantAdminSid()
	{
		if (string.IsNullOrEmpty(m_tenantAdminSid))
		{
			m_tenantAdminSid = GetTenantAdminSid(DsFqdn, AdOU);
		}
		return m_tenantAdminSid;
	}

	private static SearchResult GetSid(string groupName, string dsFqdn, string AdOU)
	{
		string path = string.Format(CultureInfo.InvariantCulture, "LDAP://{0}/{1}", new object[2] { dsFqdn, AdOU });
		using (new SPMonitoredScope("GetTenantAdminSid", TraceSeverity.Medium))
		{
			using DirectorySearcher directorySearcher = new DirectorySearcher();
			directorySearcher.PageSize = 1000;
			directorySearcher.SearchScope = SearchScope.OneLevel;
			directorySearcher.ReferralChasing = ReferralChasingOption.All;
			directorySearcher.SearchRoot = new DirectoryEntry(path);
			string filter = string.Format(CultureInfo.InvariantCulture, "(&(objectCategory=group)(groupType:1.2.840.113556.1.4.803:=-2147483648)(msOnline-WellKnownObject={0}))", new object[1] { groupName });
			directorySearcher.Filter = filter;
			directorySearcher.PropertiesToLoad.AddRange(new string[2] { "objectSid", "distinguishedName" });
			return directorySearcher.FindOne();
		}
	}

	public static string GetTenantAdminSid(string dsFqdn, string AdOU, string primarySpdVmName = null)
	{
		return GetSecurityGroupSid("tenantadmins", dsFqdn, AdOU, primarySpdVmName);
	}

	internal static string GetSecurityGroupSid(string groupName, string dsFqdn, string AdOU, string primarySpdVmName = null)
	{
		string text = null;
		SearchResult searchResult = null;
		string text2 = dsFqdn;
		for (int i = 0; i < 2; i++)
		{
			if (i > 0)
			{
				if (string.IsNullOrEmpty(primarySpdVmName))
				{
					break;
				}
				text2 = primarySpdVmName;
			}
			searchResult = GetSid(groupName, text2, AdOU);
			if (searchResult != null)
			{
				break;
			}
			ULS.SendTraceTag(6889540u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetSecurityGroupSid: Failed to find group [{0}] under OU [{1}] at address [{2}].", groupName, AdOU, text2);
		}
		if (searchResult == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Failed to find group [{0}] under OU [{1}] at address [{2}].", new object[3] { groupName, AdOU, text2 }));
		}
		string text3 = searchResult.Properties["distinguishedname"][0].ToString();
		byte[] binaryForm = (byte[])searchResult.Properties["objectsid"][0];
		text = new SecurityIdentifier(binaryForm, 0).Value;
		ULS.SendTraceTag(6825621u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetSecurityGroupSid: Found Group [{0}] with distinguishedName=[{0}].", groupName, text3);
		return text;
	}

	protected Guid AddProvisionTenantWorkItem(Guid workItemId)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("workItemId", workItemId);
		return AddWorkItem(workItemId, GetWorkItemSubType(WorkflowType.ProvisionTenant), string.Empty);
	}

	protected Guid AddRestampTenantWorkItem(Guid workItemId)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("workItemId", workItemId);
		return AddWorkItem(workItemId, GetWorkItemSubType(WorkflowType.RestampTenant), string.Empty);
	}

	public Guid AddProvisionOrRestampTenantWorkItem(SPTenantInfo tenantInfo)
	{
		ParameterValidater.ValidateNotNull("tenantInfo", tenantInfo);
		UpdateTenant(tenantInfo);
		Guid empty = Guid.Empty;
		if (!IsNewTenant)
		{
			ULS.SendTraceTag(6154211u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPTenantWorkManager: Restamp tenant workflow triggered");
			return AddRestampTenantWorkItem(tenantInfo.MSOnlineProvisioningStamp);
		}
		return AddProvisionTenantWorkItem(tenantInfo.MSOnlineProvisioningStamp);
	}

	public Guid AddDeleteTenantWorkItem(SPTenantInfo tenantInfo)
	{
		ParameterValidater.ValidateNotNull("tenantInfo", tenantInfo);
		UpdateTenant(tenantInfo);
		State = TenantState.Deleting.ToString();
		return AddWorkItem(tenantInfo.MSOnlineProvisioningStamp, GetWorkItemSubType(WorkflowType.DeleteTenant), string.Empty);
	}

	public static void InitialGMSiteCollectionUpdate(string tenantCompanyId, SPSiteCollectionDTOInfo siteInfo)
	{
		SPSiteProvisioningProviderInstance.ConfigureGridSiteProvisioningProvider();
		SPSiteProvisioningProviderInstance.SiteProvisioningProvider.InitialGMSiteCollectionUpdate(tenantCompanyId, siteInfo);
	}

	public static bool MarkSiteUpdateFailed(string siteUrl)
	{
		SPSiteProvisioningProviderInstance.ConfigureGridSiteProvisioningProvider();
		return SPSiteProvisioningProviderInstance.SiteProvisioningProvider.MarkSiteUpdateFailed(siteUrl);
	}

	public void DeploySiteVerification(SPSiteCollectionDTOInfo siteInfo)
	{
		SPSiteProvisioningProviderInstance.ConfigureGridSiteProvisioningProvider();
		if (!siteInfo.RemoveFirst)
		{
			SPSiteProvisioningProviderInstance.SiteProvisioningProvider.InitialGMSiteCollectionUpdate(CompanyId.ToString(), siteInfo);
			return;
		}
		RemoveSiteWorkflowData removeSiteWorkflowData = new RemoveSiteWorkflowData();
		removeSiteWorkflowData.SiteUrl = siteInfo.Url;
		removeSiteWorkflowData.Restorable = false;
		removeSiteWorkflowData.CreateAfterRemove = true;
		removeSiteWorkflowData.TenantCompanyId = CompanyId;
		removeSiteWorkflowData.CallerInfo = siteInfo.CallerInfo;
		RemoveSiteWorkflowData removeSiteInfo = removeSiteWorkflowData;
		SPSiteProvisioningProviderInstance.SiteProvisioningProvider.GMSiteCollectionUpdateForRemove(CompanyId.ToString(), removeSiteInfo);
	}

	public Guid AddDeploySiteWorkItem(SPSiteCollectionDTOInfo siteInfo)
	{
		ParameterValidater.ValidateNotNull("siteInfo", siteInfo);
		DeploySiteVerification(siteInfo);
		WorkflowState workflowState = new WorkflowState();
		workflowState.WorkItemData = SPTenantWorkflow.SerializeDeploySiteWorkflowState(siteInfo);
		string text = WorkflowState.Serialize(workflowState);
		Guid workItemId = Guid.NewGuid();
		ULS.SendTraceTag(6154240u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Creating '{0}' workItem. [CompanyId={1}, WorkItem={2}, with payload data = [{3}]]", siteInfo.CreateRequest ? "CreateSite" : "UpdateSite", siteInfo.TenantCompanyId, workItemId.ToString(), text);
		return AddWorkItem(workItemId, GetWorkItemSubType(siteInfo.CreateRequest ? WorkflowType.CreateSite : WorkflowType.UpdateSite), text);
	}

	public void RemoveSiteVerification(RemoveSiteWorkflowData removeSiteInfo)
	{
		SPSiteProvisioningProviderInstance.ConfigureGridSiteProvisioningProvider();
		SPSiteProvisioningProviderInstance.SiteProvisioningProvider.GMSiteCollectionUpdateForRemove(CompanyId.ToString(), removeSiteInfo);
	}

	public Guid AddRemoveSiteWorkItem(RemoveSiteWorkflowData removeSiteInfo)
	{
		ParameterValidater.ValidateNotNull("removeSiteInfo", removeSiteInfo);
		RemoveSiteVerification(removeSiteInfo);
		WorkflowState workflowState = new WorkflowState();
		workflowState.WorkItemData = SPTenantWorkflow.SerializeRemoveSiteWorkflowState(removeSiteInfo);
		string text = WorkflowState.Serialize(workflowState);
		Guid workItemId = Guid.NewGuid();
		ULS.SendTraceTag(6154241u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Creating 'RemoveSite' workItem. [CompanyId={0}, WorkItem={1}, with payload data = [{2}]]", CompanyId, workItemId.ToString(), text);
		return AddWorkItem(workItemId, GetWorkItemSubType(WorkflowType.RemoveSite), text);
	}

	public Guid AddUpdateProjectInstanceWorkItem(Uri uri, bool addProject)
	{
		ParameterValidater.CheckUrlSchema(uri);
		SPSiteProvisioningProviderInstance.ConfigureGridSiteProvisioningProvider();
		SPSiteProvisioningProviderInstance.SiteProvisioningProvider.GMSiteCollectionUpdateForUpdateProjectInstance(uri, addProject);
		WorkflowState workflowState = new WorkflowState();
		workflowState.WorkItemData = uri.AbsoluteUri;
		string text = WorkflowState.Serialize(workflowState);
		Guid workItemId = Guid.NewGuid();
		if (addProject)
		{
			ULS.SendTraceTag(6834261u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Creating 'AddPwa' workItem. CompanyId = [{0}], WorkItem = [{1}], with payload data = [{2}]", CompanyId, workItemId.ToString(), text);
			return AddWorkItem(workItemId, GetWorkItemSubType(WorkflowType.AddPwa), text);
		}
		ULS.SendTraceTag(6834262u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Creating 'RemovePwa' workItem. CompanyId = [{0}], WorkItem = [{1}], with payload data = [{2}]", CompanyId, workItemId.ToString(), text);
		return AddWorkItem(workItemId, GetWorkItemSubType(WorkflowType.RemovePwa), text);
	}

	public TenantWorkItemWrapper GetAsyncWorkItem(Guid workItemID)
	{
		SPWorkItemCollection workItems = GetWorkItems();
		if (workItems == null || workItems.Count == 0)
		{
			return null;
		}
		SPWorkItem sPWorkItem = workItems[workItemID];
		if (sPWorkItem == null)
		{
			return null;
		}
		return new TenantWorkItemWrapper(sPWorkItem);
	}

	public TenantWorkItemWrapper SetAsyncWorkItemStatus(Guid workItemID, WorkflowStatus status)
	{
		SPWorkItemCollection workItems = GetWorkItems();
		if (workItems == null || workItems.Count == 0)
		{
			return null;
		}
		SPWorkItem sPWorkItem = workItems[workItemID];
		if (sPWorkItem == null)
		{
			return null;
		}
		WorkflowState workflowState = WorkflowState.Deserialize(sPWorkItem.TextPayload);
		if (workflowState.Status != status)
		{
			if (sPWorkItem.InternalState == SPWorkItemStatus.InProgress)
			{
				throw new InvalidOperationException("Workitem status cannot be changed while the workitem is executing.");
			}
			Guid subType = sPWorkItem.SubType;
			ULS.SendTraceTag(6154242u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[SPTenantWorkManager:SetAsyncWorkItemStatus] Tenant:'{0}' workflow: '{1}' Changing status from '{2}' to '{3}'", CompanyId, subType, workflowState.Status, status);
			workflowState.Status = status;
			sPWorkItem.TextPayload = WorkflowState.Serialize(workflowState);
			workItems.UpdateWorkItem(workItemID, sPWorkItem.DeliveryDate, null, sPWorkItem.TextPayload);
			workItems = GetWorkItems();
			sPWorkItem = null;
			foreach (SPWorkItem item in workItems)
			{
				if (item.Id == workItemID)
				{
					sPWorkItem = item;
					break;
				}
			}
			if (sPWorkItem == null)
			{
				ULS.SendTraceTag(6154243u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "[SPTenantWorkManager:SetAsyncWorkItemStatus] Tenant:'{0}' workflow: '{1}' - failed to find the work item after changing a status from '{2}' to '{3}'", CompanyId, subType, workflowState.Status, status);
				return null;
			}
		}
		return new TenantWorkItemWrapper(sPWorkItem);
	}

	public Guid ScheduleWorkflowExecution(Guid workflowType, string serializedTextPayload)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("workflowType", workflowType);
		string text = string.Empty;
		if (!string.IsNullOrEmpty(serializedTextPayload))
		{
			WorkflowState workflowState = new WorkflowState();
			workflowState.WorkItemData = serializedTextPayload;
			text = WorkflowState.Serialize(workflowState);
		}
		Guid guid = Guid.NewGuid();
		ULS.SendTraceTag(6154244u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: ScheduleWorkflowExecution: [CompanyId={0}, WorkItem type={1} WorkItem={2}, with payload data = [{3}]]", CompanyId, workflowType, guid, text);
		return AddWorkItem(guid, workflowType, text);
	}

	public SPWorkItemCollection GetWorkItems()
	{
		SPWorkItemCollection sPWorkItemCollection = TenantStore.CreateWorkItemCollection(SPTenantWorkflow.WorkItemTypeId);
		uint pdwColCount = 0u;
		uint pdwRowCount = 0u;
		object pvarWorkItems = null;
		sPWorkItemCollection.MustGetAllWorkItems = true;
		TenantStore.GetWorkItems(sPWorkItemCollection, out pdwColCount, out pdwRowCount, out pvarWorkItems);
		return sPWorkItemCollection;
	}

	private static bool IsSameWorkItem(WorkflowState newWiState, WorkflowState existingWiState, Guid wiType)
	{
		if (wiType == GetWorkItemSubType(WorkflowType.CreateSite) || wiType == GetWorkItemSubType(WorkflowType.UpdateSite))
		{
			SPSiteCollectionDTOInfo sPSiteCollectionDTOInfo = SPTenantWorkflow.DeserializDeploySiteWorkflowState(newWiState.WorkItemData);
			SPSiteCollectionDTOInfo sPSiteCollectionDTOInfo2 = SPTenantWorkflow.DeserializDeploySiteWorkflowState(existingWiState.WorkItemData);
			DateTime lastUpdate = (sPSiteCollectionDTOInfo2.CreatedTime = (sPSiteCollectionDTOInfo.LastUpdate = (sPSiteCollectionDTOInfo.CreatedTime = DateTime.Now)));
			sPSiteCollectionDTOInfo2.LastUpdate = lastUpdate;
			string value = SPTenantWorkflow.SerializeDeploySiteWorkflowState(sPSiteCollectionDTOInfo);
			string text = SPTenantWorkflow.SerializeDeploySiteWorkflowState(sPSiteCollectionDTOInfo2);
			return text.Equals(value, StringComparison.OrdinalIgnoreCase);
		}
		if (string.IsNullOrEmpty(newWiState.WorkItemData) && string.IsNullOrEmpty(existingWiState.WorkItemData))
		{
			return true;
		}
		if (!string.IsNullOrEmpty(newWiState.WorkItemData) && !string.IsNullOrEmpty(existingWiState.WorkItemData))
		{
			return existingWiState.WorkItemData.Equals(newWiState.WorkItemData, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	private Guid AddWorkItem(Guid workItemId, Guid subTypeId, string workItemData)
	{
		ParameterValidater.ValidateGuidAgainstEmpty("workItemId", workItemId);
		ParameterValidater.ValidateGuidAgainstEmpty("subTypeId", subTypeId);
		ParameterValidater.ValidateNotNull("workItemData", workItemData);
		WorkflowState workflowState = WorkflowState.Deserialize(workItemData);
		SPWorkItemCollection workItems = GetWorkItems();
		string siteUrl = string.Empty;
		SPWorkItem sPWorkItem = null;
		List<Guid> list = new List<Guid>();
		foreach (SPWorkItem item in workItems)
		{
			WorkflowState existingWiState = WorkflowState.Deserialize(item.TextPayload);
			if (item.Id == workItemId)
			{
				ULS.SendTraceTag(6154245u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Get an existing workitem with the same id {0}.", workItemId);
				sPWorkItem = item;
			}
			else if (item.SubType == subTypeId)
			{
				if (subTypeId == GetWorkItemSubType(WorkflowType.RemoveSite) && SPTenantWorkflow.IsSameSiteAsyncWorkflows(subTypeId, workItemData, item.SubType, item.TextPayload, out siteUrl))
				{
					string text = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: There is already a RemoveSite work item [Id = {0}] in the queue for the same Site with Url [{1}]. No need to create another RemoveSite work items for the same Url for tenant [{2}].", new object[3] { item.Id, siteUrl, CompanyId });
					ULS.SendTraceTag(6154246u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text);
					throw new InvalidOperationException(text);
				}
				if (item.InternalState != SPWorkItemStatus.InProgress)
				{
					if (IsSameWorkItem(workflowState, existingWiState, subTypeId))
					{
						ULS.SendTraceTag(6874208u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPTenantWorkManager: There is a work item [Id = {0}] for tenant [{1}] in the queue of the same type [{2}] as incoming workitem [Id = {3}] which is equivalent to it. Removing old work item.", item.Id, CompanyId, GetTenantWorkflowType(subTypeId).ToString(), workItemId);
						list.Add(item.Id);
					}
				}
				else if (item.InternalState == SPWorkItemStatus.InProgress)
				{
					if (subTypeId == GetWorkItemSubType(WorkflowType.ProvisionTenant))
					{
						ULS.SendTraceTag(6874209u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: There is another Tenant CREATE/provision request [Id = {0}] IN PROGRESS for the same tenant [{1}]. Renaming incoming request to [Restamping]!!!", item.Id, CompanyId);
						subTypeId = WorkflowTypeIds.RestampTenantWorkflowTypeId_Guid;
					}
					else if (subTypeId == GetWorkItemSubType(WorkflowType.CreateSite) && SPTenantWorkflow.IsSameSiteAsyncWorkflows(subTypeId, workItemData, item.SubType, item.TextPayload, out siteUrl))
					{
						string text2 = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: There is another CREATE request [Id = {0}] IN PROGRESS for the same site collection [{1}]. Could NOT create new workitem for tenant [{2}].", new object[3] { item.Id, siteUrl, CompanyId });
						ULS.SendTraceTag(6874210u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text2);
						throw new InvalidOperationException(text2);
					}
				}
			}
			if ((subTypeId == GetWorkItemSubType(WorkflowType.ProvisionTenant) || subTypeId == GetWorkItemSubType(WorkflowType.RestampTenant)) && item.SubType == GetWorkItemSubType(WorkflowType.DeleteTenant))
			{
				string text3 = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: There is a DeleteTenant work item [Id = {0}] in the queue, cannot create [{1}] work item for tenant [{2}] because of conflict.", new object[3]
				{
					item.Id,
					GetTenantWorkflowType(subTypeId).ToString(),
					CompanyId
				});
				ULS.SendTraceTag(6154247u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text3);
				throw new InvalidOperationException(text3);
			}
			if (subTypeId == GetWorkItemSubType(WorkflowType.DeleteTenant) && (item.SubType == GetWorkItemSubType(WorkflowType.ProvisionTenant) || item.SubType == GetWorkItemSubType(WorkflowType.RestampTenant)))
			{
				if (item.InternalState == SPWorkItemStatus.InProgress)
				{
					string message = string.Format(CultureInfo.InvariantCulture, "An existing [{0}] WorkItem [Id={1}] for tenant [{2}] existing and running. Need to wait.", new object[3]
					{
						GetTenantWorkflowType(item.SubType).ToString(),
						item.Id,
						CompanyId
					});
					throw new InvalidOperationException(message);
				}
				ULS.SendTraceTag(6154249u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Adding DeleteTenant, purging [{0}] work item id {1} for tenant {2}", GetTenantWorkflowType(item.SubType).ToString(), item.Id, CompanyId);
				list.Add(item.Id);
			}
			if ((subTypeId == GetWorkItemSubType(WorkflowType.UpdateSite) || subTypeId == GetWorkItemSubType(WorkflowType.CreateSite)) && item.SubType == GetWorkItemSubType(WorkflowType.RemoveSite) && SPTenantWorkflow.IsSameSiteAsyncWorkflows(subTypeId, workItemData, item.SubType, item.TextPayload, out siteUrl))
			{
				string text4 = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: There is a RemoveSite work item [Id = {0}] in the queue for the Site with Url [{1}]. Cannot create [{2}] work items for the same Url for tenant [{3}] because of conflict.", item.Id, siteUrl, GetTenantWorkflowType(subTypeId).ToString(), CompanyId);
				ULS.SendTraceTag(6154251u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text4);
				throw new InvalidOperationException(text4);
			}
			if (subTypeId == GetWorkItemSubType(WorkflowType.RemoveSite) && (item.SubType == GetWorkItemSubType(WorkflowType.UpdateSite) || item.SubType == GetWorkItemSubType(WorkflowType.CreateSite)) && SPTenantWorkflow.IsSameSiteAsyncWorkflows(subTypeId, workItemData, item.SubType, item.TextPayload, out siteUrl))
			{
				if (item.InternalState == SPWorkItemStatus.InProgress)
				{
					string message2 = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: An existing [{0}] WorkItem [Id={1}] for tenant [{2}], SiteUrl [{3}] existing and running. Need to wait.", GetTenantWorkflowType(item.SubType).ToString(), item.Id, CompanyId, siteUrl);
					throw new InvalidOperationException(message2);
				}
				ULS.SendTraceTag(6154252u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Adding RemoveSite workflow, purging [{0}] work item id {1} for tenant {2}, site - [{3}]", GetTenantWorkflowType(item.SubType).ToString(), item.Id, CompanyId, siteUrl);
				list.Add(item.Id);
			}
			if (subTypeId == GetWorkItemSubType(WorkflowType.CreateSite) && item.SubType == GetWorkItemSubType(WorkflowType.UpdateSite) && SPTenantWorkflow.IsSameSiteAsyncWorkflows(subTypeId, workItemData, item.SubType, item.TextPayload, out siteUrl))
			{
				string text5 = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkManager: There is a UpdateSite work item [Id = {0}] in the queue for the Site with Url [{1}]. Cannot create [{2}] work items for the same Url for tenant [{3}] because of conflict.", item.Id, siteUrl, GetTenantWorkflowType(subTypeId).ToString(), CompanyId);
				ULS.SendTraceTag(6874211u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text5);
				throw new InvalidOperationException(text5);
			}
		}
		foreach (Guid item2 in list)
		{
			try
			{
				ULS.SendTraceTag(6154253u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Deleting work item {0} in the queue.", item2);
				workItems.DeleteWorkItem(item2);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6154254u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPTenantWorkManager: Failed to delete work item {0} because of exception {1}, ignore and continue.", item2, ex.Message);
			}
		}
		if (sPWorkItem != null)
		{
			ULS.SendTraceTag(6154255u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPTenantWorkManager: Get an existing workitem with the same id {0}.", workItemId);
			return sPWorkItem.Id;
		}
		if (list == null || list.Count == 0)
		{
			ULS.SendTraceTag(6154256u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Adding new Onboarding Workitem With [WorkItemId={0}, WorkItemType={1}, WorkItemSubType={2}].", workItemId, SPTenantWorkflow.WorkItemTypeId, subTypeId);
		}
		else
		{
			ULS.SendTraceTag(6154257u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPTenantWorkManager: Replace existing work item with [WorkItemId={0}, WorkItemType={1}, WorkItemSubType={2}].", workItemId, SPTenantWorkflow.WorkItemTypeId, subTypeId);
		}
		workflowState.AcceptingMachineName = Environment.MachineName;
		workItemData = WorkflowState.Serialize(workflowState);
		return TenantStore.AddWorkItem(workItemId, DateTime.UtcNow, SPTenantWorkflow.WorkItemTypeId, subTypeId, null, workItemData, Guid.Empty, useExponentialRetryBackOff: false);
	}

	public static Guid GetWorkItemSubType(WorkflowType type)
	{
		return type switch
		{
			WorkflowType.ProvisionTenant => WorkflowTypeIds.ProvisionTenantWorkflowTypeId_Guid, 
			WorkflowType.DeleteTenant => WorkflowTypeIds.DeleteTenantWorkflowTypeId_Guid, 
			WorkflowType.UpdateSite => WorkflowTypeIds.UpdateSiteWorkflowTypeId_Guid, 
			WorkflowType.RemoveSite => WorkflowTypeIds.RemoveSiteWorkflowTypeId_Guid, 
			WorkflowType.RestampTenant => WorkflowTypeIds.RestampTenantWorkflowTypeId_Guid, 
			WorkflowType.CreateSite => WorkflowTypeIds.CreateSiteWorkflowTypeId_Guid, 
			WorkflowType.ProvisionPointPublishing => WorkflowTypeIds.ProvisionPointPublishingWorkflowTypeId_Guid, 
			WorkflowType.AddPwa => WorkflowTypeIds.AddPwaWorkflowTypeId_Guid, 
			WorkflowType.RemovePwa => WorkflowTypeIds.RemovePwaWorkflowTypeId_Guid, 
			_ => Guid.Empty, 
		};
	}

	public static WorkflowType GetTenantWorkflowType(Guid workflowTypeId)
	{
		if (workflowTypeId == WorkflowTypeIds.ProvisionTenantWorkflowTypeId_Guid)
		{
			return WorkflowType.ProvisionTenant;
		}
		if (workflowTypeId == WorkflowTypeIds.DeleteTenantWorkflowTypeId_Guid)
		{
			return WorkflowType.DeleteTenant;
		}
		if (workflowTypeId == WorkflowTypeIds.UpdateSiteWorkflowTypeId_Guid)
		{
			return WorkflowType.UpdateSite;
		}
		if (workflowTypeId == WorkflowTypeIds.RemoveSiteWorkflowTypeId_Guid)
		{
			return WorkflowType.RemoveSite;
		}
		if (workflowTypeId == WorkflowTypeIds.RestampTenantWorkflowTypeId_Guid)
		{
			return WorkflowType.RestampTenant;
		}
		if (workflowTypeId == WorkflowTypeIds.CreateSiteWorkflowTypeId_Guid)
		{
			return WorkflowType.CreateSite;
		}
		if (workflowTypeId == WorkflowTypeIds.ProvisionPointPublishingWorkflowTypeId_Guid)
		{
			return WorkflowType.ProvisionPointPublishing;
		}
		if (workflowTypeId == WorkflowTypeIds.AddPwaWorkflowTypeId_Guid)
		{
			return WorkflowType.AddPwa;
		}
		if (workflowTypeId == WorkflowTypeIds.RemovePwaWorkflowTypeId_Guid)
		{
			return WorkflowType.RemovePwa;
		}
		return WorkflowType.None;
	}
}
