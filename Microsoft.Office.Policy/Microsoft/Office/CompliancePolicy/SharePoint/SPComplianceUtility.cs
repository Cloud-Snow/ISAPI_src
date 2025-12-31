using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters;
using System.Runtime.Serialization.Formatters.Binary;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Microsoft.Office.CompliancePolicy.Classification;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.Dar;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.CompliancePolicy.PolicySync;
using Microsoft.Office.CompliancePolicy.SharePoint.Dar;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public static class SPComplianceUtility
{
	internal const string DocDeletionFeatureName = "IPSiteLevelPolicy";

	internal const char SerializationDelimiter = ';';

	private const string PolicyCenterUrlProperty = "PolicyCenterUrl";

	private const string MySiteTemplateName = "SPSPERS";

	private const string AuthenticationRealmKey = "MS.SP.AuthRealm";

	private const string MsoTenantId = "MsoTenantId";

	private const string UnifiedPolicySyncSvcUrlProperty = "UnifiedPolicySyncSvcUrl";

	private const string ProdGenericUnifiedPolicySyncSvcUrl = "https://dataservice.protection.outlook.com/PolicySync/PolicySync.svc";

	internal const string IsHybridUnifiedPolicyEnabled = "IsHybridUnifiedPolicyEnabled";

	private static Dictionary<string, string> mapping;

	internal static Dictionary<string, MapKqlPredicateValueDelegate> CommonQueryParameterToSharePointQueryParameterValueMapping = new Dictionary<string, MapKqlPredicateValueDelegate>
	{
		{ "Item.AccessScope", SPDelegateForAccessScope },
		{ "Item.ClassificationDiscovered", SPDelegateForClassificationDiscovered }
	};

	internal static IDictionary<Workload, string> LogicalWorkloadSearchValueMapping = new Dictionary<Workload, string>
	{
		{
			Workload.SharePoint,
			"SharePoint"
		},
		{
			Workload.OneDriveForBusiness,
			"OneDrive"
		}
	};

	internal static Dictionary<string, string> CommonQueryParameterToSharePointQueryParameterMapping
	{
		get
		{
			if (mapping == null)
			{
				mapping = new Dictionary<string, string>();
				mapping["Item.DisplayName"] = "Title";
				mapping["Item.WhenCreated"] = "Created";
				mapping["Item.WhenModified"] = "LastModifiedTime";
				mapping["Item.LastModifier"] = "ModifiedBy";
				mapping["Item.Creator"] = "Author";
				mapping["Item.ExpiryTime"] = "ExpirationTime";
				mapping["Item.CreationAgeInDays"] = "Created";
				mapping["Item.CreationAgeInMonths"] = "Created";
				mapping["Item.CreationAgeInYears"] = "Created";
				mapping["Item.ModificationAgeInDays"] = "LastModifiedTime";
				mapping["Item.ModificationAgeInMonths"] = "LastModifiedTime";
				mapping["Item.ModificationAgeInYears"] = "LastModifiedTime";
				mapping["Item.ClassificationDiscovered"] = "SensitiveType";
				mapping["Item.Extension"] = "FileExtension";
				mapping["Item.AccessScope"] = "ViewableByExternalUsers";
				mapping["Item.SharedBy"] = "LastSharedByUser";
				mapping["PolicyTags"] = "PolicyTags";
				mapping["Item.SharedBy"] = "LastSharedByUser";
			}
			return mapping;
		}
	}

	public static string GetSiteGroup(int webTemplateId)
	{
		switch (webTemplateId)
		{
		case 21:
		case 22:
		case 54:
			return LogicalWorkloadSearchValueMapping[Workload.OneDriveForBusiness];
		case 3:
		case 16:
		case 3300:
		case 3400:
		case 3500:
		case 14483:
			return null;
		default:
			return LogicalWorkloadSearchValueMapping[Workload.SharePoint];
		}
	}

	public static bool IsSiteLevelPolicyFlightEnabled(SPSite site)
	{
		return IsFlightEnabledForTenant(site, ExpFeatureId.IPSiteLevelPolicy);
	}

	public static bool IsSiteLevelDarTaskHouseKeepingFlightEnabled(SPSite site)
	{
		return IsFlightEnabledForTenant(site, ExpFeatureId.IPDarTaskHouseKeeping);
	}

	public static bool IsDlpPolicyFlightEnabled(SPSite site)
	{
		return IsFlightEnabledForTenant(site, ExpFeatureId.IPSiteLevelPolicy);
	}

	public static bool IsSiteLevelPolicyEnableDeleteFlightEnabled(SPSite site)
	{
		return IsFlightEnabledForTenant(site, ExpFeatureId.IPSiteLevelPolicyEnableDelete);
	}

	public static bool IsHiPriPolicyProcessingFlightEnaled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPHiPriPolicyProcessing, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6608201u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Check for IPHiPriPolicyProcessing flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(6608202u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Determine if IPHiPriPolicyProcessing flight is enabled : {0}", flag);
		return flag;
	}

	public static bool IsFlightEnabledForTenant(SPSite site, ExpFeatureId featureId)
	{
		if (site == null)
		{
			throw new SPPermanentPolicyException("site cannot be null");
		}
		return IsFlightEnabledForTenant(GetTenantId(site), site.WebApplication.Farm.Id, featureId);
	}

	public static bool IsFlightEnabledForTenant(Guid? tenantId, Guid farmId, ExpFeatureId featureId)
	{
		bool flag = false;
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		try
		{
			if (tenantId.HasValue)
			{
				dictionary.Add("tenant", tenantId.ToString());
			}
			dictionary.Add("farm", farmId.ToString());
			foreach (string key in dictionary.Keys)
			{
				ULS.SendTraceTag(4764113u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Added IP flight constraint : {0}. Value : {1}", key, dictionary[key]);
			}
			VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot(VariantConfiguration.GetGlobalContext(), dictionary.ToArray());
			if (newSnapshot != null)
			{
				IExpFeatureToggle expFeature = newSnapshot.GetExpFeature<IExpFeatureToggle>(featureId, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4206810u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Check for {0} flight failed. Exception: {1}", featureId, ex);
		}
		ULS.SendTraceTag(4206811u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Determine if {0} flight is enabled : {1}", featureId, flag);
		return flag;
	}

	public static Guid? GetTenantId(SPSite site)
	{
		if (site == null)
		{
			throw new SPPermanentPolicyException("site cannot be null");
		}
		Guid? result = null;
		if (site.SiteSubscription != null && site.SiteSubscription.Id != null)
		{
			result = site.SiteSubscription.Id.Id;
		}
		return result;
	}

	public static string GetTenantIdAsString(SPSite site)
	{
		return GetTenantId(site).GetValueOrDefault().ToString();
	}

	public static bool IsDarProcessingFlightEnabled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPDarProcessing, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4781126u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Check for IPDarProcessing flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(4781127u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Determine if IPDarProcessing flight is enabled : {0}", flag);
		return flag;
	}

	public static bool IsPolicyProcessingFlightEnabled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPPolicyProcessing, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6608203u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Check for IPPolicyProcessing flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(6608204u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Determine if IPPolicyProcessing flight is enabled : {0}", flag);
		return flag;
	}

	public static void CheckSiteLevelPolicyFeatureEnabled(SPSite site)
	{
		if (!IsSiteLevelPolicyFeatureEnabled(site))
		{
			throw new SPPermanentPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_FeatureNotActivated));
		}
	}

	public static Dictionary<Guid, string> GetPolicyEnabledTenants(SPContentDatabase contentDatabase)
	{
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		if (contentDatabase != null)
		{
			foreach (SPSiteSubscription siteSubscription in contentDatabase.SiteSubscriptions)
			{
				string policyCenterUrlForSiteSubscription = GetPolicyCenterUrlForSiteSubscription(siteSubscription, contentDatabase.WebApplication);
				if (!string.IsNullOrEmpty(policyCenterUrlForSiteSubscription))
				{
					dictionary.Add(siteSubscription.Id, policyCenterUrlForSiteSubscription);
				}
			}
			string policyCenterUrlForSiteSubscription2 = GetPolicyCenterUrlForSiteSubscription(null, contentDatabase.WebApplication);
			if (!string.IsNullOrEmpty(policyCenterUrlForSiteSubscription2))
			{
				dictionary.Add(Guid.Empty, policyCenterUrlForSiteSubscription2);
			}
		}
		return dictionary;
	}

	public static string GetTemplate(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.RootWeb.WebTemplate == "SPSPERS")
		{
			return "MYSITE";
		}
		return site.RootWeb.WebTemplate + "#" + site.RootWeb.Configuration;
	}

	public static string GetTemplatePrefix(string template)
	{
		if (string.IsNullOrEmpty(template))
		{
			return template;
		}
		return template.Split('#')[0];
	}

	public static string XmlEncode(string input)
	{
		if (string.IsNullOrEmpty(input))
		{
			return input;
		}
		return input.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
			.Replace("\"", "&quot;")
			.Replace("'", "&apos;");
	}

	public static Guid GetGuidFromListItem(object value)
	{
		Guid? nullableGuidFromListItem = GetNullableGuidFromListItem(value);
		if (nullableGuidFromListItem.HasValue)
		{
			return nullableGuidFromListItem.Value;
		}
		throw new SPPerObjectPolicyException("value canot be null");
	}

	public static Guid? GetNullableGuidFromListItem(object value)
	{
		if (Guid.TryParse(value as string, out var result))
		{
			return result;
		}
		return null;
	}

	public static T GetEnumValueFromListItem<T>(object value)
	{
		return (T)Enum.Parse(typeof(T), value as string);
	}

	public static TimeSpan GetTimeSpanValueFromListItem(object value)
	{
		if (TimeSpan.TryParse(value as string, CultureInfo.InvariantCulture, out var result))
		{
			return result;
		}
		return default(TimeSpan);
	}

	public static object GetDateTimeValueForListItem(DateTime dateTime)
	{
		if (dateTime == default(DateTime))
		{
			return null;
		}
		return dateTime;
	}

	public static DateTime? Convert(DateTime val)
	{
		if (val == DateTime.MinValue)
		{
			return null;
		}
		return val;
	}

	public static DateTime Convert(DateTime? val)
	{
		if (!val.HasValue)
		{
			return DateTime.MinValue;
		}
		return val.Value;
	}

	public static Guid? Convert(Guid val)
	{
		if (val == Guid.Empty)
		{
			return null;
		}
		return val;
	}

	public static Guid Convert(Guid? val)
	{
		if (!val.HasValue)
		{
			return Guid.Empty;
		}
		return val.Value;
	}

	public static T GetValueFromListItem<T>(object value)
	{
		return GetValueFromListItem(value, default(T));
	}

	public static T GetValueFromListItem<T>(object value, T defaultValue)
	{
		if (value != null)
		{
			return (T)value;
		}
		return defaultValue;
	}

	public static string SerializeGuidList(IEnumerable<Guid> guidList)
	{
		if (guidList == null || guidList.Count() == 0)
		{
			return string.Empty;
		}
		return string.Join(';'.ToString(), guidList);
	}

	public static Guid[] DeSerializeGuidList(string guidList)
	{
		List<Guid> list = new List<Guid>();
		if (!string.IsNullOrEmpty(guidList))
		{
			string[] array = guidList.Split(';');
			string[] array2 = array;
			foreach (string input in array2)
			{
				if (Guid.TryParse(input, out var result))
				{
					list.Add(result);
					continue;
				}
				throw new SPPerObjectPolicyException("guidList cannot be null");
			}
		}
		return list.ToArray();
	}

	public static string RemoveItemFromSerializedList(string list, string item)
	{
		return Regex.Replace(list, string.Format(CultureInfo.InvariantCulture, "{0}{1}|{0}", new object[2] { item, ';' }), "");
	}

	public static string SerializePropertyBag(Dictionary<string, string> propertyBag)
	{
		if (propertyBag == null || propertyBag.Count == 0)
		{
			return string.Empty;
		}
		DataContractSerializer dataContractSerializer = new DataContractSerializer(propertyBag.GetType());
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		dataContractSerializer.WriteObject(xmlTextWriter, propertyBag);
		xmlTextWriter.Flush();
		return stringWriter.ToString();
	}

	public static Dictionary<string, string> DeSerializePropertyBag(string propertyBagContents)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		if (string.IsNullOrEmpty(propertyBagContents))
		{
			return dictionary;
		}
		DataContractSerializer dataContractSerializer = new DataContractSerializer(dictionary.GetType());
		using StringReader input = new StringReader(propertyBagContents);
		XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		return dataContractSerializer.ReadObject(xmlTextReader) as Dictionary<string, string>;
	}

	public static string SerializeSPContainerId(SPContainerId containerId)
	{
		if (containerId == null)
		{
			throw new SPPerObjectPolicyException("containerId cannot be null");
		}
		return string.Join(';'.ToString(), 1, containerId.ContainerType, (containerId.SiteUrl != null) ? containerId.SiteUrl.ToString() : string.Empty, (containerId.Title != null) ? containerId.Title.ToString() : string.Empty, (containerId.SiteId != Guid.Empty) ? containerId.SiteId.ToString() : string.Empty, (containerId.WebId != Guid.Empty) ? containerId.WebId.ToString() : string.Empty, (containerId.ListId != Guid.Empty) ? containerId.ListId.ToString() : string.Empty);
	}

	public static SPContainerId DeSerializeSPContainerId(string value)
	{
		if (DeSerializeSPContainerId(value, throwOnError: true, out var containerId))
		{
			return containerId;
		}
		return null;
	}

	public static bool DeSerializeSPContainerId(string value, bool throwOnError, out SPContainerId containerId)
	{
		containerId = null;
		if (string.IsNullOrEmpty(value))
		{
			if (throwOnError)
			{
				throw new SPPerObjectPolicyException("value cannot be null");
			}
			return false;
		}
		string[] array = value.Split(';');
		if (array.Length < 1)
		{
			if (throwOnError)
			{
				throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_SPContainerIdInvalidFormat));
			}
			return false;
		}
		int result = 0;
		if (!int.TryParse(array[0], out result))
		{
			if (throwOnError)
			{
				throw new SPPerObjectPolicyException(string.Format(CultureInfo.InvariantCulture, "Error parsing Version from {0}", new object[1] { array[0] }));
			}
			return false;
		}
		if (result < 1)
		{
			if (throwOnError)
			{
				throw new SPPerObjectPolicyException(string.Format(CultureInfo.InvariantCulture, "Version {0} is no longer Supported", new object[1] { result }));
			}
			return false;
		}
		int num = result;
		if (num == 1)
		{
			if (array.Length != 7)
			{
				if (throwOnError)
				{
					throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_SPContainerIdInvalidFormat));
				}
				return false;
			}
			try
			{
				containerId = new SPContainerId();
				containerId.Version = result;
				containerId.ContainerType = (SPContainerType)Enum.Parse(typeof(SPContainerType), array[1]);
				containerId.SiteUrl = new Uri(array[2]);
				containerId.Title = array[3];
				containerId.SiteId = DeSerializeGuid(array[4]);
				containerId.WebId = DeSerializeGuid(array[5]);
				containerId.ListId = DeSerializeGuid(array[6]);
				return true;
			}
			catch (Exception innerException)
			{
				if (throwOnError)
				{
					throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_SPContainerIdInvalidFormat), innerException);
				}
				return false;
			}
		}
		if (throwOnError)
		{
			throw new SPPerObjectPolicyException(string.Format(CultureInfo.InvariantCulture, "Version {0} is not Supported", new object[1] { result }));
		}
		return false;
	}

	public static string SerializeDarTaskAggregate(DarTaskAggregate aggregate)
	{
		if (aggregate == null)
		{
			throw new SPPermanentPolicyException("aggregate cannot be null");
		}
		return string.Join(';'.ToString(), aggregate.Id, aggregate.TaskType, aggregate.Enabled, aggregate.ScopeId, aggregate.ResourceUsageData, aggregate.RetentionPeriod, aggregate.RecurrenceInterval, aggregate.RecurrenceType, aggregate.RecurrenceFrequency, aggregate.ExpirationInDays);
	}

	public static DarTaskAggregate DeserializeDarTaskAggregate(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			throw new SPPermanentPolicyException("value cannot be null");
		}
		string[] array = value.Split(';');
		try
		{
			DarTaskAggregate darTaskAggregate = new DarTaskAggregate();
			if (5 <= array.Length && array.Length <= 10)
			{
				darTaskAggregate.Id = array[0];
				darTaskAggregate.TaskType = array[1];
				darTaskAggregate.Enabled = bool.Parse(array[2]);
				darTaskAggregate.ScopeId = array[3];
				if (int.TryParse(array[4], out var result))
				{
					darTaskAggregate.MaxRunningTasks = result;
				}
				else
				{
					darTaskAggregate.ResourceUsageData = array[4];
				}
				darTaskAggregate.RecurrenceType = RecurrenceType.None;
				darTaskAggregate.ExpirationInDays = 3;
				if (array.Length == 6)
				{
					darTaskAggregate.RetentionPeriod = int.Parse(array[5], CultureInfo.InvariantCulture);
				}
				else if (array.Length == 8)
				{
					darTaskAggregate.RecurrenceInterval = int.Parse(array[5], CultureInfo.InvariantCulture);
					darTaskAggregate.RecurrenceType = (RecurrenceType)Enum.Parse(typeof(RecurrenceType), array[6]);
					darTaskAggregate.RecurrenceFrequency = (RecurrenceFrequency)Enum.Parse(typeof(RecurrenceFrequency), array[7]);
				}
				else if (array.Length == 9)
				{
					darTaskAggregate.RetentionPeriod = int.Parse(array[5], CultureInfo.InvariantCulture);
					darTaskAggregate.RecurrenceInterval = int.Parse(array[6], CultureInfo.InvariantCulture);
					darTaskAggregate.RecurrenceType = (RecurrenceType)Enum.Parse(typeof(RecurrenceType), array[7]);
					darTaskAggregate.RecurrenceFrequency = (RecurrenceFrequency)Enum.Parse(typeof(RecurrenceFrequency), array[8]);
				}
				else if (array.Length == 10)
				{
					darTaskAggregate.RetentionPeriod = int.Parse(array[5], CultureInfo.InvariantCulture);
					darTaskAggregate.RecurrenceInterval = int.Parse(array[6], CultureInfo.InvariantCulture);
					darTaskAggregate.RecurrenceType = (RecurrenceType)Enum.Parse(typeof(RecurrenceType), array[7]);
					darTaskAggregate.RecurrenceFrequency = (RecurrenceFrequency)Enum.Parse(typeof(RecurrenceFrequency), array[8]);
					darTaskAggregate.ExpirationInDays = int.Parse(array[9], CultureInfo.InvariantCulture);
				}
			}
			return darTaskAggregate;
		}
		catch (Exception innerException)
		{
			throw new SPPermanentPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.Dar_DarTaskAggregateInvalidFormat), innerException);
		}
	}

	public static List<string> GetValidAggregateKeys()
	{
		List<string> list = new List<string>();
		list.Add(SPTenantPropertyManager.GetKey(TenantPropertyGroup.DarTaskAggregate, "Common.BindingApplication"));
		list.Add(SPTenantPropertyManager.GetKey(TenantPropertyGroup.DarTaskAggregate, "Common.DLPApplication"));
		list.Add(SPTenantPropertyManager.GetKey(TenantPropertyGroup.DarTaskAggregate, "Common.Iteration"));
		list.Add(SPTenantPropertyManager.GetKey(TenantPropertyGroup.DarTaskAggregate, "Common.NoOp"));
		list.Add(SPTenantPropertyManager.GetKey(TenantPropertyGroup.DarTaskAggregate, "Common.Retention"));
		list.Add(SPTenantPropertyManager.GetKey(TenantPropertyGroup.DarTaskAggregate, "Common.TaskGenerator"));
		return list;
	}

	public static bool IsSPContainerId(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return false;
		}
		if (DeSerializeSPContainerId(value, throwOnError: false, out var containerId) && containerId != null)
		{
			return true;
		}
		return false;
	}

	public static string SerializePolicyRule(PolicyRule rule)
	{
		if (rule == null)
		{
			return string.Empty;
		}
		RuleSerializer ruleSerializer = new RuleSerializer();
		return ruleSerializer.SaveRuleToString(rule);
	}

	public static PolicyRule DeSerializePolicyRule(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		RuleParser ruleParser = new RuleParser(new SPPolicyParserFactory());
		return ruleParser.GetRule(value);
	}

	public static string GetPolicyCenterUrl(SPWeb web)
	{
		if (web == null)
		{
			throw new SPPermanentPolicyException("web cannot be null");
		}
		return GetConfiguredProperty(web.Site, "PolicyCenterUrl");
	}

	public static string GetPolicyCenterUrl(Guid siteSubscriptionId, SPWebApplication webApplication)
	{
		SPSiteSubscription siteSubscription = null;
		if (siteSubscriptionId != Guid.Empty)
		{
			siteSubscription = SPSiteSubscription.Create(siteSubscriptionId);
		}
		return GetPolicyCenterUrlForSiteSubscription(siteSubscription, webApplication);
	}

	public static string GetPolicyCenterUrlForSiteSubscription(SPSiteSubscription siteSubscription, SPWebApplication webApplication)
	{
		return GetConfiguredProperty(siteSubscription, webApplication, "PolicyCenterUrl");
	}

	public static string GetPolicyCenterUrl(string tenantId, SPWebApplication webApplication)
	{
		Guid result = Guid.Empty;
		if (!Guid.TryParse(tenantId, out result))
		{
			result = Guid.Empty;
		}
		SPSiteSubscription siteSubscription = null;
		if (result != Guid.Empty)
		{
			siteSubscription = SPSiteSubscription.Create(result);
		}
		return GetConfiguredProperty(siteSubscription, webApplication, "PolicyCenterUrl");
	}

	public static void SetPolicyCenterUrl(SPSite site, Uri url)
	{
		if (site == null)
		{
			throw new SPPermanentPolicyException("site cannot be null");
		}
		SetConfiguredProperty(site, "PolicyCenterUrl", (url != null) ? url.ToString() : null);
	}

	public static bool IsSiteLevelPolicyFeatureEnabled(SPSite site)
	{
		return IsFeatureEnabled(site, IPFeatureIds.SiteLevelPolicy);
	}

	public static bool IsSiteLevelPolicyAdminFeatureEnabled(SPSite site)
	{
		return IsFeatureEnabled(site, IPFeatureIds.SiteLevelPolicyAdmin);
	}

	public static void ToggleSiteLevelPolicyAdminFeature(SPSite site)
	{
		if (site == null)
		{
			throw new SPPermanentPolicyException("site cannot be null");
		}
		if (site.Features[IPFeatureIds.SiteLevelPolicyAdmin] == null)
		{
			site.Features.Add(IPFeatureIds.SiteLevelPolicyAdmin);
		}
		else
		{
			site.Features.Remove(IPFeatureIds.SiteLevelPolicyAdmin);
		}
	}

	public static void ActivateCompliancePropertiesFeature(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site cannot be null");
		}
		if (site.Features[IPFeatureIds.UnifiedCompliancePolicy] == null)
		{
			ULS.SendTraceTag(6431123u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Activating CompliancePropertiesFeature on Site:{0} id:{1}", site.Url, site.ID);
			site.Features.Add(IPFeatureIds.UnifiedCompliancePolicy);
		}
	}

	public static bool EnsureComplianceFields(SPList list)
	{
		if (MarkedAsHavingCompliancePolicyFields(list))
		{
			return false;
		}
		ULS.SendTraceTag(6431124u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Adding compliance policy fields on list:{0} id:{1}", list.Title, list.ID);
		ActivateCompliancePropertiesFeature(list.ParentWeb.Site);
		SPFieldCollection fields = list.Fields;
		if (!fields.Contains(IPFieldIds.UnifiedCompliancePolicyProperties))
		{
			fields.Add(list.ParentWeb.AvailableFields[IPFieldIds.UnifiedCompliancePolicyProperties]);
		}
		if (!fields.Contains(IPFieldIds.UnifiedCompliancePolicyUIAction))
		{
			fields.Add(list.ParentWeb.AvailableFields[IPFieldIds.UnifiedCompliancePolicyUIAction]);
		}
		return MarkAsHavingCompliancePolicyFields(list);
	}

	public static bool EnsureComplianceEventReceivers(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		Type typeFromHandle = typeof(SPCompliancePropertiesUpdateSuppressionReceiver);
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if (string.Equals(item.Name, typeFromHandle.Name, StringComparison.Ordinal))
			{
				return false;
			}
		}
		ULS.SendTraceTag(7619857u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Adding SPCompliancePropertiesUpdateSuppressionReceiver event handler on list:{0} id:{1}", list.Title, list.ID);
		CommonUtility.AddEventHandler(eventReceivers, typeFromHandle.Name, typeFromHandle, SPEventReceiverType.ItemAdding, 1000);
		CommonUtility.AddEventHandler(eventReceivers, typeFromHandle.Name, typeFromHandle, SPEventReceiverType.ItemUpdating, 1000);
		return true;
	}

	public static void DeactivateCompliancePropertiesFeature(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site cannot be null");
		}
		if (site.Features[IPFeatureIds.SiteLevelPolicyAdmin] != null)
		{
			site.Features.Remove(IPFeatureIds.SiteLevelPolicyAdmin);
		}
	}

	public static bool IsFeatureEnabled(SPSite site, Guid featureId)
	{
		if (site == null)
		{
			throw new SPPermanentPolicyException("site cannot be null");
		}
		if (site.Features == null)
		{
			throw new SPPermanentPolicyException("site.Features cannot be null");
		}
		return site.Features[featureId] != null;
	}

	public static SPPolicyStoreProxy GetContextPolicyProxy()
	{
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			throw new InvalidOperationException("No current web context found");
		}
		string policyCenterUrl = GetPolicyCenterUrl(SPContext.Current.Web);
		if (policyCenterUrl != null)
		{
			return new SPPolicyStoreProxy(SPContext.Current.Web, policyCenterUrl);
		}
		return null;
	}

	public static string ObjectToString(object valueToConvert)
	{
		string result = string.Empty;
		if (valueToConvert != null)
		{
			byte[] inArray = ObjectToBytes(valueToConvert);
			result = System.Convert.ToBase64String(inArray);
		}
		return result;
	}

	public static object StringToObject(string str)
	{
		object result = null;
		if (!string.IsNullOrEmpty(str))
		{
			byte[] valueToConvert = System.Convert.FromBase64String(str);
			result = BytesToObject(valueToConvert);
		}
		return result;
	}

	public static byte[] ObjectToBytes(object valueToConvert)
	{
		byte[] result = null;
		if (valueToConvert != null)
		{
			using MemoryStream memoryStream = new MemoryStream();
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			binaryFormatter.Serialize(memoryStream, valueToConvert);
			result = memoryStream.ToArray();
		}
		return result;
	}

	public static object BytesToObject(byte[] valueToConvert)
	{
		object result = null;
		if (valueToConvert != null)
		{
			using MemoryStream serializationStream = new MemoryStream(valueToConvert);
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			binaryFormatter.AssemblyFormat = FormatterAssemblyStyle.Simple;
			result = binaryFormatter.Deserialize(serializationStream);
		}
		return result;
	}

	public static bool IsUnifiedPolicySyncFlightEnabled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPUnifiedPolicySync, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4788953u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: Check for IPUnifiedPolicySync flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(4788954u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedPolicySyncInfo: Determine if IPUnifiedPolicySync flight is enabled : {0}", flag);
		return flag;
	}

	public static bool IsUnifiedDlpSendMailFlightEnabled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPUnifiedDlpPolicySendMail, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6690817u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedDlpError: Check for IPUnifiedDlpPolicySendMail flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(6690818u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedDlpInfo: Determine if IPUnifiedDlpPolicySendMail flight is enabled : {0}", flag);
		return flag;
	}

	public static SPSyncAgentConfiguration GetPolicySyncConfiguration(SPSite site, string jobName, bool calledByCsom = false)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SyncTimerJobBase syncTimerJobBase = null;
		string text = "";
		bool flag = false;
		Exception innerException = null;
		try
		{
			switch (jobName)
			{
			case "UnifiedPolicySyncJob":
				syncTimerJobBase = site.WebApplication.JobDefinitions.GetValue<UnifiedPolicySyncTimerJob>("UnifiedPolicySyncJob");
				text = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_UnifiedPolicySyncTimerJobNotProvisioned);
				break;
			case "UnifiedPolicySyncStatusUpdateJob":
				syncTimerJobBase = site.WebApplication.JobDefinitions.GetValue<UnifiedPolicySyncStatusUpdateTimerJob>("UnifiedPolicySyncStatusUpdateJob");
				text = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_UnifiedPolicySyncStatusUpdateTimerJobNotProvisioned);
				break;
			default:
				throw new NotSupportedException("Job" + jobName + "is not supported");
			}
		}
		catch (SqlException ex)
		{
			flag = ex.Number == 258;
			text = ex.Message;
			innerException = ex;
		}
		if (null == syncTimerJobBase)
		{
			ULS.SendTraceTag(4798273u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: " + text);
			if (calledByCsom)
			{
				throw new SPException(text);
			}
			throw flag ? ((SPPolicyException)new SPTransientPolicyException(text, innerException)) : ((SPPolicyException)new SPPermanentPolicyException(text, innerException));
		}
		return syncTimerJobBase.Configuration;
	}

	public static Guid? GetMsoTenantId(SPSite policyCenterSite)
	{
		if (policyCenterSite == null)
		{
			throw new ArgumentNullException("policyCenterSite");
		}
		Guid result = Guid.Empty;
		string text = null;
		if (policyCenterSite.SiteSubscription != null)
		{
			text = GetMsoTenantIdFromSiteSubscription(policyCenterSite);
			Guid.TryParse(text, out result);
		}
		if (result == Guid.Empty)
		{
			text = SPFarm.LocalOrThrow.AuthenticationRealm;
			Guid.TryParse(text, out result);
			if (result == SPFarm.LocalOrThrow.Id)
			{
				result = Guid.Empty;
			}
		}
		if (!(result == Guid.Empty))
		{
			return result;
		}
		return null;
	}

	public static string GetMsoTenantIdFromSiteSubscription(SPSite site)
	{
		string value = null;
		SPServiceContext context = SPServiceContext.GetContext(site);
		SPSiteSubscriptionSettings.GetSettings(context)?.TryGetAdminProperty("MS.SP.AuthRealm", out value);
		return value;
	}

	public static string GetUnifiedPolicySyncSvcUrl(string policyCenterUrl)
	{
		if (policyCenterUrl == null)
		{
			throw new ArgumentNullException("policyCenterSite");
		}
		string text = null;
		using (TenantInfoProvider tenantInfoProvider = new TenantInfoProvider(policyCenterUrl, Workload.SharePointOnPremises))
		{
			TenantInfo tenantInfo = tenantInfoProvider.Load();
			if (tenantInfo != null)
			{
				text = tenantInfo.SyncSvcUrl;
			}
		}
		if (string.IsNullOrWhiteSpace(text))
		{
			text = SPFarm.LocalOrThrow.Properties["UnifiedPolicySyncSvcUrl"] as string;
			if (string.IsNullOrWhiteSpace(text))
			{
				text = "https://dataservice.protection.outlook.com/PolicySync/PolicySync.svc";
			}
		}
		return text;
	}

	public static List<string> GetDarTaskTypes(DarTaskCategory taskCategory)
	{
		List<string> list = new List<string>();
		switch (taskCategory)
		{
		case DarTaskCategory.Urgent:
			list.Add("Common.BindingApplication");
			list.Add("Common.TaskGenerator");
			break;
		case DarTaskCategory.High:
			list.Add("Common.DLPApplication");
			break;
		case DarTaskCategory.Medium:
			list.Add("Common.Retention");
			break;
		}
		return list;
	}

	public static bool IsEnableClientFilteringForDARFlightEnabled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPDlpFromMemberOfClientFilteringTesting, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8738198u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicyError: Check for IPDlpFromMemberOfClientFilteringTesting flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(8738199u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedPolicyInfo: Determine if IPDlpFromMemberOfClientFilteringTesting flight is enabled : {0}", flag);
		return flag;
	}

	public static bool IsIPDlpExceptionLocationFlightEnabled()
	{
		bool flag = false;
		try
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPDlpExceptionLocation, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8761677u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicyError: Check for IPDlpExceptionLocation flight failed. Exception: {0}", ex);
		}
		ULS.SendTraceTag(8761678u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnifiedPolicyInfo: Determine if IPDlpExceptionLocation flight is enabled : {0}", flag);
		return flag;
	}

	internal static bool ResolveContainerId(SPContainerId containerId, bool throwOnError, bool validateOnly, out SPContainerId newContainerId, out SPComplianceItemContainer itemContainer)
	{
		SPSite site = null;
		SPWeb sPWeb = null;
		SPList sPList = null;
		newContainerId = null;
		SPSiteComplianceItemContainer parentSite = null;
		SPWebComplianceItemContainer parent = null;
		SPListComplianceItemContainer sPListComplianceItemContainer = null;
		itemContainer = null;
		try
		{
			try
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					site = new SPSite(containerId.SiteUrl.ToString());
				});
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4806430u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "ValidateAndGetContainer: Error finding Site with URL: {0}. Exception: {1}", containerId.SiteUrl, ex.ToString());
			}
			if (site == null)
			{
				try
				{
					if (containerId.SiteId != Guid.Empty)
					{
						SPSecurity.RunWithElevatedPrivileges(delegate
						{
							site = new SPSite(containerId.SiteId);
						});
					}
				}
				catch (Exception ex2)
				{
					if (throwOnError)
					{
						throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_InvalidSiteId, containerId.SiteId, ex2));
					}
				}
			}
			if (site == null)
			{
				itemContainer = null;
				return false;
			}
			if (!validateOnly)
			{
				parentSite = (SPSiteComplianceItemContainer)(itemContainer = new SPSiteComplianceItemContainer(site));
			}
			if (containerId.ContainerType == SPContainerType.Site)
			{
				newContainerId = SPContainerId.CreateFromSite(site);
				return true;
			}
			try
			{
				if (containerId.WebId != Guid.Empty)
				{
					sPWeb = site.OpenWeb(containerId.WebId);
				}
			}
			catch (Exception ex3)
			{
				if (throwOnError)
				{
					throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_InvalidWebId, containerId.WebId, ex3));
				}
			}
			if (sPWeb == null)
			{
				itemContainer = null;
				return false;
			}
			if (!validateOnly)
			{
				parent = (SPWebComplianceItemContainer)(itemContainer = new SPWebComplianceItemContainer(parentSite, sPWeb));
			}
			if (containerId.ContainerType == SPContainerType.Web)
			{
				newContainerId = SPContainerId.CreateFromWeb(sPWeb);
				return true;
			}
			try
			{
				if (containerId.ListId != Guid.Empty)
				{
					sPList = sPWeb.Lists[containerId.ListId];
				}
			}
			catch (Exception ex4)
			{
				if (throwOnError)
				{
					throw new SPPerObjectPolicyException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_InvalidListId, containerId.ListId, ex4));
				}
			}
			if (sPList == null)
			{
				itemContainer = null;
				return false;
			}
			if (!validateOnly)
			{
				sPListComplianceItemContainer = new SPListComplianceItemContainer(parent, sPList);
				itemContainer = sPListComplianceItemContainer;
			}
			if (containerId.ContainerType == SPContainerType.List)
			{
				newContainerId = SPContainerId.CreateFromList(sPList);
				return true;
			}
			itemContainer = null;
			return false;
		}
		finally
		{
			if (validateOnly)
			{
				sPWeb?.Dispose();
				if (site != null)
				{
					site.Dispose();
				}
			}
		}
	}

	internal static SPListItem GetListItem(SPList list, Guid fieldId, string value)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n <Eq>\r\n  <FieldRef ID='{0}'/>\r\n  <Value Type='Text'>{1}</Value>\r\n </Eq>\r\n</Where>", new object[2]
		{
			fieldId.ToString(),
			value
		});
		sPQuery.RowLimit = 1u;
		SPListItemCollection items = list.GetItems(sPQuery);
		if (items != null && items.Count == 1)
		{
			return items[0];
		}
		return null;
	}

	internal static void UnExecuteDlpRule(PolicyRule rule, SPComplianceItemContainer container, SPSite policyCenterSite)
	{
		AndCondition andCondition = new AndCondition();
		long num = RuleHashUtility.ComputeHashFromRuleDefinition(rule, RuleHashType.Rule);
		andCondition.SubConditions.Add(new TextQueryPredicate("PolicyTags:\"" + num + "\""));
		using ComplianceItemPagedReader complianceItemPagedReader = new SPSearchComplianceItemPagedReader(container);
		complianceItemPagedReader.CustomizedCondition = andCondition;
		PolicyEvaluationContext policyEvaluationContext = PolicyEvaluationContext.Create(complianceItemPagedReader);
		policyEvaluationContext.ApplicationMode = PolicyApplicationMode.UnExecuteRule;
		policyEvaluationContext.ClassificationStore = new ClassificationRuleStoreImpl();
		Guid? msoTenantId = GetMsoTenantId(policyCenterSite);
		policyEvaluationContext.TenantId = (msoTenantId.HasValue ? msoTenantId.Value.ToString() : Guid.Empty.ToString());
		policyEvaluationContext.ExecutionLog = new SPExecutionLog();
		policyEvaluationContext.PolicyParserFactory = new RuleParser(new SPPolicyParserFactory()).PolicyParserFactory;
		SPPolicyEvaluationReporter sPPolicyEvaluationReporter = new SPPolicyEvaluationReporter();
		sPPolicyEvaluationReporter.EvaluationContext = policyEvaluationContext;
		IPolicyEvaluationReporter auditor = sPPolicyEvaluationReporter;
		policyEvaluationContext.Auditor = auditor;
		policyEvaluationContext.PolicyEvaluationMonitor = container.PolicyApplicationMonitor;
		policyEvaluationContext.PolicyLastModifiedUtc = container.PolicyApplicationContext.PolicyLastModifiedUtc;
		policyEvaluationContext.HostStateProvider = container.PolicyApplicationContext.HostStateProvider;
		PolicyEngine.Instance.Execute(policyEvaluationContext, new PolicyRule[1] { rule });
	}

	internal static HashSet<string> ExtractSearchPropertiesFromCondition(Condition condition, ISet<string> metadataNames)
	{
		HashSet<string> hashSet = new HashSet<string>();
		if (PolicyUtils.LookUpCondition(condition, typeof(ContentMetadataContainsPredicate)) is ContentMetadataContainsPredicate contentMetadataContainsPredicate)
		{
			metadataNames.UnionWith(contentMetadataContainsPredicate.MetadataPropertyNames);
			hashSet.UnionWith(contentMetadataContainsPredicate.MetadataPropertyNames);
		}
		if (PolicyUtils.LookUpCondition(condition, typeof(ContentContainsSensitiveInformationPredicate)) is ContentContainsSensitiveInformationPredicate)
		{
			hashSet.Add("ClassificationType");
			hashSet.Add("SensitiveMatchCount");
			hashSet.Add("SensitiveMatchConfidence");
		}
		return hashSet;
	}

	public static PolicyScenario ToUpeScenario(this SPPolicyScenario scenario)
	{
		return scenario switch
		{
			SPPolicyScenario.Retention => PolicyScenario.Retention, 
			SPPolicyScenario.Hold => PolicyScenario.Hold, 
			SPPolicyScenario.Dlp => PolicyScenario.Dlp, 
			SPPolicyScenario.DeviceSettings => PolicyScenario.DeviceSettings, 
			SPPolicyScenario.AuditSettings => PolicyScenario.AuditSettings, 
			SPPolicyScenario.DeviceConditionalAccess => PolicyScenario.DeviceConditionalAccess, 
			SPPolicyScenario.DeviceTenantConditionalAccess => PolicyScenario.DeviceTenantConditionalAccess, 
			_ => throw new NotSupportedException(string.Concat(scenario, " is not supported!")), 
		};
	}

	private static string SPDelegateForAccessScope(Value value, object parameter)
	{
		AccessScope accessScope = (AccessScope)value.ParsedValue;
		return accessScope switch
		{
			AccessScope.InternalUsersOnly => "false", 
			AccessScope.IncludeExternalUsers => "true", 
			_ => throw new NotSupportedException(accessScope.ToString() + " is not supported by SharePoint!"), 
		};
	}

	private static string SPDelegateForClassificationDiscovered(Value value, object parameter)
	{
		DataClassificationConfig dataClassificationConfig = (DataClassificationConfig)value.ParsedValue;
		RuleDefinitionDetails ruleDefinitionDetails = (RuleDefinitionDetails)parameter;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(dataClassificationConfig.Id.ToString());
		stringBuilder.Append("|");
		stringBuilder.Append(dataClassificationConfig.MinCount);
		stringBuilder.Append("..");
		if (dataClassificationConfig.MaxCount != DataClassificationConfig.IgnoreMaxCount)
		{
			stringBuilder.Append(dataClassificationConfig.MaxCount);
		}
		stringBuilder.Append("|");
		stringBuilder.Append((dataClassificationConfig.MinConfidence == DataClassificationConfig.UseRecommendedMinConfidence) ? ruleDefinitionDetails.RecommendedConfidence : dataClassificationConfig.MinConfidence);
		stringBuilder.Append("..");
		stringBuilder.Append(dataClassificationConfig.MaxConfidence);
		return stringBuilder.ToString();
	}

	internal static SPListItemComplianceItem GetSPListItemComplianceItem(PolicyEvaluationContext context)
	{
		if (!(context.SourceItem is SPListItemComplianceItem result))
		{
			ArgumentNullException ex = new ArgumentNullException("Unexpected Item type, must be SPListItemComplianceItem");
			context.TraceAndLogError(ex, "policyItem is null");
			throw ex;
		}
		return result;
	}

	internal static SPWeb GetSpWeb(PolicyEvaluationContext context, out SPListItem spItem)
	{
		if (!(context.SourceItem is SPListItemComplianceItem sPListItemComplianceItem))
		{
			ArgumentNullException ex = new ArgumentNullException("Unexpected Item type, must be SPListItemComplianceItem");
			context.TraceAndLogError(ex, "policyItem is null");
			throw ex;
		}
		if (sPListItemComplianceItem.ListItem == null)
		{
			ArgumentNullException ex2 = new ArgumentNullException("SPListItemComplianceItem - ListItem is null");
			context.TraceAndLogError(ex2, "ListItem is null");
			throw ex2;
		}
		spItem = sPListItemComplianceItem.ListItem;
		SPWeb web = spItem.Web;
		if (web == null)
		{
			ArgumentNullException ex3 = new ArgumentNullException("SPListItemComplianceItem - ListItem.Web is null");
			context.TraceAndLogError(ex3, "ListItem.Web is null");
			throw ex3;
		}
		return web;
	}

	internal static SPRuleOverrideOptions ConvertToSpOverrideOptions(RuleOverrideOptions options)
	{
		if (options == RuleOverrideOptions.None)
		{
			return SPRuleOverrideOptions.None;
		}
		if ((options & RuleOverrideOptions.AllowOverrideWithJustification) == RuleOverrideOptions.AllowOverrideWithJustification)
		{
			return SPRuleOverrideOptions.AllowWithJustification;
		}
		return SPRuleOverrideOptions.Allow;
	}

	internal static Workload GetPolicyAndRuleWorkload()
	{
		if (!SPGlobal.IsSPO)
		{
			return Workload.SharePointOnPremises;
		}
		return Workload.SharePoint | Workload.OneDriveForBusiness;
	}

	internal static void CascadeMarkDelete(this PolicyConfigProvider dalProvider, PolicyDefinitionConfig policy)
	{
		IEnumerable<PolicyRuleConfig> enumerable = dalProvider.FindByPolicyDefinitionConfigId<PolicyRuleConfig>(policy.Identity);
		if (enumerable != null)
		{
			foreach (PolicyRuleConfig item in enumerable)
			{
				dalProvider.MarkDelete(item);
			}
		}
		IEnumerable<PolicyBindingSetConfig> enumerable2 = dalProvider.FindByPolicyDefinitionConfigId<PolicyBindingSetConfig>(policy.Identity);
		if (enumerable2 != null)
		{
			foreach (PolicyBindingSetConfig item2 in enumerable2)
			{
				if (item2.AppliedScopes == null)
				{
					continue;
				}
				foreach (PolicyBindingConfig appliedScope in item2.AppliedScopes)
				{
					dalProvider.MarkDelete(appliedScope);
				}
			}
		}
		dalProvider.MarkDelete(policy);
	}

	internal static void MarkDelete(this PolicyConfigProvider dalProvider, PolicyConfigBase obj)
	{
		obj.SetMode(Mode.Deleted);
		dalProvider.Save(obj);
	}

	private static Guid DeSerializeGuid(string value)
	{
		if (!string.IsNullOrEmpty(value))
		{
			if (Guid.TryParse(value, out var result))
			{
				return result;
			}
			throw new SPPermanentPolicyException("value cannot be null");
		}
		return Guid.Empty;
	}

	private static string GetConfiguredProperty(SPSite site, string propertyKey)
	{
		return GetConfiguredProperty(site.SiteSubscription, site.WebApplication, propertyKey);
	}

	private static string GetConfiguredProperty(SPSiteSubscription siteSubscription, SPWebApplication webApplication, string propertyKey)
	{
		string value;
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
			if (settings != null)
			{
				settings.TryGetProperty(propertyKey, out value);
				if (!string.IsNullOrEmpty(value))
				{
					ULS.SendTraceTag(4018566u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Returning Site Subscription Property Key: {0} Value: {1}", propertyKey, value);
					return value;
				}
				ULS.SendTraceTag(4530524u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Null Site Subscription Setting property");
			}
			else
			{
				ULS.SendTraceTag(4530525u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Null Site Subscription Settings");
			}
			if (webApplication == null)
			{
				ULS.SendTraceTag(4018567u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Null Web Application");
				return null;
			}
		}
		else
		{
			ULS.SendTraceTag(4018568u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Null Site Subscription");
		}
		value = webApplication.Properties[propertyKey] as string;
		if (!string.IsNullOrEmpty(value))
		{
			ULS.SendTraceTag(4018569u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Returning Web Application Property Key: {0} Value: {1}", propertyKey, value);
			return value;
		}
		ULS.SendTraceTag(4018570u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: No Property Configured for {0}; returning null", propertyKey);
		return null;
	}

	private static void SetConfiguredProperty(SPSite site, string propertyKey, string propertyValue)
	{
		if (site != null && site.WebApplication != null)
		{
			if (IsSPO(site.WebApplication))
			{
				SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
				if (local == null)
				{
					throw new SPPermanentPolicyException("SPSiteSubscriptionSettingsManager.Local is null");
				}
				SPSiteSubscriptionPropertyCollection properties = local.GetProperties(site.SiteSubscription);
				properties.SetValue(propertyKey, propertyValue);
				properties.Update();
			}
			else
			{
				site.WebApplication.Properties[propertyKey] = propertyValue;
				site.WebApplication.Update();
			}
			return;
		}
		throw new SPPermanentPolicyException("Cannot reach WebApplication");
	}

	private static bool IsSPO(SPWebApplication webApplication)
	{
		bool isSpoMarker = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			isSpoMarker = webApplication.Farm.FeatureDefinitions[DlcFeatureIds.SPOMarker] != null;
		});
		return isSpoMarker;
	}

	private static bool MarkedAsHavingCompliancePolicyFields(SPList list)
	{
		object obj = list.RootFolder.Properties["ip_listHasCompliancePolicyFields"];
		if (obj != null)
		{
			return string.Equals(bool.TrueString, (string)obj, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	private static bool MarkAsHavingCompliancePolicyFields(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		ULS.SendTraceTag(6431125u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Marking compliance policy fields on list {0}", list.Title);
		if (!MarkedAsHavingCompliancePolicyFields(list))
		{
			list.RootFolder.Properties["ip_listHasCompliancePolicyFields"] = bool.TrueString;
			list.RootFolder.Update();
			ULS.SendTraceTag(6431126u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully marked compliance policy fields on list {0}, web {1}, site {2}.", list.Title, list.ParentWebUrl, list.ParentWeb.Site.Url);
			return true;
		}
		return false;
	}
}
