using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Portal;

internal static class SPCollaborationTypesHelper
{
	private delegate bool IsValidEnum<EnumType>(EnumType enumValue);

	private class PrefixSharingMap<EnumType> : Dictionary<string, EnumType> where EnumType : struct
	{
		private const char separator = '#';

		private SPSiteSubscription siteSubscription;

		private string propertyName;

		private IsValidEnum<EnumType> enumValidator;

		private PrefixSharingMap(SPSiteSubscription siteSubscription, string propertyName, IsValidEnum<EnumType> enumValidator = null)
		{
			this.siteSubscription = siteSubscription;
			this.propertyName = propertyName;
			this.enumValidator = enumValidator;
		}

		private static PrefixSharingMap<EnumType> Deserialize(string serializedMap, SPSiteSubscription siteSubscription, string propertyName, IsValidEnum<EnumType> enumValidator = null)
		{
			PrefixSharingMap<EnumType> prefixSharingMap = null;
			if (serializedMap != null)
			{
				string[] array = serializedMap.Split(new char[1] { '#' }, StringSplitOptions.None);
				if (array.Length % 2 == 1)
				{
					prefixSharingMap = new PrefixSharingMap<EnumType>(siteSubscription, propertyName, enumValidator);
					int num = checked(array.Length - 1) / 2;
					checked
					{
						for (int i = 0; i < num; i++)
						{
							string key = array[i * 2];
							string value = array[i * 2 + 1];
							EnumType result = default(EnumType);
							if (!Enum.TryParse<EnumType>(value, out result))
							{
								prefixSharingMap = null;
								break;
							}
							if (enumValidator != null && !enumValidator(result))
							{
								prefixSharingMap = null;
								break;
							}
							prefixSharingMap[key] = result;
						}
					}
				}
			}
			return prefixSharingMap;
		}

		private string SerializeToString()
		{
			StringBuilder stringBuilder = new StringBuilder();
			using (Enumerator enumerator = GetEnumerator())
			{
				while (enumerator.MoveNext())
				{
					KeyValuePair<string, EnumType> current = enumerator.Current;
					if (enumValidator != null && !enumValidator(current.Value))
					{
						string output = string.Concat("Unexpected sharing setting for this type of site: \"", current.Value, "\"");
						ULS.SendTraceTag(4990049u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
					}
					stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "{0}{1}{2}{3}", current.Key, '#', current.Value.ToString(), '#');
				}
			}
			return stringBuilder.ToString();
		}

		internal static PrefixSharingMap<EnumType> Deserialize(SPSiteSubscription siteSubscription, string propertyName, IsValidEnum<EnumType> enumValidator = null)
		{
			PrefixSharingMap<EnumType> result = null;
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (subscriptionSettings.TryGetProperty(propertyName, out string value))
				{
					string text = value;
					PrefixSharingMap<EnumType> prefixSharingMap = Deserialize(text, siteSubscription, propertyName, enumValidator);
					if (prefixSharingMap == null)
					{
						string output = "Incorrect prefix sharing map: \"" + text + "\"";
						ULS.SendTraceTag(4990050u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
						result = new PrefixSharingMap<EnumType>(siteSubscription, propertyName, enumValidator);
					}
					else
					{
						result = prefixSharingMap;
					}
				}
				else
				{
					result = new PrefixSharingMap<EnumType>(siteSubscription, propertyName, enumValidator);
				}
			});
			return result;
		}

		internal void Serialize()
		{
			string serializedMap = SerializeToString();
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue(propertyName, serializedMap);
				propertyCollection.Update();
			});
		}

		private string GetPrefixForSite(SPSite site)
		{
			string result = string.Empty;
			if (base.Count > 0)
			{
				result = SPCollaborationTypesHelper.GetPrefixForSite(site);
			}
			return result;
		}

		internal EnumType GetEnumForSite(SPSite site, EnumType defaultValue, out bool defaultUsed)
		{
			string prefixForSite = GetPrefixForSite(site);
			return GetEnumForPrefix(prefixForSite, defaultValue, out defaultUsed);
		}

		internal void SetEnumForSite(SPSite site, EnumType enumValue)
		{
			string prefixForSite = GetPrefixForSite(site);
			SetEnumForPrefix(prefixForSite, enumValue);
		}

		internal EnumType GetEnumForPrefix(string prefix, EnumType defaultValue, out bool defaultUsed)
		{
			EnumType result = defaultValue;
			if (ContainsKey(prefix))
			{
				defaultUsed = false;
				result = base[prefix];
			}
			else
			{
				defaultUsed = true;
			}
			return result;
		}

		internal void SetEnumForPrefix(string prefix, EnumType enumValue)
		{
			base[prefix] = enumValue;
			Serialize();
		}
	}

	public enum PropertyName
	{
		AllUserClaim = 1,
		EveryoneClaim,
		EveryoneExceptExternalClaim,
		UsePersistentCookiesForExplorerView
	}

	private delegate void GetPropertyCallback(SPSiteSubscriptionSettings settings);

	private delegate void SetPropertyCallback(SPSiteSubscriptionPropertyCollection propertyCollection);

	internal const string CollaborationTypeKey = "CollaborationTypeKey";

	internal const string SharingEverEnabledKey = "SharingEverEnabled";

	internal const string SitePrefixSharingMapKey = "SitePrefixSharingMap";

	internal const string SitePrefixNoACPMapKey = "SitePrefixNoACPMap";

	internal const string SSSCNoACPPropertyName = "SSSCNoACP";

	internal const string GuestSharingEnabledPropertyName = "GuestSharingEnabled";

	internal const string GuestSharingUIEnabledPropertyName = "SPO-GuestSharingUIEnabled";

	internal const string ShowExternalSharingWarningPropertyName = "ShowExternalSharingWarning";

	internal const string ShowExternalSharingTipsPropertyName = "ShowExternalSharingTips";

	internal const string ExternalSharingHelpLinkPropertyName = "ExternalSharingHelpLink";

	internal const string AllUserClaimVisibilityPropertyName = "AllUserClaimEnabled";

	internal const string EveryoneClaimVisibilityPropertyName = "EveryoneClaimEnabled";

	internal const string OfficeClientADALDisabledPropertyName = "OfficeClientADALDisabled";

	internal const string SearchResolveExactEmailOrUPNPropertyName = "DutyOfCarePeoplePicker";

	internal const string EveryoneExceptExternalClaimVisibilityPropertyName = "EveryoneExceptExternalClaimEnabled";

	internal const string RequireAcceptingAccountMatchInvitedAccountPropertyName = "RequireAcceptingAccountMatchInvitedAccount";

	internal const string ProvisionSharedWithEveryoneFolderPropertyName = "ProvisionSharedWithEveryoneFolder";

	internal const string SignInAccelerationDomainPropertyName = "TenantWhrValue";

	internal const string UsePersistentCookiesForExplorerViewPropertyName = "TenantEnableWebDavCookieIssuance";

	internal static readonly Dictionary<PropertyName, string> PropertyNameToSubscriptionSettingDictionary = new Dictionary<PropertyName, string>
	{
		{
			PropertyName.AllUserClaim,
			"AllUserClaimEnabled"
		},
		{
			PropertyName.EveryoneClaim,
			"EveryoneClaimEnabled"
		},
		{
			PropertyName.EveryoneExceptExternalClaim,
			"EveryoneExceptExternalClaimEnabled"
		},
		{
			PropertyName.UsePersistentCookiesForExplorerView,
			"TenantEnableWebDavCookieIssuance"
		}
	};

	private static bool IsLimitedCollaborationTypeValidator(SPCollaborationTypes collaborationType)
	{
		bool result = false;
		if (collaborationType == SPCollaborationTypes.ExtranetWithShareByLink || collaborationType == SPCollaborationTypes.Extranet || collaborationType == SPCollaborationTypes.Intranet)
		{
			result = true;
		}
		return result;
	}

	private static SPCollaborationTypes GetMaxCollaborationTypeForSite(SPSiteSubscription siteSubscription, SPSite site)
	{
		SPCollaborationTypes result = SPCollaborationTypes.ExtranetWithShareByLink;
		PrefixSharingMap<SPCollaborationTypes> prefixSharingMap = PrefixSharingMap<SPCollaborationTypes>.Deserialize(siteSubscription, "SitePrefixSharingMap", IsLimitedCollaborationTypeValidator);
		if (prefixSharingMap != null)
		{
			result = prefixSharingMap.GetEnumForSite(site, SPCollaborationTypes.ExtranetWithShareByLink, out var _);
		}
		return result;
	}

	private static bool IsShareByEmailEnabledOnSiteSubscription(SPSiteSubscription siteSubscription, SPSite site)
	{
		bool flag = GuestSharingEnabledOnFarm();
		if (flag && siteSubscription != null)
		{
			SPCollaborationTypes tenantLevelCollaborationType = GetTenantLevelCollaborationType(siteSubscription);
			SPCollaborationTypes maxCollaborationTypeForSite = GetMaxCollaborationTypeForSite(siteSubscription, site);
			flag = (maxCollaborationTypeForSite == SPCollaborationTypes.Extranet || maxCollaborationTypeForSite == SPCollaborationTypes.ExtranetWithShareByLink) && (tenantLevelCollaborationType == SPCollaborationTypes.Extranet || tenantLevelCollaborationType == SPCollaborationTypes.ExtranetWithShareByLink);
		}
		return flag;
	}

	public static bool IsShareByLinkEnabledOnSiteSubscription(SPSiteSubscription siteSubscription, SPSite site)
	{
		bool flag = GuestSharingEnabledOnFarm();
		if (flag && siteSubscription != null)
		{
			SPCollaborationTypes tenantLevelCollaborationType = GetTenantLevelCollaborationType(siteSubscription);
			SPCollaborationTypes maxCollaborationTypeForSite = GetMaxCollaborationTypeForSite(siteSubscription, site);
			flag = tenantLevelCollaborationType == SPCollaborationTypes.ExtranetWithShareByLink && maxCollaborationTypeForSite == SPCollaborationTypes.ExtranetWithShareByLink;
		}
		return flag;
	}

	public static bool IsShareByEmailUIEnabledOnSiteSubscription(SPSiteSubscription siteSubscription, SPSite site)
	{
		if (GuestSharingUIEnabledOnFarm())
		{
			return IsShareByEmailEnabledOnSiteSubscription(siteSubscription, site);
		}
		return false;
	}

	public static bool IsShareByLinkUIEnabledOnSiteSubscription(SPSiteSubscription siteSubscription, SPSite site)
	{
		if (GuestSharingUIEnabledOnFarm())
		{
			return IsShareByLinkEnabledOnSiteSubscription(siteSubscription, site);
		}
		return false;
	}

	private static void GetSiteSubscriptionProperty(SPSiteSubscription siteSubscription, GetPropertyCallback callback)
	{
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
			if (settings != null)
			{
				callback(settings);
			}
		}
	}

	private static void SetSiteSubscriptionProperty(SPSiteSubscription siteSubscription, SetPropertyCallback callback)
	{
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
			if (local != null)
			{
				SPSiteSubscriptionPropertyCollection properties = local.GetProperties(siteSubscription);
				callback(properties);
			}
		}
		else
		{
			string output = "Site subscription for the current tenant does not exist.";
			ULS.SendTraceTag(4990051u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
		}
	}

	public static SPCollaborationTypes GetTenantLevelCollaborationType(SPSiteSubscription siteSubscription)
	{
		SPCollaborationTypes collaborationType = SPCollaborationTypes.None;
		GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
		{
			if (subscriptionSettings.TryGetProperty("CollaborationTypeKey", out string value) && !Enum.TryParse<SPCollaborationTypes>(value, ignoreCase: true, out collaborationType))
			{
				string output = "The collaboration key type stored in Subscription property bag is not of String Type.";
				ULS.SendTraceTag(4990080u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
			}
		});
		return collaborationType;
	}

	public static SPCollaborationTypes GetMaxCollaborationTypeForPrefix(SPSiteSubscription siteSubscription, string prefix)
	{
		SPCollaborationTypes result = SPCollaborationTypes.ExtranetWithShareByLink;
		PrefixSharingMap<SPCollaborationTypes> prefixSharingMap = PrefixSharingMap<SPCollaborationTypes>.Deserialize(siteSubscription, "SitePrefixSharingMap", IsLimitedCollaborationTypeValidator);
		if (prefixSharingMap != null && prefixSharingMap.ContainsKey(prefix))
		{
			result = prefixSharingMap[prefix];
		}
		return result;
	}

	public static bool GetSharingEverEnabled(SPSiteSubscription siteSubscription)
	{
		bool result = false;
		GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
		{
			if (!subscriptionSettings.TryGetProperty("SharingEverEnabled", out result))
			{
				result = false;
			}
		});
		return result;
	}

	private static NoACP GetTenantNoACP(SPSiteSubscription siteSubscription, SPSite site, out bool isValid)
	{
		NoACP result = NoACP.NotTenantControlled;
		isValid = false;
		string prefixForSite = GetPrefixForSite(site);
		if (!string.IsNullOrWhiteSpace(prefixForSite))
		{
			PrefixSharingMap<NoACP> prefixSharingMap = PrefixSharingMap<NoACP>.Deserialize(siteSubscription, "SitePrefixNoACPMap");
			if (prefixSharingMap != null)
			{
				result = prefixSharingMap.GetEnumForPrefix(prefixForSite, NoACP.NotTenantControlled, out var defaultUsed);
				isValid = !defaultUsed;
			}
		}
		return result;
	}

	public static NoACP GetTenantNoACPForPrefix(SPSiteSubscription siteSubscription, string prefix)
	{
		NoACP result = NoACP.NotTenantControlled;
		PrefixSharingMap<NoACP> prefixSharingMap = PrefixSharingMap<NoACP>.Deserialize(siteSubscription, "SitePrefixNoACPMap");
		if (prefixSharingMap != null)
		{
			result = prefixSharingMap.GetEnumForPrefix(prefix, NoACP.NotTenantControlled, out var _);
		}
		return result;
	}

	public static NoACP GetNoACPForKnownSite(SPSiteSubscription siteSubscription, string propertyName)
	{
		NoACP result = NoACP.NotTenantControlled;
		GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
		{
			bool value = false;
			if (subscriptionSettings.TryGetProperty(propertyName, out value))
			{
				result = ((!value) ? NoACP.Disabled : NoACP.Enabled);
			}
			else
			{
				result = NoACP.NotTenantControlled;
			}
		});
		return result;
	}

	public static void SetTenantLevelCollaborationType(SPSiteSubscription siteSubscription, SPCollaborationTypes collaborationType)
	{
		SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
		{
			propertyCollection.SetValue("CollaborationTypeKey", Enum.GetName(typeof(SPCollaborationTypes), collaborationType));
			propertyCollection.SetValue("SharingEverEnabled", value: true);
			propertyCollection.Update();
		});
	}

	public static void SetMaxCollaborationTypeForPrefix(SPSiteSubscription siteSubscription, string prefix, SPCollaborationTypes maxCollaborationType)
	{
		PrefixSharingMap<SPCollaborationTypes> prefixSharingMap = PrefixSharingMap<SPCollaborationTypes>.Deserialize(siteSubscription, "SitePrefixSharingMap", IsLimitedCollaborationTypeValidator);
		prefixSharingMap[prefix] = maxCollaborationType;
		prefixSharingMap.Serialize();
	}

	public static void SetTenantNoACP(SPSiteSubscription siteSubscription, SPSite site, NoACP noACPValue)
	{
		PrefixSharingMap<NoACP>.Deserialize(siteSubscription, "SitePrefixNoACPMap")?.SetEnumForSite(site, noACPValue);
	}

	public static void SetSSSCRootNoACPNoThrow(SPSiteSubscription siteSubscription, NoACP newNoACPValue)
	{
		SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
		{
			if (newNoACPValue == NoACP.NotTenantControlled)
			{
				propertyCollection.Remove("SSSCNoACP");
			}
			else
			{
				propertyCollection.SetValue("SSSCNoACP", newNoACPValue == NoACP.Enabled);
			}
			propertyCollection.Update();
		});
	}

	public static void SetTenantNoACPForPrefix(SPSiteSubscription siteSubscription, string prefix, NoACP noACPValue)
	{
		PrefixSharingMap<NoACP>.Deserialize(siteSubscription, "SitePrefixNoACPMap")?.SetEnumForPrefix(prefix, noACPValue);
	}

	public static bool GuestSharingEnabledOnFarm()
	{
		bool flag = false;
		if (SPFarm.Local == null)
		{
			string output = "Local farm does not exist.  Therefore, treating as if guest sharing is disabled on the farm.";
			ULS.SendTraceTag(4990081u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
		}
		else if (!SPFarm.Local.Properties.ContainsKey("GuestSharingEnabled"))
		{
			string output2 = string.Format(CultureInfo.InvariantCulture, "Local farm does not have a '{0}' property.  Therefore, guest sharing is disabled on the farm.", new object[1] { "GuestSharingEnabled" });
			ULS.SendTraceTag(4990082u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output2);
		}
		else
		{
			bool? flag2 = SPFarm.Local.Properties["GuestSharingEnabled"] as bool?;
			if (!flag2.HasValue)
			{
				string output3 = string.Format(CultureInfo.InvariantCulture, "'{0}' property on local farm is not boolean.  Therefore, guest sharing is disabled on the farm.", new object[1] { "GuestSharingEnabled" });
				ULS.SendTraceTag(4990083u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output3);
			}
			else
			{
				flag = flag2.Value;
				string output4 = string.Format(CultureInfo.InvariantCulture, "Value of '{0}' property on local farm is {1}.", new object[2] { "GuestSharingEnabled", flag });
				ULS.SendTraceTag(4990084u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output4);
			}
		}
		return flag;
	}

	public static bool GuestSharingUIEnabledOnFarm()
	{
		bool flag = false;
		if (SPFarm.Local == null)
		{
			string output = "Local farm does not exist.  Therefore, treating as if guest sharing UI is disabled on the farm.";
			ULS.SendTraceTag(4990085u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
		}
		else if (!SPFarm.Local.Properties.ContainsKey("SPO-GuestSharingUIEnabled"))
		{
			string output2 = string.Format(CultureInfo.InvariantCulture, "Local farm does not have a '{0}' property.  Therefore, guest sharing UI is disabled on the farm.", new object[1] { "SPO-GuestSharingUIEnabled" });
			ULS.SendTraceTag(4990086u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output2);
		}
		else
		{
			bool? flag2 = SPFarm.Local.Properties["SPO-GuestSharingUIEnabled"] as bool?;
			if (!flag2.HasValue)
			{
				string output3 = string.Format(CultureInfo.InvariantCulture, "'{0}' property on local farm is not boolean.  Therefore, guest sharing UIs is disabled on the farm.", new object[1] { "SPO-GuestSharingUIEnabled" });
				ULS.SendTraceTag(4990087u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, output3);
			}
			else
			{
				flag = flag2.Value;
				string output4 = string.Format(CultureInfo.InvariantCulture, "Value of '{0}' property on local farm is {1}.", new object[2] { "SPO-GuestSharingUIEnabled", flag });
				ULS.SendTraceTag(4990088u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output4);
			}
		}
		return flag;
	}

	public static bool GetShowExternalSharingWarningOnFarm()
	{
		if (SPFarm.Local != null && SPFarm.Local.Properties.ContainsKey("ShowExternalSharingWarning"))
		{
			bool? flag = SPFarm.Local.Properties["ShowExternalSharingWarning"] as bool?;
			if (flag.HasValue)
			{
				bool value = flag.Value;
				string output = string.Format(CultureInfo.InvariantCulture, "Value of '{0}' property on local farm is {1}.", new object[2] { "ShowExternalSharingWarning", value });
				ULS.SendTraceTag(4990089u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
				return value;
			}
		}
		string output2 = string.Format(CultureInfo.InvariantCulture, "'{0}' property on local farm is false because Farm doesn't exist, or property doesn't exist, or it's not a Boolean.", new object[1] { "ShowExternalSharingWarning" });
		ULS.SendTraceTag(4990090u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output2);
		return false;
	}

	public static bool GetExternalSharingTipsEnabledInTenant(SPSiteSubscription subscription)
	{
		bool externalSharingTipsEnabled = false;
		bool propertyValueRetrieved = false;
		if (subscription != null)
		{
			GetSiteSubscriptionProperty(subscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (subscriptionSettings.TryGetProperty("ShowExternalSharingTips", out externalSharingTipsEnabled))
				{
					propertyValueRetrieved = true;
				}
			});
		}
		if (propertyValueRetrieved)
		{
			LogTenantSettingsPropertyValue("ShowExternalSharingTips", externalSharingTipsEnabled);
		}
		else
		{
			LogAbsentTenantSettingsProperty("ShowExternalSharingTips");
		}
		return externalSharingTipsEnabled;
	}

	public static void SetExternalSharingTipsEnabledInTenant(SPSiteSubscription siteSubscription, bool externalSharingTipsEnabled)
	{
		SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
		{
			propertyCollection.SetValue("ShowExternalSharingTips", externalSharingTipsEnabled);
			propertyCollection.Update();
		});
	}

	public static string GetExternalSharingHelpLinkUrlInTenant(SPSiteSubscription subscription)
	{
		string externalSharingHelpLinkUrl = null;
		bool propertyValueRetrieved = false;
		if (subscription != null)
		{
			GetSiteSubscriptionProperty(subscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (subscriptionSettings.TryGetProperty("ExternalSharingHelpLink", out externalSharingHelpLinkUrl))
				{
					propertyValueRetrieved = true;
				}
			});
		}
		if (propertyValueRetrieved)
		{
			LogTenantSettingsPropertyValue("ExternalSharingHelpLink", externalSharingHelpLinkUrl);
		}
		else
		{
			LogAbsentTenantSettingsProperty("ExternalSharingHelpLink");
		}
		return externalSharingHelpLinkUrl;
	}

	public static string GetExternalSharingHelpLinkUrlWithDefault(SPSiteSubscription subscription)
	{
		string text = GetExternalSharingHelpLinkUrlInTenant(subscription);
		if (text == null)
		{
			string text2 = ((CultureInfo.CurrentUICulture != null) ? CultureInfo.CurrentUICulture.Name : "en-us");
			text = string.Format(CultureInfo.InvariantCulture, "http://office.microsoft.com/{0}/redir/HA102894713.aspx", new object[1] { text2 });
		}
		return text;
	}

	public static void SetExternalSharingHelpLinkUrlInTenant(SPSiteSubscription siteSubscription, string externalSharingHelpLinkUrl)
	{
		SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
		{
			propertyCollection.SetValue("ExternalSharingHelpLink", externalSharingHelpLinkUrl);
			propertyCollection.Update();
		});
	}

	public static bool GetStringSubscriptionSettingAsBool(SPSiteSubscription siteSubscription, PropertyName propertyName, bool defaultValue)
	{
		bool value = defaultValue;
		if (!PropertyNameToSubscriptionSettingDictionary.ContainsKey(propertyName))
		{
			throw new InvalidOperationException($"Property name not supported: '{propertyName}'.");
		}
		if (siteSubscription != null)
		{
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (subscriptionSettings.TryGetProperty(PropertyNameToSubscriptionSettingDictionary[propertyName], out string value2) && !bool.TryParse(value2, out value))
				{
					value = defaultValue;
				}
			});
		}
		else
		{
			string output = $"SPSiteSubscription is null in GetStringSubscriptionSettingAsBool. Returning default value for: '{propertyName}', '{defaultValue}'.";
			ULS.SendTraceTag(8201668u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
		}
		return value;
	}

	public static void SetStringSubscriptionSettingFromBool(SPSiteSubscription siteSubscription, PropertyName propertyName, bool value)
	{
		string text = null;
		if (!PropertyNameToSubscriptionSettingDictionary.ContainsKey(propertyName))
		{
			throw new InvalidOperationException($"Property name not supported: '{propertyName}'.");
		}
		text = $"New value '{value}' being set for {propertyName.ToString()}.";
		ULS.SendTraceTag(8201671u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, text);
		if (siteSubscription != null)
		{
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue(PropertyNameToSubscriptionSettingDictionary[propertyName], value.ToString());
				propertyCollection.Update();
			});
		}
		else
		{
			text = $"SPSiteSubscription is null in SetStringSubscriptionSettingFromBool. New value '{value}' cannot be set for {propertyName.ToString()}.";
			ULS.SendTraceTag(8201674u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, text);
		}
	}

	public static bool GetSearchResolveSettingInTenant(SPSiteSubscription siteSubscription)
	{
		bool value = false;
		if (siteSubscription != null)
		{
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (!subscriptionSettings.TryGetProperty("DutyOfCarePeoplePicker", out value))
				{
					value = false;
				}
			});
		}
		else
		{
			string output = "SPSiteSubscription is null in GetSearchResolveSettingInTenant. Returning default value false";
			ULS.SendTraceTag(7911051u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
		}
		return value;
	}

	public static void SetSearchResolveSettingInTenant(SPSiteSubscription siteSubscription, bool value)
	{
		string text = null;
		if (siteSubscription != null)
		{
			text = $"SetSearchResolveSettingInTenant. New value:'{value}'";
			ULS.SendTraceTag(7911054u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, text);
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue("DutyOfCarePeoplePicker", value);
				propertyCollection.Update();
			});
		}
		else
		{
			text = $"SPSiteSubscription is null in SetSearchResolveSettingInTenant. New value '{value}' cannot be set";
			ULS.SendTraceTag(7911057u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, text);
		}
	}

	public static bool GetOfficeClientADALDisabledInTenant(SPSiteSubscription siteSubscription)
	{
		bool officeClientADALDisabled = false;
		if (siteSubscription != null)
		{
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (subscriptionSettings.TryGetProperty("OfficeClientADALDisabled", out officeClientADALDisabled))
				{
					LogTenantSettingsPropertyValue("OfficeClientADALDisabled", officeClientADALDisabled);
				}
				else
				{
					LogAbsentTenantSettingsProperty("OfficeClientADALDisabled");
				}
			});
		}
		else
		{
			string output = "SPSiteSubscription is null in GetOfficeClientADALDisabledInTenant returning default value.";
			ULS.SendTraceTag(7905569u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
		}
		return officeClientADALDisabled;
	}

	public static void SetOfficeClientADALDisabledInTenant(SPSiteSubscription siteSubscription, bool officeClientADALDisabled)
	{
		if (siteSubscription != null)
		{
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue("OfficeClientADALDisabled", officeClientADALDisabled);
				propertyCollection.Update();
			});
		}
		else
		{
			string output = $"SPSiteSubscription is null in SetOfficeClientADALDisabledInTenant. New value '{officeClientADALDisabled}' cannot be set.";
			ULS.SendTraceTag(7905600u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
		}
	}

	public static bool GetRequireAcceptingAccountMatchInvitedAccountInTenant(SPSiteSubscription siteSubscription)
	{
		bool result = false;
		bool propertyValueRetrieved = false;
		if (siteSubscription != null)
		{
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				bool value = false;
				if (subscriptionSettings.TryGetProperty("RequireAcceptingAccountMatchInvitedAccount", out value))
				{
					result = value;
					propertyValueRetrieved = true;
				}
			});
		}
		if (propertyValueRetrieved)
		{
			LogTenantSettingsPropertyValue("RequireAcceptingAccountMatchInvitedAccount", result);
		}
		else
		{
			LogAbsentTenantSettingsProperty("RequireAcceptingAccountMatchInvitedAccount");
		}
		return result;
	}

	public static void SetRequireAcceptingAccountMatchInvitedAccountInTenant(SPSiteSubscription siteSubscription, bool value)
	{
		if (siteSubscription != null)
		{
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue("RequireAcceptingAccountMatchInvitedAccount", value);
				propertyCollection.Update();
			});
		}
		else
		{
			string output = string.Format("Site subscription is null. Property '{0}' cannot be set to '{1}'.", "RequireAcceptingAccountMatchInvitedAccount", value);
			ULS.SendTraceTag(7942867u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
		}
	}

	private static SPBasePermissions ApplyNoACPToPermissions(NoACP noACPValue, SPBasePermissions initialPermissions)
	{
		SPBasePermissions sPBasePermissions = initialPermissions;
		switch (noACPValue)
		{
		case NoACP.Disabled:
			sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFFBFFFFuL);
			break;
		case NoACP.Enabled:
			sPBasePermissions |= SPBasePermissions.AddAndCustomizePages;
			break;
		default:
			ULS.SendTraceTag(4990091u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, "Not Tenant Controlled should be the only other setting. Encountered: " + noACPValue);
			break;
		case NoACP.NotTenantControlled:
			break;
		}
		return sPBasePermissions;
	}

	private static SPBasePermissions GetACPAdjustedPermissionsForPrefixSite(SPSiteSubscription siteSubscription, SPSite site, SPBasePermissions initialPermissions, out bool isValid)
	{
		NoACP tenantNoACP = GetTenantNoACP(siteSubscription, site, out isValid);
		return ApplyNoACPToPermissions(tenantNoACP, initialPermissions);
	}

	private static SPBasePermissions TryGetACPAdjustedPermissionsForKnownSite(SPSiteSubscription siteSubscription, SPSite site, SPBasePermissions initialPermissions, out bool isValid, string portalUrl = null, string denyPermMaskGroupId = null)
	{
		SPBasePermissions result = initialPermissions;
		isValid = false;
		string url = site.Url;
		if (!string.IsNullOrEmpty(portalUrl))
		{
			string text = portalUrl;
			text = text.TrimEnd('/');
			NoACP noACPValue = NoACP.NotTenantControlled;
			if (url.Equals(text, StringComparison.OrdinalIgnoreCase))
			{
				isValid = true;
				noACPValue = GetNoACPForKnownSite(siteSubscription, "SSSCNoACP");
			}
			else if (!string.IsNullOrWhiteSpace(denyPermMaskGroupId))
			{
				isValid = true;
				noACPValue = GetNoACPForKnownSite(siteSubscription, denyPermMaskGroupId);
			}
			result = ApplyNoACPToPermissions(noACPValue, initialPermissions);
		}
		return result;
	}

	public static SPBasePermissions GetACPAdjustedPermissionsForSite(SPSiteSubscription siteSubscription, SPSite site, SPBasePermissions initialPermissions, out bool isValid, string portalUrl = null, string denyPermMaskGroupId = null)
	{
		SPBasePermissions sPBasePermissions = initialPermissions;
		isValid = false;
		sPBasePermissions = GetACPAdjustedPermissionsForPrefixSite(siteSubscription, site, initialPermissions, out isValid);
		if (!isValid)
		{
			sPBasePermissions = TryGetACPAdjustedPermissionsForKnownSite(siteSubscription, site, initialPermissions, out isValid, portalUrl, denyPermMaskGroupId);
		}
		if (!isValid)
		{
			sPBasePermissions = initialPermissions;
			isValid = true;
		}
		return sPBasePermissions;
	}

	internal static string GetPrefixForSite(SPSite site)
	{
		string result = string.Empty;
		SPPrefixCollection sPPrefixCollection = null;
		sPPrefixCollection = ((!site.HostHeaderIsSiteName) ? site.WebApplication.Prefixes : SPWebService.ContentService.HostHeaderPrefixes);
		if (sPPrefixCollection != null)
		{
			SPPrefix matchedPrefix = null;
			sPPrefixCollection.FindSiteRoot(site.ServerRelativeUrl, out matchedPrefix);
			if (matchedPrefix != null)
			{
				string name = matchedPrefix.Name;
				if (!string.IsNullOrWhiteSpace(name))
				{
					result = name;
				}
			}
		}
		return result;
	}

	private static void LogAbsentTenantSettingsProperty(string propertyName)
	{
		string output = string.Format(CultureInfo.InvariantCulture, "'{0}' property in tenant cannot be retrieved, because the tenant settings don't exist, or property doesn't exist, or it's not of the intended type.", new object[1] { propertyName });
		ULS.SendTraceTag(5566734u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
	}

	private static void LogTenantSettingsPropertyValue(string propertyName, object propertyValue)
	{
		string output = string.Format(CultureInfo.InvariantCulture, "'{0}' property in tenant is being reported as: {1}.", new object[2] { propertyName, propertyValue });
		ULS.SendTraceTag(5566737u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
	}

	public static bool GetProvisionSharedWithEveryoneFolderSetting(SPSiteSubscription siteSubscription)
	{
		bool result = false;
		if (siteSubscription == null)
		{
			result = true;
		}
		else
		{
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				string value = "";
				if (subscriptionSettings.TryGetProperty("ProvisionSharedWithEveryoneFolder", out value))
				{
					if (!bool.TryParse(value, out result))
					{
						result = false;
					}
				}
				else
				{
					result = false;
				}
			});
		}
		return result;
	}

	public static void SetProvisionSharedWithEveryoneFolderSetting(SPSiteSubscription siteSubscription, bool provisionSharedWithEveryoneFolder)
	{
		if (siteSubscription != null)
		{
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue("ProvisionSharedWithEveryoneFolder", provisionSharedWithEveryoneFolder.ToString());
				propertyCollection.Update();
			});
		}
		else
		{
			string output = string.Format(CultureInfo.InvariantCulture, "SPSiteSubscription is null in SetSharedWithEveryoneProvisioningSetting. New value '{0}' cannot be set.", new object[1] { provisionSharedWithEveryoneFolder });
			ULS.SendTraceTag(8001671u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, output);
		}
	}

	public static string GetSignInAccelerationDomain(SPSiteSubscription siteSubscription)
	{
		string result = string.Empty;
		bool propertyValueRetrieved = false;
		if (siteSubscription != null)
		{
			GetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionSettings subscriptionSettings)
			{
				if (subscriptionSettings.TryGetProperty("TenantWhrValue", out string value))
				{
					result = value;
					propertyValueRetrieved = true;
				}
			});
		}
		if (propertyValueRetrieved)
		{
			LogTenantSettingsPropertyValue("TenantWhrValue", result);
		}
		else
		{
			LogAbsentTenantSettingsProperty("TenantWhrValue");
		}
		return result;
	}

	public static void SetSignInAccelerationDomain(SPSiteSubscription siteSubscription, string value)
	{
		if (siteSubscription != null)
		{
			SetSiteSubscriptionProperty(siteSubscription, delegate(SPSiteSubscriptionPropertyCollection propertyCollection)
			{
				propertyCollection.SetValue("TenantWhrValue", value);
				propertyCollection.Update();
			});
		}
		else
		{
			string output = string.Format("Site subscription is null. Property '{0}' cannot be set to '{1}'.", "TenantWhrValue", value);
			ULS.SendTraceTag(8201677u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Unexpected, output);
		}
	}
}
