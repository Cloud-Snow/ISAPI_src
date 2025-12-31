using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.ManagementAgent;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class ProfileDispatcher
{
	internal const long nTicksTo1601 = 504911232000000000L;

	private Dictionary<string, Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch> m_ProfileChangeBatches;

	private static volatile Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher m_ProfileDispatcher = null;

	private static object m_syncRoot = new object();

	internal Dictionary<string, Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch> ProfileChangeBatches => m_ProfileChangeBatches;

	internal static int MaxBatchesPerDispatcher { get; set; }

	internal static string RemoveInvalidXMLCharacters(string input)
	{
		if (string.IsNullOrEmpty(input))
		{
			return "";
		}
		StringBuilder stringBuilder = new StringBuilder(input.Length);
		for (int i = 0; i < input.Length; i = checked(i + 1))
		{
			int num = input[i];
			if (num == 9 || num == 10 || num == 13 || (num >= 32 && num <= 55295) || (num >= 57344 && num <= 65533) || (num >= 65536 && num <= 1114111))
			{
				stringBuilder.Append(input[i]);
			}
			else
			{
				stringBuilder.Append("");
			}
		}
		return stringBuilder.ToString();
	}

	internal static void RemoveInvalidXMLCharacters(IEnumerable<PropertyChangeData> propertyList)
	{
		if (propertyList == null)
		{
			return;
		}
		foreach (PropertyChangeData property in propertyList)
		{
			if (property.Values == null)
			{
				continue;
			}
			for (int i = 0; i < property.Values.Length; i = checked(i + 1))
			{
				object obj = property.Values[i];
				if (obj != null && obj is string input)
				{
					property.Values[i] = RemoveInvalidXMLCharacters(input);
				}
			}
		}
	}

	internal static ProfileChangeData GetProfileChangeData(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection propertyMapping, Microsoft.Office.Server.UserProfiles.ADImport.ItemInfo item, ProfileTypePropertyManager propManager)
	{
		if (string.IsNullOrEmpty(item.ItemDN) || string.IsNullOrEmpty(item.TenantDN) || item.ObjectGuid == Guid.Empty)
		{
			string text = "GetProfileChangeData: Incomplete item found, '" + item.ItemDN + "': will try again when data becomes available";
			ULS.SendTraceTag(1083340u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
			throw new ADImportInvalidDataException(text);
		}
		ProfileChangeData profileChangeData = new ProfileChangeData();
		if (item.IsDeleted)
		{
			profileChangeData.ChangeType = Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Delete;
		}
		else if (item.ItemType == 0)
		{
			profileChangeData.ChangeType = Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Modify;
		}
		else
		{
			profileChangeData.ChangeType = Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Add;
		}
		if (item.ItemType == 1)
		{
			profileChangeData.ObjectClass = "User";
		}
		else if (item.ItemType == 2)
		{
			profileChangeData.ObjectClass = "Group";
		}
		else if (((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).IsCrossForest && item.ItemType == 5)
		{
			profileChangeData.ObjectClass = "Contact";
		}
		else if (item.ItemType == 4)
		{
			profileChangeData.ObjectClass = "User";
		}
		else
		{
			profileChangeData.ObjectClass = "";
		}
		profileChangeData.ObjectGuid = item.ObjectGuid;
		profileChangeData.DistinguishedName = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.ObjectGuidStringFromExtendedDN(item.ItemDN);
		profileChangeData.ProfileIdentifier = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(item.ItemDN);
		Dictionary<string, PropertyChangeData> dictionary = new Dictionary<string, PropertyChangeData>(StringComparer.OrdinalIgnoreCase);
		FillPropertyFromValue(item.ObjectGuid.ToByteArray(), dictionary, "ADGuid");
		FillPropertyFromValue(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetDCId(serverConfig), dictionary, "DCId");
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.PartitionAwareProfileImport))
		{
			FillPropertyFromValue(item.TenantDN, dictionary, "TenantDN");
		}
		if (!item.IsDeleted && item.Entry != null)
		{
			FillAllProperties(serverConfig, ldapConnection, propertyMapping, item, profileChangeData, propManager, dictionary);
		}
		profileChangeData.PropertyChanges = new PropertyChangeData[dictionary.Count];
		dictionary.Values.CopyTo(profileChangeData.PropertyChanges, 0);
		RemoveInvalidXMLCharacters(profileChangeData.PropertyChanges);
		return profileChangeData;
	}

	internal static void FillAllProperties(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection propertyMapping, Microsoft.Office.Server.UserProfiles.ADImport.ItemInfo item, ProfileChangeData newProfile, ProfileTypePropertyManager propManager, IDictionary<string, PropertyChangeData> propertyChanges)
	{
		SearchResultEntry entry = item.Entry;
		if (entry == null)
		{
			return;
		}
		string value = null;
		string value2 = null;
		string value3 = null;
		string mail = string.Empty;
		if (!(serverConfig is Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfiguration))
		{
			return;
		}
		if (!profileConfiguration.IsFullSync && Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "whenChanged", out var value4))
		{
			DateTime utcNow = DateTime.UtcNow;
			DateTime value5 = (string.IsNullOrEmpty(value4) ? utcNow : DateTime.Parse(value4, CultureInfo.InvariantCulture));
			if (utcNow.Subtract(new TimeSpan(60, 0, 0, 0)).CompareTo(value5) > 0)
			{
				profileConfiguration.SawOldData = true;
			}
		}
		FillPropertyFromValue(item.FilterOutUserCreation, propertyChanges, "FilterOutUserCreation");
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "department", out value4))
		{
			FillPropertyFromValue(value4, propertyChanges, "Department");
			FillPropertyFromValue(value4, propertyChanges, "SPS-Department");
		}
		FillPropertyFromStringAttribute(entry, propertyChanges, "description", "Description");
		if (!FillPropertyFromStringAttribute(entry, propertyChanges, "displayName", "PreferredName") && newProfile.ChangeType == Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Add)
		{
			string displayNameFromSourceReference = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetDisplayNameFromSourceReference(Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(item.ItemDN));
			FillPropertyFromValue(displayNameFromSourceReference, propertyChanges, "PreferredName");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "DistinguishedName", out value4))
		{
			string value6 = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(value4);
			FillPropertyFromValue(value6, propertyChanges, "SPS-DistinguishedName");
		}
		else if (newProfile.ChangeType == Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Add)
		{
			string value7 = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(item.ItemDN);
			FillPropertyFromValue(value7, propertyChanges, "SPS-DistinguishedName");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msExchHideFromAddressLists", out value4) && bool.TryParse(value4, out var result))
		{
			FillPropertyFromValue(result, propertyChanges, "SPS-HideFromAddressLists");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msExchRecipientTypeDetails", out value4) && long.TryParse(value4, out var result2))
		{
			FillPropertyFromValue(result2, propertyChanges, "SPS-RecipientTypeDetails");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msOnline-GroupType", out value4))
		{
			bool flag = int.Parse(value4, CultureInfo.InvariantCulture) == 1;
			FillPropertyFromValue(flag, propertyChanges, "IsUnifiedGroup");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(entry, "msOnline-ObjectID", out var value8, ignoreEmptyValue: true))
		{
			Guid guid = new Guid(value8);
			FillPropertyFromValue(guid, propertyChanges, "msOnline-ObjectID");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msOnline-UserType", out value4) && int.TryParse(value4, out var result3))
		{
			FillPropertyFromValue(result3, propertyChanges, "SPS-UserType");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "mail", out value4))
		{
			if (string.IsNullOrWhiteSpace(value4))
			{
				value4 = "(null)";
			}
			else
			{
				mail = (value4 = value4.Trim());
			}
			FillPropertyFromValue(value4, propertyChanges, "MailNickName");
		}
		else if (newProfile.ChangeType == Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Add && item.ItemType == 2)
		{
			string value9 = "(null)";
			FillPropertyFromValue(value9, propertyChanges, "MailNickName");
		}
		FillPropertyFromStringAttribute(entry, propertyChanges, "givenName", "FirstName");
		FillPropertyFromStringAttribute(entry, propertyChanges, "physicalDeliveryOfficeName", "Office");
		if (FillPropertyFromStringAttribute(entry, propertyChanges, "preferredLanguage", "SPS-MUILanguages"))
		{
			FillPropertyFromValue(true, propertyChanges, "SPS-RegionalSettings-Initialized");
		}
		FillPropertyFromStringAttribute(entry, propertyChanges, "sn", "LastName");
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "title", out value4))
		{
			FillPropertyFromValue(value4, propertyChanges, "SPS-JobTitle");
			FillPropertyFromValue(value4, propertyChanges, "Title");
		}
		FillPropertyFromStringAttribute(entry, propertyChanges, "telephoneNumber", "WorkPhone");
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msOnline-UserPrincipalName", out value4))
		{
			value = value4;
			FillPropertyFromValue(value4, propertyChanges, "SPS-UserPrincipalName");
		}
		else
		{
			FillPropertyFromStringAttribute(entry, propertyChanges, "userPrincipalName", "SPS-UserPrincipalName");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "groupType", out value4))
		{
			int num = (string.IsNullOrEmpty(value4) ? 1 : int.Parse(value4, CultureInfo.InvariantCulture));
			FillPropertyFromValue(num, propertyChanges, "GroupType");
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "manager", out value4))
		{
			string text = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.ObjectGuidStringFromExtendedDN(value4);
			ULS.SendTraceTag(2478208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileDispatcher:FillAllProperties: Item DN='{0}' objGuid='{1}' has Manager ADGuid='{2}', Manager ExtendedDN='{3}'", item.ItemDN, item.ObjectGuid, text, value4);
			FillPropertyFromValue(text, propertyChanges, "Manager");
		}
		IList<object> list = null;
		if (entry.Attributes.Contains("member"))
		{
			DirectoryAttribute directoryAttribute = entry.Attributes["member"];
			list = directoryAttribute.GetValues(typeof(string));
		}
		bool flag2 = false;
		foreach (string attributeName in entry.Attributes.AttributeNames)
		{
			if (attributeName.StartsWith("member;range", StringComparison.OrdinalIgnoreCase))
			{
				flag2 = true;
				list = entry.Attributes[attributeName].GetValues(typeof(string));
				break;
			}
		}
		if (flag2 || (list != null && list.Count >= 5000))
		{
			List<object> list2 = new List<object>(list);
			list = list2;
			RangeQuery(list2, ldapConnection, item.USNChanged, Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(item.ItemDN), "member", typeof(string));
		}
		checked
		{
			if (list != null)
			{
				object[] array = new object[list.Count];
				for (int i = 0; i < list.Count; i++)
				{
					array[i] = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.ObjectGuidStringFromExtendedDN((string)list[i]);
				}
				FillPropertyFromValues(array, propertyChanges, "Member");
			}
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "SPO-IsSharePointOnlineObject", out value4))
			{
				bool.TryParse(value4, out var result4);
				FillPropertyFromValue(result4, propertyChanges, "SPO-IsSPO");
			}
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msOnline-Placeholder", out value4))
			{
				bool.TryParse(value4, out var result5);
				FillPropertyFromValue(result5, propertyChanges, "SPO-IsPlaceholder");
			}
			if (FillPropertyFromStringAttribute(entry, propertyChanges, "msOnline-UserPrincipalName", "SPS-ClaimID"))
			{
				string value10 = "membership";
				FillPropertyFromValue(value10, propertyChanges, "SPS-ClaimProviderID");
				value10 = "Forms";
				FillPropertyFromValue(value10, propertyChanges, "SPS-ClaimProviderType");
			}
			FillPropertyFromBinaryAttribute(entry, propertyChanges, "objectSid", "SID");
			if (entry.Attributes.Contains("proxyAddresses"))
			{
				DirectoryAttribute directoryAttribute2 = entry.Attributes["proxyAddresses"];
				object[] values = directoryAttribute2.GetValues(typeof(string));
				string value11 = string.Empty;
				string value12 = string.Empty;
				string value13 = string.Empty;
				if (values != null && values.Length > 0)
				{
					object[] array2 = values;
					foreach (object obj in array2)
					{
						string text3 = (string)obj;
						if (string.IsNullOrEmpty(value11) && text3.StartsWith("sip:", StringComparison.OrdinalIgnoreCase))
						{
							value11 = text3.Substring(4);
						}
						if (string.IsNullOrEmpty(value12) && text3.StartsWith("smtp:", StringComparison.OrdinalIgnoreCase))
						{
							value12 = text3.Substring(5);
						}
						if (string.IsNullOrEmpty(value13) && text3.StartsWith("SMTP:", StringComparison.Ordinal))
						{
							value13 = text3.Substring(5);
						}
					}
				}
				if (!string.IsNullOrEmpty(value11))
				{
					FillPropertyFromValue(value11, propertyChanges, "SPS-SipAddress");
				}
				if (!string.IsNullOrEmpty(value13))
				{
					FillPropertyFromValue(value13, propertyChanges, "WorkEmail");
				}
				else if (!string.IsNullOrEmpty(value12))
				{
					FillPropertyFromValue(value12, propertyChanges, "WorkEmail");
				}
			}
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "samAccountName", out value4))
			{
				value2 = value4;
				string importDomain = profileConfiguration.ImportDomain;
				if (importDomain != null)
				{
					value4 = importDomain + "\\" + value4;
					value3 = value4;
				}
				FillPropertyFromValue(value4, propertyChanges, "AccountName");
				if (item.ItemType == 1)
				{
					newProfile.ProfileIdentifier = value4;
				}
			}
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "msDS-SourceObjectDN", out value4))
			{
				if (string.Compare(value4, item.ItemDN, StringComparison.OrdinalIgnoreCase) != 0)
				{
					FillPropertyFromValue(value4, propertyChanges, "msDS-SourceObjectDN");
				}
			}
			else if (newProfile.ChangeType == Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Add && profileConfiguration.IsCrossForest && item.ItemType == 5)
			{
				throw new ADImportNotSupportedException("Contact object '" + item.ItemDN + "' without a valid SourceObjectDN is not supported!");
			}
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "url", out value4))
			{
				string value14 = (string.IsNullOrWhiteSpace(value4) ? Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetUrlFromMail(mail) : value4.Trim());
				FillPropertyFromValue(value14, propertyChanges, "Url");
			}
			else if (newProfile.ChangeType == Microsoft.Office.Server.UserProfiles.ManagementAgent.ChangeTypes.Add)
			{
				string urlFromMail = Microsoft.Office.Server.UserProfiles.MembershipGlobal.GetUrlFromMail(mail);
				FillPropertyFromValue(urlFromMail, propertyChanges, "Url");
			}
			FillPropertyFromStringAttribute(entry, propertyChanges, "wWWHomePage", "PublicSiteRedirect");
			if (!string.IsNullOrEmpty(value))
			{
				FillPropertyFromValue(value, propertyChanges, "UserName");
			}
			else if (!string.IsNullOrEmpty(value2))
			{
				FillPropertyFromValue(value2, propertyChanges, "UserName");
			}
			else if (!string.IsNullOrEmpty(value3))
			{
				FillPropertyFromValue(value3, propertyChanges, "UserName");
			}
			if (ServerApplication.IsSPO && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ADImportUserTenantInstanceId) && entry.Attributes.Contains("msOnline-ServiceInfo"))
			{
				try
				{
					DirectoryAttribute directoryAttribute3 = entry.Attributes["msOnline-ServiceInfo"];
					string[] array3 = directoryAttribute3.GetValues(typeof(string)) as string[];
					bool flag3 = false;
					if (array3 != null && array3.Length > 0)
					{
						ULS.SendTraceTag(8176214u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Loaded {0} attribute values. Item DN='{1}'.", "msOnline-ServiceInfo", item.ItemDN);
						using (new SPMonitoredScope("ProfileDispatcher.FillAllProperties.msOnline-ServiceInfo"))
						{
							ServiceInfoValue serviceInfoValue = Microsoft.Office.Server.UserProfiles.ServiceInfoHelper.FindSharePointCommonServiceInfo(array3);
							if (serviceInfoValue != null && Microsoft.Office.Server.UserProfiles.ServiceInfoHelper.TryLoadInstanceId(serviceInfoValue, out var instanceId))
							{
								FillPropertyFromValue(instanceId, propertyChanges, "SPS-TenantInstanceId");
								flag3 = true;
							}
						}
					}
					if (!flag3)
					{
						ULS.SendTraceTag(8176215u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Could not load tenant InstanceId from user ServiceInfo. Item DN='{0}'", item.ItemDN);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8176216u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "FillAllProperties :: Exception occured. Item DN='{0}'. Exception Message - {1}", item.ItemDN, ex.Message);
				}
			}
			if (propertyMapping == null)
			{
				return;
			}
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping item2 in propertyMapping)
			{
				try
				{
					string text4 = item2.ProfileProperty.Trim();
					ProfileTypeProperty propertyByName = propManager.GetPropertyByName(text4);
					if (propertyByName == null || propertyByName.CoreProperty == null)
					{
						ULS.SendTraceTag(2122403u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FillAllProperties :: The schema for User Profile Property '{0}' is not yet available for mapping - please try a full import.", text4);
					}
					else
					{
						if (!item2.IsConstantMapping)
						{
							if (!item.mappedAttributes.TryGetValue(item2.ADAttribute, out var value15))
							{
								continue;
							}
							object[] array4 = null;
							object value16 = null;
							switch (propertyByName.CoreProperty.Type)
							{
							case "string (Single Value)":
							case "string":
							case "string (Multi Value)":
							case "big integer":
							case "boolean":
							case "Email":
							case "float":
							case "HTML":
							case "integer":
							case "Person":
							case "URL":
							case "timezone":
								array4 = value15.GetValues(typeof(string));
								if (array4 != null && array4.Length > 0)
								{
									value16 = array4[0];
								}
								break;
							case "date":
							case "datenoyear":
							case "date time":
								array4 = value15.GetValues(typeof(string));
								if (array4 != null && array4.Length > 0)
								{
									try
									{
										long num2 = long.Parse((string)array4[0], CultureInfo.InvariantCulture);
										long num3 = num2 + 504911232000000000L;
										value16 = num3;
									}
									catch (Exception ex2)
									{
										ULS.SendTraceTag(2195874u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "DateTIme Exception while gettign ticks - {0} Fallback to using as string  ", ex2.Message);
										value16 = array4[0];
									}
								}
								break;
							case "unique identifier":
								array4 = value15.GetValues(typeof(byte[]));
								if (array4 != null && array4.Length > 0)
								{
									Guid guid2 = new Guid((byte[])array4[0]);
									value16 = guid2;
								}
								break;
							case "binary":
								array4 = value15.GetValues(typeof(byte[]));
								if (array4 != null && array4.Length > 0)
								{
									value16 = array4[0];
								}
								break;
							default:
								ULS.SendTraceTag(1401543u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FillAllProperties :: Custom mapping : Invalid Cast. The Type of property {0} does not match any supported Sharepoint property types.", item2.ProfileProperty);
								break;
							}
							if (propertyByName.CoreProperty.IsMultivalued)
							{
								FillPropertyFromValues(array4, propertyChanges, item2.ProfileProperty);
							}
							else
							{
								FillPropertyFromValue(value16, propertyChanges, item2.ProfileProperty);
							}
							continue;
						}
						switch (propertyByName.CoreProperty.Type)
						{
						case "string (Single Value)":
						case "string":
						case "big integer":
						case "boolean":
						case "date":
						case "datenoyear":
						case "date time":
						case "Email":
						case "float":
						case "HTML":
						case "integer":
						case "Person":
						case "URL":
						case "timezone":
							FillPropertyFromValue(item2.ConstantMappingValue, propertyChanges, item2.ProfileProperty);
							break;
						default:
							ULS.SendTraceTag(1401544u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FillAllProperties :: Constant mapping : Invalid Cast. The Type of property {0} does not match any supported Sharepoint property types for constant mapping.", item2.ProfileProperty);
							break;
						}
					}
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(1401545u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FillAllProperties :: Custom/Constant Mapping : Exception occured while mapping property {0}  - Exception Message - {1}", item2.ProfileProperty, ex3.Message);
				}
			}
		}
	}

	private static bool FillPropertyFromBinaryAttribute(SearchResultEntry adEntry, IDictionary<string, PropertyChangeData> propertyChanges, string attributeName, string destinationPropName, bool ignoreEmptyValue = false)
	{
		if (!Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(adEntry, attributeName, out var value, ignoreEmptyValue))
		{
			return false;
		}
		FillPropertyFromValue(value, propertyChanges, destinationPropName);
		return true;
	}

	private static bool FillPropertyFromStringAttribute(SearchResultEntry adEntry, IDictionary<string, PropertyChangeData> propertyChanges, string attributeName, string destinationPropName, bool ignoreEmptyValue = false)
	{
		if (!Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(adEntry, attributeName, out var value, ignoreEmptyValue))
		{
			return false;
		}
		FillPropertyFromValue(value, propertyChanges, destinationPropName);
		return true;
	}

	private static void FillPropertyFromValue(object value, IDictionary<string, PropertyChangeData> propertyChanges, string destinationPropName)
	{
		FillPropertyFromValues(new object[1] { value }, propertyChanges, destinationPropName);
	}

	private static void FillPropertyFromValues(object[] values, IDictionary<string, PropertyChangeData> propertyChanges, string destinationPropName)
	{
		propertyChanges[destinationPropName] = new PropertyChangeData
		{
			Name = destinationPropName,
			Values = values
		};
	}

	internal static void RangeQuery(List<object> valuesList, LdapConnection ldapConnection, long uSNChanged, string dn, string attribute, Type valueType)
	{
		string output = string.Format(CultureInfo.CurrentCulture, "RangeQuery: Retrieving attribute '{0}' of item '{1}' using Range Query.", new object[2] { attribute, dn });
		ULS.SendTraceTag(1454177u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, output);
		SearchRequest searchRequest = new SearchRequest(dn, (string)null, SearchScope.Base, new string[0]);
		Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.AddExtendedControls(searchRequest);
		bool flag = false;
		while (!flag)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "{0};range={1}-*", new object[2] { attribute, valuesList.Count });
			searchRequest.Attributes.Clear();
			searchRequest.Attributes.Add(text);
			searchRequest.Attributes.Add("uSNChanged");
			SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
			if (searchResponse == null || searchResponse.ResultCode != ResultCode.Success || searchResponse.Entries == null || searchResponse.Entries.Count != 1 || searchResponse.Entries[0] == null || searchResponse.Entries[0].Attributes == null || searchResponse.Entries[0].Attributes.AttributeNames == null)
			{
				output = string.Format(CultureInfo.CurrentCulture, "RangeQuery: Invalid LDAP Response when retrieving attribute '{0}' of item '{1}' using Range Query.", new object[2] { attribute, dn });
				ULS.SendTraceTag(1454178u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output);
				throw new ADImportInvalidDataException(output);
			}
			if (searchResponse.ResultCode == ResultCode.Referral && searchResponse.Referral.Length >= 1)
			{
				output = string.Format(CultureInfo.CurrentCulture, "    WARNING - RangeQuery: Referral returned when retrieving attribute '{0}' of item '{1}' using Range Query. Will retry in Error item scan.", new object[2] { attribute, dn });
				ULS.SendTraceTag(1454179u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output);
				throw new ADImportInvalidDataException(output);
			}
			SearchResultEntry searchResultEntry = searchResponse.Entries[0];
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(searchResultEntry, "uSNChanged", out var value))
			{
				long num = 0L;
				if (!string.IsNullOrEmpty(value))
				{
					num = long.Parse(value, CultureInfo.InvariantCulture);
				}
				if (0 == uSNChanged)
				{
					uSNChanged = num;
				}
				else if (num != uSNChanged)
				{
					output = string.Format(CultureInfo.CurrentCulture, "    WARNING - RangeQuery: Item was changed while retrieving attribute '{0}' of item '{1}'. Will retry in Error item scan.", new object[2] { attribute, dn });
					ULS.SendTraceTag(1454208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output);
					throw new ADImportInvalidDataException(output);
				}
			}
			foreach (string attributeName in searchResultEntry.Attributes.AttributeNames)
			{
				if (!attributeName.Equals("uSNChanged", StringComparison.OrdinalIgnoreCase) && searchResultEntry.Attributes[attributeName].Count > 0)
				{
					text = attributeName;
					flag = text.IndexOf("*", 0, StringComparison.OrdinalIgnoreCase) > 0;
					break;
				}
			}
			if (!searchResultEntry.Attributes.Contains(text))
			{
				break;
			}
			DirectoryAttribute directoryAttribute = searchResultEntry.Attributes[text];
			if (directoryAttribute == null)
			{
				break;
			}
			object[] values = directoryAttribute.GetValues(valueType);
			if (values != null && values.Length > 0)
			{
				valuesList.AddRange(values);
			}
		}
		output = string.Format(CultureInfo.CurrentCulture, "RangeQuery: Retrieved {0} values of attribute '{1}' of item '{2}' using Range Query.", new object[3] { valuesList.Count, attribute, dn });
		ULS.SendTraceTag(1454209u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, output);
	}

	private ProfileDispatcher(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig)
	{
		m_ProfileChangeBatches = new Dictionary<string, Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch>();
		MaxBatchesPerDispatcher = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetMaxBatchesPerDispatcher(serverConfig);
	}

	internal static Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher GetDispatcher(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig)
	{
		lock (m_syncRoot)
		{
			if (m_ProfileDispatcher == null)
			{
				m_ProfileDispatcher = new Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher(serverConfig);
			}
		}
		return m_ProfileDispatcher;
	}

	private static bool AddTenantBatch(string tenantDN, string profileServiceEndPoint, Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, out Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch profileChangeBatch)
	{
		profileChangeBatch = null;
		if (string.IsNullOrEmpty(tenantDN))
		{
			throw new ArgumentNullException(tenantDN);
		}
		lock (m_syncRoot)
		{
			tenantDN = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId.ToString();
			Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher dispatcher = GetDispatcher(serverConfig);
			if (dispatcher.ProfileChangeBatches.TryGetValue(tenantDN, out profileChangeBatch))
			{
				return true;
			}
			if (dispatcher.ProfileChangeBatches.Count >= MaxBatchesPerDispatcher)
			{
				ULS.SendTraceTag(1083341u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AddTenantBatch: Could not create new batch for Tenant {0}: must flush existing changes.", tenantDN);
				return false;
			}
			profileChangeBatch = new Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch(tenantDN, profileServiceEndPoint, serverConfig);
			dispatcher.ProfileChangeBatches.Add(tenantDN, profileChangeBatch);
			ULS.SendTraceTag(1083342u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AddTenantBatch: Created new batch for Tenant {0}.", tenantDN);
			return true;
		}
	}

	internal static void QueueItemChange(Microsoft.Office.Server.UserProfiles.ADImport.Provisioner item, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, bool isDeleted, out List<Guid> itemIdSuccesses, out Dictionary<Guid, string> itemIdFailures, Stopwatch externalTimeSpent, int loopCount, ProfileTypePropertyManager propManager, out int countAdds, out int countDeletes, out int countUpdates)
	{
		itemIdSuccesses = new List<Guid>();
		itemIdFailures = new Dictionary<Guid, string>();
		countAdds = 0;
		countDeletes = 0;
		countUpdates = 0;
		Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch profileChangeBatch = null;
		string empty = string.Empty;
		ProfileChangeData profileChangeData = null;
		bool flag = false;
		Exception ex = null;
		if (!isDeleted)
		{
			ULS.SendTraceTag(1083343u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "QueueItemChange: Incoming change for item {0} of type {1}.", item.Item.ItemDN, item.Item.ItemType.ToString(CultureInfo.InvariantCulture));
		}
		else
		{
			ULS.SendTraceTag(1083344u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "QueueItemChange: Incoming delete for item {0} of type {1}.", item.Item.ItemDN, item.Item.ItemType.ToString(CultureInfo.InvariantCulture));
		}
		empty = item.Item.TenantDN;
		checked
		{
			if (!AddTenantBatch(empty, string.Empty, item.ServerConfig, out profileChangeBatch) || profileChangeBatch == null)
			{
				List<Guid> itemIdSuccesses2 = null;
				Dictionary<Guid, string> itemIdFailures2 = null;
				int countAdds2 = 0;
				int countDeletes2 = 0;
				int countUpdates2 = 0;
				try
				{
					Flush(item.ServerConfig, item.LdapConnection, adMapping, flushConnections: false, finalizeProfileImport: false, out itemIdSuccesses2, out itemIdFailures2, externalTimeSpent, out countAdds2, out countDeletes2, out countUpdates2);
					countAdds += countAdds2;
					countDeletes += countDeletes2;
					countUpdates += countUpdates2;
					if (itemIdSuccesses2 != null)
					{
						itemIdSuccesses.AddRange(itemIdSuccesses2);
					}
					if (itemIdFailures2 != null)
					{
						foreach (KeyValuePair<Guid, string> item2 in itemIdFailures2)
						{
							itemIdFailures.Add(item2.Key, item2.Value);
						}
					}
				}
				catch (ADImportBatchAbortException ex2)
				{
					ex = ex2;
					if (itemIdSuccesses2 != null)
					{
						foreach (Guid item3 in itemIdSuccesses2)
						{
							itemIdFailures.Add(item3, string.Empty);
						}
					}
					if (itemIdFailures2 != null)
					{
						foreach (KeyValuePair<Guid, string> item4 in itemIdFailures2)
						{
							itemIdFailures.Add(item4.Key, item4.Value);
						}
					}
				}
				ULS.SendTraceTag(1083345u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "QueueItemChange: Recreating new batch for Tenant {0} after Flush.", empty);
				if (!AddTenantBatch(empty, string.Empty, item.ServerConfig, out profileChangeBatch) || profileChangeBatch == null)
				{
					throw new ADImportOverflowException("QueueItemChange: No more memory or too much contention to AddTenantBatch!");
				}
			}
			profileChangeData = GetProfileChangeData(item.ServerConfig, item.LdapConnection, adMapping.PropertyMapping, item.Item, propManager);
			_ = 0;
			if (profileChangeBatch.AddProfileChangeData(item, profileChangeData))
			{
				return;
			}
			List<Guid> itemIdSuccesses3 = null;
			Dictionary<Guid, string> itemIdFailures3 = null;
			int countAdds3 = 0;
			int countDeletes3 = 0;
			int countUpdates3 = 0;
			ULS.SendTraceTag(1083346u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "QueueItemChange: Calling SendCurrentBatch since the batch is full for Tenant {0}.", profileChangeBatch.TenantDN);
			try
			{
				long num = profileChangeBatch.SendCurrentBatch(item.ServerConfig, item.LdapConnection, adMapping, out itemIdSuccesses3, out itemIdFailures3, externalTimeSpent, out countAdds3, out countDeletes3, out countUpdates3);
				countAdds += countAdds3;
				countDeletes += countDeletes3;
				countUpdates += countUpdates3;
				if (itemIdSuccesses3 != null)
				{
					foreach (Guid item5 in itemIdSuccesses3)
					{
						itemIdSuccesses.Add(item5);
					}
				}
				if (itemIdFailures3 != null)
				{
					foreach (KeyValuePair<Guid, string> item6 in itemIdFailures3)
					{
						itemIdFailures.Add(item6.Key, item6.Value);
					}
				}
				ULS.SendTraceTag(1083347u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "QueueItemChange: Recreating new batch with existing importExportId '{0}' for Tenant '{1}' after SendCurrentBatch.", num.ToString(CultureInfo.InvariantCulture), empty);
			}
			catch (ADImportBatchAbortException ex3)
			{
				ex = ex3;
				if (itemIdSuccesses3 != null)
				{
					foreach (Guid item7 in itemIdSuccesses3)
					{
						itemIdFailures.Add(item7, string.Empty);
					}
				}
				if (itemIdFailures3 != null)
				{
					foreach (KeyValuePair<Guid, string> item8 in itemIdFailures3)
					{
						itemIdFailures.Add(item8.Key, item8.Value);
					}
				}
			}
			if (!profileChangeBatch.AddProfileChangeData(item, profileChangeData))
			{
				string text = "QueueItemChange: No more memory or too much contention to AddProfileChangeData for Item '" + item.Item.ItemDN + "' -- will retry in the next scan.";
				ULS.SendTraceTag(1083348u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
				throw new ADImportOverflowException(text);
			}
			if (ex != null)
			{
				throw ex;
			}
		}
	}

	internal static void Flush(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, bool flushConnections, bool finalizeProfileImport, out List<Guid> itemIdSuccesses, out Dictionary<Guid, string> itemIdFailures, Stopwatch externalTimeSpent, out int countAdds, out int countDeletes, out int countUpdates)
	{
		itemIdSuccesses = new List<Guid>();
		itemIdFailures = new Dictionary<Guid, string>();
		countAdds = 0;
		countDeletes = 0;
		countUpdates = 0;
		int num = 0;
		ULS.SendTraceTag(1083349u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Flush: About to EndBatchSeries for all outstanding batches; FlushConnections='{0}'.", flushConnections.ToString(CultureInfo.InvariantCulture));
		checked
		{
			lock (m_syncRoot)
			{
				Exception ex = null;
				Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher dispatcher = GetDispatcher(serverConfig);
				foreach (Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch value in dispatcher.ProfileChangeBatches.Values)
				{
					List<Guid> itemIdSuccesses2 = null;
					Dictionary<Guid, string> itemIdFailures2 = null;
					int countAdds2 = 0;
					int countDeletes2 = 0;
					int countUpdates2 = 0;
					try
					{
						value.EndBatchSeries(serverConfig, ldapConnection, finalizeProfileImport, adMapping, null, out itemIdSuccesses2, out itemIdFailures2, externalTimeSpent, out countAdds2, out countDeletes2, out countUpdates2);
					}
					catch (ADImportBatchAbortException ex2)
					{
						ex = ex2;
					}
					countAdds += countAdds2;
					countDeletes += countDeletes2;
					countUpdates += countUpdates2;
					num++;
					if (itemIdSuccesses2 != null)
					{
						foreach (Guid item in itemIdSuccesses2)
						{
							itemIdSuccesses.Add(item);
						}
					}
					if (itemIdFailures2 == null)
					{
						continue;
					}
					foreach (KeyValuePair<Guid, string> item2 in itemIdFailures2)
					{
						itemIdFailures.Add(item2.Key, item2.Value);
					}
				}
				dispatcher.ProfileChangeBatches.Clear();
				if (flushConnections)
				{
					Microsoft.Office.Server.UserProfiles.ADImport.ProfileChangeBatch.FlushProfileImportExportClients();
				}
				ULS.SendTraceTag(1083350u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Flush: EndBatchSeries called for {0} batches. Successful Items = {1}, Failed Items = {2}.", num, itemIdSuccesses.Count, itemIdFailures.Count);
				if (ex != null)
				{
					throw ex;
				}
			}
		}
	}
}
