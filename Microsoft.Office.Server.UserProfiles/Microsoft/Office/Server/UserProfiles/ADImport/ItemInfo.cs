using System;
using System.Collections.Generic;
using System.DirectoryServices.Protocols;
using System.Globalization;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class ItemInfo
{
	internal IDictionary<string, DirectoryAttribute> mappedAttributes = new Dictionary<string, DirectoryAttribute>(StringComparer.OrdinalIgnoreCase);

	internal bool isProfileMultiTenant;

	internal string tenantDN;

	internal string itemDN;

	internal int itemType;

	internal bool isDeleted;

	internal Guid objectGuid;

	internal bool hasLicense;

	internal bool filterOutUserCreation;

	private long usnChanged;

	internal SearchResultEntry entry;

	internal DateTime? LastModified { get; set; }

	internal bool IsProfileMultiTenant
	{
		get
		{
			return isProfileMultiTenant;
		}
		set
		{
			isProfileMultiTenant = value;
		}
	}

	internal string TenantDN
	{
		get
		{
			if (string.IsNullOrEmpty(tenantDN))
			{
				return TenantDNFromItemDN(ItemDN, IsProfileMultiTenant);
			}
			return tenantDN;
		}
		set
		{
			tenantDN = value;
		}
	}

	internal string ItemDN
	{
		get
		{
			if (Entry != null)
			{
				return Entry.DistinguishedName;
			}
			return itemDN;
		}
		set
		{
			itemDN = value;
		}
	}

	internal int ItemType
	{
		get
		{
			return itemType;
		}
		set
		{
			itemType = value;
		}
	}

	internal bool IsDeleted
	{
		get
		{
			return isDeleted;
		}
		set
		{
			isDeleted = value;
		}
	}

	internal Guid ObjectGuid
	{
		get
		{
			return objectGuid;
		}
		set
		{
			objectGuid = value;
		}
	}

	internal bool HasLicense
	{
		get
		{
			return hasLicense;
		}
		set
		{
			hasLicense = value;
		}
	}

	internal bool FilterOutUserCreation
	{
		get
		{
			return filterOutUserCreation;
		}
		set
		{
			filterOutUserCreation = value;
		}
	}

	internal long USNChanged
	{
		get
		{
			if (usnChanged == 0 && entry != null && Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "uSNChanged", out var value, ignoreEmptyValue: true))
			{
				usnChanged = long.Parse(value, CultureInfo.InvariantCulture);
			}
			return usnChanged;
		}
	}

	internal SearchResultEntry Entry => entry;

	internal ItemInfo(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, SearchResultEntry entry, bool isProfileMultiTenant)
	{
		IsProfileMultiTenant = isProfileMultiTenant;
		SetEntry(serverConfig, entry);
	}

	internal ItemInfo(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, bool isProfileMultiTenant)
	{
		IsProfileMultiTenant = isProfileMultiTenant;
		SetEntry(serverConfig, null);
	}

	internal static string TenantDNFromItemDN(string itemDN, bool isProfileMultiTenant)
	{
		if (string.IsNullOrEmpty(itemDN))
		{
			return string.Empty;
		}
		int num = itemDN.IndexOf("OU=", StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			if (isProfileMultiTenant)
			{
				return null;
			}
			return itemDN;
		}
		return itemDN.Substring(num);
	}

	internal void SetEntry(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, SearchResultEntry entry)
	{
		this.entry = entry;
		SetComputedProperties(serverConfig);
	}

	private void SetComputedProperties(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig)
	{
		if (entry == null)
		{
			return;
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "isDeleted", out var value, ignoreEmptyValue: true))
		{
			IsDeleted = bool.Parse(value);
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "lastknownparent", out value, ignoreEmptyValue: true))
		{
			tenantDN = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(value);
		}
		else
		{
			tenantDN = TenantDNFromItemDN(Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.DNFromExtendedDN(entry.DistinguishedName), IsProfileMultiTenant);
		}
		itemType = 0;
		if (entry.Attributes.Contains("objectClass"))
		{
			DirectoryAttribute directoryAttribute = entry.Attributes["objectClass"];
			object[] values = directoryAttribute.GetValues(typeof(string));
			if (values != null)
			{
				string[] array = (string[])values;
				foreach (string a in array)
				{
					if (string.Equals(a, "User", StringComparison.OrdinalIgnoreCase))
					{
						itemType = 1;
						continue;
					}
					if (string.Equals(a, "Group", StringComparison.OrdinalIgnoreCase))
					{
						itemType = 2;
						break;
					}
					if (string.Equals(a, "SPO-ExtranetUserForeignPrincipal", StringComparison.InvariantCultureIgnoreCase) || string.Equals(a, "msOnline-ForeignPrincipal", StringComparison.InvariantCultureIgnoreCase))
					{
						itemType = 4;
						break;
					}
					if ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig != null && ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).IsCrossForest && string.Equals(a, "Contact", StringComparison.OrdinalIgnoreCase))
					{
						itemType = 5;
						break;
					}
				}
			}
			if (itemType == 0)
			{
				throw new ADImportNotSupportedException("ObjectClass for item with DN '" + entry.DistinguishedName + "' is not recognized!");
			}
		}
		itemDN = entry.DistinguishedName;
		objectGuid = Guid.Empty;
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(entry, "objectGuid", out var value2, ignoreEmptyValue: true))
		{
			objectGuid = new Guid(value2);
		}
		if (entry.Attributes.Contains("msOnline-AssignedPlan"))
		{
			HasLicense = true;
		}
		mappedAttributes.Clear();
		SearchResultAttributeCollection attributes = entry.Attributes;
		foreach (string attributeName in attributes.AttributeNames)
		{
			DirectoryAttribute directoryAttribute2 = attributes[attributeName];
			mappedAttributes[directoryAttribute2.Name] = directoryAttribute2;
		}
		if (!ServerApplication.IsSPO)
		{
			return;
		}
		value = string.Empty;
		DateTime result;
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "whenChanged", out value))
		{
			if (DateTime.TryParseExact(value, "yyyyMMddHHmmss.0Z", DateTimeFormatInfo.InvariantInfo, DateTimeStyles.RoundtripKind, out result))
			{
				LastModified = result;
			}
		}
		else if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "whenCreated", out value) && DateTime.TryParseExact(value, "yyyyMMddHHmmss.0Z", DateTimeFormatInfo.InvariantInfo, DateTimeStyles.RoundtripKind, out result))
		{
			LastModified = result;
		}
	}
}
