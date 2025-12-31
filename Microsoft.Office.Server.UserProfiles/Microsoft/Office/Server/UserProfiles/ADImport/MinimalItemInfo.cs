using System;
using System.DirectoryServices.Protocols;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

[Serializable]
public class MinimalItemInfo
{
	public bool IsDeleted { get; set; }

	public Guid ObjectGuid { get; set; }

	public string ItemDN { get; set; }

	public string LastModified { get; set; }

	public bool IsRetryItem { get; set; }

	internal MinimalItemInfo(SearchResultEntry entry)
		: this()
	{
		if (entry == null)
		{
			throw new ArgumentNullException("entry");
		}
		ItemDN = entry.DistinguishedName;
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "isDeleted", out var value, ignoreEmptyValue: true))
		{
			IsDeleted = bool.Parse(value);
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(entry, "objectGuid", out var value2, ignoreEmptyValue: true))
		{
			ObjectGuid = new Guid(value2);
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "whenChanged", out value))
		{
			LastModified = value;
		}
		else if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "whenCreated", out value))
		{
			LastModified = value;
		}
	}

	internal MinimalItemInfo(Guid objectGuid)
		: this()
	{
		ObjectGuid = objectGuid;
		IsRetryItem = true;
	}

	private MinimalItemInfo()
	{
		ObjectGuid = Guid.Empty;
		ItemDN = string.Empty;
		LastModified = string.Empty;
	}
}
