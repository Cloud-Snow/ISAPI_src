using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

internal class RoutableContentType
{
	internal const char TokenSeparator = '|';

	private string ctString;

	private string idToken;

	private string localizedNameToken;

	internal string ID => idToken;

	internal string LocalizedName => localizedNameToken;

	private RoutableContentType()
	{
	}

	private RoutableContentType(string localNameString)
	{
		localizedNameToken = localNameString;
	}

	internal RoutableContentType(string localNameString, SPContentTypeId id)
	{
		localizedNameToken = localNameString;
		idToken = id.ToString();
	}

	private RoutableContentType(string localNameString, string idString, string ctString)
	{
		this.ctString = ctString;
		idToken = idString;
		localizedNameToken = localNameString;
	}

	internal RoutableContentType(SPContentType ct)
	{
		if (ct != null)
		{
			idToken = ct.Id.ToString();
			localizedNameToken = ct.Name;
		}
	}

	public override string ToString()
	{
		if (string.IsNullOrEmpty(ID) || string.IsNullOrEmpty(LocalizedName))
		{
			throw new InvalidOperationException();
		}
		if (string.IsNullOrEmpty(ctString))
		{
			ctString = idToken + '|' + localizedNameToken;
		}
		return ctString;
	}

	internal bool Matches(string matchCtString)
	{
		RoutableContentType fromString = GetFromString(matchCtString);
		if (fromString != null)
		{
			if (string.Compare(ID, fromString.ID, StringComparison.OrdinalIgnoreCase) != 0)
			{
				return string.Compare(LocalizedName, fromString.LocalizedName, StringComparison.OrdinalIgnoreCase) == 0;
			}
			return true;
		}
		return string.Compare(LocalizedName, matchCtString, StringComparison.OrdinalIgnoreCase) == 0;
	}

	internal void EnsureIDAndLocalizedName(SPWeb web)
	{
		if (string.IsNullOrEmpty(ID) || string.IsNullOrEmpty(LocalizedName))
		{
			SPContentType matchingContentTypeFromWeb = GetMatchingContentTypeFromWeb(web);
			if (matchingContentTypeFromWeb == null)
			{
				throw new ArgumentException();
			}
			ctString = null;
			idToken = matchingContentTypeFromWeb.Id.ToString();
			localizedNameToken = matchingContentTypeFromWeb.Name;
		}
	}

	internal SPContentType GetMatchingContentTypeFromWeb(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPContentTypeCollection availableContentTypes = web.AvailableContentTypes;
		if (ID != null && availableContentTypes[new SPContentTypeId(ID)] != null)
		{
			return availableContentTypes[new SPContentTypeId(ID)];
		}
		if (!string.IsNullOrEmpty(LocalizedName) && availableContentTypes[LocalizedName] != null)
		{
			return availableContentTypes[LocalizedName];
		}
		return null;
	}

	internal static RoutableContentType GetFromString(string ctString)
	{
		if (!string.IsNullOrEmpty(ctString))
		{
			string[] array = ctString.Split('|');
			if (array.Length == 2)
			{
				return new RoutableContentType(array[1], array[0], ctString);
			}
			if (array.Length == 1)
			{
				return new RoutableContentType(array[0]);
			}
		}
		return null;
	}

	internal static string GetLocalizedName(string ctString)
	{
		RoutableContentType fromString = GetFromString(ctString);
		if (fromString == null)
		{
			return ctString;
		}
		return fromString.LocalizedName;
	}
}
