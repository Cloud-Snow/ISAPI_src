using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.WebControls.UserProfileHelper;

internal class PersonalSpaceGlobal
{
	internal static string GetSafePublicSiteRedirect(UserProfile userProfile)
	{
		if (userProfile == null)
		{
			return null;
		}
		string text = (string)userProfile["PublicSiteRedirect"].Value;
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		try
		{
			Uri uri = new Uri(ServerApplication.GetMappedUrl(ServerApplication.GetCanonicalUrl(text)));
			return uri.AbsoluteUri;
		}
		catch
		{
			return null;
		}
	}

	internal static bool IsTrustedPersonalSiteLocation(string strUrl)
	{
		GlobalPersonalSitesListSyncedListLoader globalPersonalSitesListSyncedListLoader = GlobalPersonalSitesListSyncedListLoader.Get(SPServiceContext.Current);
		if (globalPersonalSitesListSyncedListLoader.Items.Count == 0)
		{
			return false;
		}
		SPAlternateUrlCollectionManager alternateUrlCollections = SPFarm.Local.AlternateUrlCollections;
		strUrl = alternateUrlCollections.DeserializeUrlFromStorage(strUrl, SPUrlZone.Default);
		foreach (ServerLink item in globalPersonalSitesListSyncedListLoader.Items)
		{
			string value = alternateUrlCollections.DeserializeUrlFromStorage(item.Url, SPUrlZone.Default);
			if (strUrl.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0)
			{
				return true;
			}
		}
		return false;
	}

	internal static string EnsureTrailingSlash(string strUrl)
	{
		return UrlUtility.EnsureTrailingSlash(strUrl);
	}

	internal static string EnsureNoTrailingSlash(string strUrl)
	{
		return UrlUtility.EnsureNoTrailingSlash(strUrl);
	}

	internal static string[] SplitUrlProperty(object urlValue)
	{
		if (!(urlValue is string { Length: not 0 } text))
		{
			return null;
		}
		int num = text.IndexOf(',');
		string text2 = text.Substring(0, num).Trim();
		string text3 = text.Substring(checked(num + 1)).Trim();
		try
		{
			text2 = ServerApplication.GetMappedUrl(ServerApplication.GetCanonicalUrl(text2));
		}
		catch (UriFormatException)
		{
			ULS.SendTraceTag(1869375593u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Encountered an invalid Url: {0} (original value = {1}).", text2, urlValue);
		}
		return new string[2] { text3, text2 };
	}

	internal static string AppendQueryParam(string url, string param, string value)
	{
		Uri uri = new Uri(url);
		if (uri.Query != null && uri.Query.Length > 0)
		{
			return url + "&" + SPHttpUtility.UrlKeyValueEncode(param, value);
		}
		return url + "?" + SPHttpUtility.UrlKeyValueEncode(param, value);
	}

	internal static string EmbedLTR(string value)
	{
		return '\u202a' + value + '\u202c';
	}
}
