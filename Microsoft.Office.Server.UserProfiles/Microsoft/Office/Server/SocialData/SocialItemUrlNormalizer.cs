using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.SocialData;

internal static class SocialItemUrlNormalizer
{
	private const string FLD_PageURL = "SocialData$NormalizedPageURL";

	public static Uri GetPageRawUri(HttpContext context)
	{
		if (context == null)
		{
			return null;
		}
		string rawUrl = context.Request.RawUrl;
		string relativeUri = ((!string.IsNullOrEmpty(rawUrl)) ? rawUrl : string.Empty);
		return new Uri(SPAlternateUrl.ContextUri, relativeUri);
	}

	public static void SetPageUri(Page page, Uri uri, HttpContext context)
	{
		SetUriToCache(page, uri, context);
	}

	public static Uri GetPageUri(HttpContext context)
	{
		return GetNormalizedPageUrl(SPAlternateUrl.ContextUri, context);
	}

	public static Uri GetPageUri(Uri uri, HttpContext context)
	{
		return GetNormalizedPageUrl(uri, context);
	}

	private static Uri GetNormalizedPageUrl(Uri sourceUri, HttpContext context)
	{
		Uri uri = null;
		IDictionary<string, string> query = BuildQuery(sourceUri);
		if (context != null)
		{
			string text = context.Items["SocialData$NormalizedPageURL"] as string;
			if (!string.IsNullOrEmpty(text))
			{
				return new Uri(text);
			}
		}
		string text2 = null;
		if (-1 != sourceUri.AbsoluteUri.IndexOf("SocialDataFrame.aspx", StringComparison.OrdinalIgnoreCase))
		{
			text2 = GetQueryValue(query, "Url");
			if (!string.IsNullOrEmpty(text2))
			{
				uri = FixupPageUrl(new Uri(text2));
			}
			else
			{
				string queryValue = GetQueryValue(query, "listid");
				string queryValue2 = GetQueryValue(query, "id");
				Microsoft.Office.Server.SocialData.SocialListItemHandler socialListItemHandler = new Microsoft.Office.Server.SocialData.SocialListItemHandler(queryValue, queryValue2);
				if (socialListItemHandler.IsItemAvailable)
				{
					uri = FixupPageUrl(socialListItemHandler.ItemUrl);
				}
			}
		}
		else if (-1 != sourceUri.AbsoluteUri.IndexOf("xlviewer.aspx", StringComparison.OrdinalIgnoreCase))
		{
			string queryValue3 = GetQueryValue(query, "list");
			string queryValue4 = GetQueryValue(query, "id");
			Microsoft.Office.Server.SocialData.SocialListItemHandler socialListItemHandler2 = new Microsoft.Office.Server.SocialData.SocialListItemHandler(queryValue3, queryValue4);
			if (socialListItemHandler2.IsItemAvailable)
			{
				uri = socialListItemHandler2.ItemUrl;
			}
		}
		else if (-1 != sourceUri.AbsoluteUri.IndexOf("WordViewer.aspx", StringComparison.OrdinalIgnoreCase) || -1 != sourceUri.AbsoluteUri.IndexOf("WordEditor.aspx", StringComparison.OrdinalIgnoreCase))
		{
			text2 = GetQueryValue(query, "id");
			if (!string.IsNullOrEmpty(text2))
			{
				uri = BuildUrl(sourceUri, text2);
			}
		}
		else if (-1 != sourceUri.AbsoluteUri.IndexOf("PowerPoint.aspx", StringComparison.OrdinalIgnoreCase))
		{
			text2 = GetQueryValue(query, "PresentationId");
			if (!string.IsNullOrEmpty(text2))
			{
				uri = BuildUrl(sourceUri, text2);
			}
		}
		else if (-1 != sourceUri.AbsoluteUri.IndexOf("OneNote.aspx", StringComparison.OrdinalIgnoreCase))
		{
			text2 = GetQueryValue(query, "id");
			if (!string.IsNullOrEmpty(text2))
			{
				uri = BuildUrl(sourceUri, text2);
			}
		}
		else if (-1 != sourceUri.AbsoluteUri.IndexOf("VisioWebAccess.aspx", StringComparison.OrdinalIgnoreCase))
		{
			string queryValue5 = GetQueryValue(query, "listguid");
			string queryValue6 = GetQueryValue(query, "itemid");
			Microsoft.Office.Server.SocialData.SocialListItemHandler socialListItemHandler3 = new Microsoft.Office.Server.SocialData.SocialListItemHandler(queryValue5, queryValue6);
			if (socialListItemHandler3.IsItemAvailable)
			{
				uri = socialListItemHandler3.ItemUrl;
			}
		}
		if (null == uri)
		{
			Uri url = PageUrlNormalization.GetUrl(sourceUri, PageUrlNormalizationOption.Default);
			uri = FixupPageUrl(url);
		}
		if (null != uri && context != null)
		{
			context.Items["SocialData$NormalizedPageURL"] = uri.AbsoluteUri;
		}
		return uri;
	}

	private static IDictionary<string, string> BuildQuery(Uri uri)
	{
		string[] array = uri.Query.Split(new char[2] { '?', '&' }, StringSplitOptions.RemoveEmptyEntries);
		IDictionary<string, string> dictionary = new Dictionary<string, string>();
		string[] array2 = array;
		foreach (string text in array2)
		{
			string[] array3 = text.Split('=');
			if (array3.Length == 2)
			{
				string key = SPHttpUtility.UrlKeyValueDecode(array3[0]);
				if (!dictionary.ContainsKey(key))
				{
					string value = SPHttpUtility.UrlKeyValueDecode(array3[1]);
					dictionary.Add(key, value);
				}
			}
		}
		return dictionary;
	}

	private static string GetQueryValue(IDictionary<string, string> query, string key)
	{
		if (query.ContainsKey(key))
		{
			return query[key];
		}
		return string.Empty;
	}

	private static Uri BuildUrl(Uri baseUri, string relativePath)
	{
		int num = baseUri.AbsoluteUri.IndexOf(baseUri.AbsolutePath, StringComparison.OrdinalIgnoreCase);
		if (num == -1)
		{
			return null;
		}
		string text = baseUri.AbsoluteUri.Substring(0, num);
		return new Uri(text + relativePath);
	}

	private static void SetUriToCache(Page page, Uri uri, HttpContext context)
	{
		if (!(uri == null) && context != null)
		{
			context.Items["SocialData$NormalizedPageURL"] = uri.AbsoluteUri;
			if (page != null)
			{
				string key = "_normalizedPageUrlForSocialItem";
				string script = string.Format(CultureInfo.InvariantCulture, "var {0} = '{1}';", new object[2]
				{
					"_normalizedPageUrlForSocialItem",
					SPHttpUtility.EcmaScriptStringLiteralEncode(uri.AbsoluteUri)
				});
				SPPageContentManager.RegisterClientScriptBlock(page, typeof(Microsoft.Office.Server.SocialData.SocialItemUrlNormalizer), key, script);
			}
		}
	}

	private static Uri FixupPageUrl(Uri url)
	{
		if (url == null)
		{
			return url;
		}
		string strWelcomePage = string.Empty;
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(url.AbsoluteUri);
				using SPWeb sPWeb = sPSite.OpenWeb();
				strWelcomePage = sPWeb.RootFolder.WelcomePage;
				if (!string.IsNullOrEmpty(strWelcomePage))
				{
					strWelcomePage = SPHttpUtility.UrlPathDecode(strWelcomePage, allowHashParameter: false);
					strWelcomePage = SPHttpUtility.UrlPathEncode(strWelcomePage, allowHashParameter: false, encodeUnicodeCharacters: true);
				}
			});
		}
		catch
		{
		}
		if (!string.IsNullOrEmpty(strWelcomePage))
		{
			string absoluteUri = url.AbsoluteUri;
			int num = absoluteUri.LastIndexOf(strWelcomePage, StringComparison.OrdinalIgnoreCase);
			if (num != -1)
			{
				url = new Uri(absoluteUri.Remove(num));
			}
		}
		return url;
	}
}
