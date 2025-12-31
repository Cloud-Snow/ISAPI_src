using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class HtmlEditorInternal
{
	public const string ReusableFragmentCommonToken = "__publishingReusableFragment";

	[Obsolete("Internal use only.")]
	public const string ReusableFragmentStorageIdSectionPrefix = "<div id=\"__publishingReusableFragmentIdSection\">";

	[Obsolete("Internal use only.")]
	public const string ReusableFragmentStorageIdSectionSuffix = "</div>";

	[Obsolete("Internal use only.")]
	public const string ReusableFragmentStorageIdPrefix = "<a href=\"";

	[Obsolete("Internal use only.")]
	public const string ReusableFragmentStorageIdSuffix = "\">a</a>";

	[Obsolete("Internal use only.")]
	public const string ReusableFragmentStoragePlaceholder = "<span id=\"__publishingReusableFragment\"></span>";

	public const string ReusableFragmentViewPrefix = "<span class=\"ms-rtestate-read  ms-reusableTextView\" contentEditable=\"false\" id=\"__publishingReusableFragment\" fragmentid=\"";

	public const string ReusableFragmentViewMidfix = "\" >";

	public const string ReusableFragmentViewSuffix = "</span>";

	internal static Regex ReusableFragmentStorageIdSectionPrefixRegex = new Regex("<div id=[\\\"']?__publishingReusableFragmentIdSection[\\\"']?>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

	internal static Regex ReusableFragmentStorageIdSectionSuffixRegex = new Regex("</div>", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	internal static Regex ReusableFragmentStorageIdRegex = new Regex("<a href=(?:\\\"([^\\\"]*)\\\"|'([^']*)'|([^\\\"'>]*))>a</a>", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	internal static Regex ReusableFragmentStoragePlaceholderRegex = new Regex("<span id=[\\\"']?__publishingReusableFragment[\\\"']?></span>", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private HtmlEditorInternal()
	{
	}

	public static SPField GetReusableTextField(SPListItem item)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		CommonUtilities.ConfirmNotNull(item.ContentType, "item.ContentType");
		SPContentTypeId id = item.ContentType.Id;
		CommonUtilities.ConfirmNotNull(item.Fields, "item.Fields");
		if (ContentTypeId.ReusableText.IsParentOf(id))
		{
			return item.Fields.GetField("ReusableText");
		}
		if (ContentTypeId.ReusableHtml.IsParentOf(id))
		{
			return item.Fields.GetField("ReusableHtml");
		}
		return null;
	}

	internal static string GetReusableTextFieldTitle(ICachedListItem cachedItem)
	{
		CommonUtilities.ConfirmNotNull(cachedItem, "cachedItem");
		return cachedItem[SPBuiltInFieldId.Title]?.ToString();
	}

	internal static string GetReusableTextFieldAutomaticUpdate(ICachedListItem cachedItem)
	{
		CommonUtilities.ConfirmNotNull(cachedItem, "cachedItem");
		return cachedItem["AutomaticUpdate"]?.ToString();
	}

	internal static string GetReusableTextFieldValue(ICachedListItem cachedItem)
	{
		CommonUtilities.ConfirmNotNull(cachedItem, "cachedItem");
		SPContentTypeId id = new SPContentTypeId(cachedItem["ContentTypeId"].ToString());
		if (ContentTypeId.ReusableText.IsParentOf(id))
		{
			object obj = cachedItem["ReusableText"];
			if (obj != null)
			{
				return SPEncode.HtmlEncode(obj.ToString());
			}
		}
		if (ContentTypeId.ReusableHtml.IsParentOf(id))
		{
			object obj2 = cachedItem["ReusableHtml"];
			if (obj2 != null)
			{
				return obj2.ToString();
			}
		}
		return null;
	}

	public static string GetReusableTextContent(object value)
	{
		SPListItem sPListItem = value as SPListItem;
		if (sPListItem == null && value is SPDataSourceViewResultItem sPDataSourceViewResultItem)
		{
			sPListItem = sPDataSourceViewResultItem.ResultItem as SPListItem;
		}
		return GetReusableTextContent(sPListItem);
	}

	public static string GetReusableTextContent(SPListItem listItem)
	{
		if (listItem == null)
		{
			throw new ArgumentNullException("listItem");
		}
		SPField reusableTextField = GetReusableTextField(listItem);
		if (reusableTextField == null)
		{
			return string.Empty;
		}
		return listItem.GetFormattedValue(reusableTextField.InternalName);
	}

	public static string GetReusableTextContentInViewFormat(object value)
	{
		SPListItem sPListItem = value as SPListItem;
		if (sPListItem == null && value is SPDataSourceViewResultItem sPDataSourceViewResultItem)
		{
			sPListItem = sPDataSourceViewResultItem.ResultItem as SPListItem;
		}
		return GetReusableTextContentInViewFormat(sPListItem);
	}

	public static string GetReusableTextContentInViewFormat(SPListItem listItem)
	{
		if (listItem == null)
		{
			return string.Empty;
		}
		string text = null;
		try
		{
			bool flag = false;
			object obj = listItem["AutomaticUpdate"];
			if (obj != null)
			{
				flag = (bool)obj;
			}
			string reusableTextContent = GetReusableTextContent(listItem);
			if (flag)
			{
				return ConvertFragmentContentsToViewFormat(SPContext.Current.Site.MakeFullUrl(listItem.Url), reusableTextContent);
			}
			return reusableTextContent;
		}
		catch (ArgumentException)
		{
			return string.Empty;
		}
		catch (SPException)
		{
			return string.Empty;
		}
	}

	public static string ConvertFragmentContentsToViewFormat(string fragmentId, string fragmentHtml)
	{
		return "<span class=\"ms-rtestate-read  ms-reusableTextView\" contentEditable=\"false\" id=\"__publishingReusableFragment\" fragmentid=\"" + SPEncode.HtmlEncode(fragmentId) + "\" >" + fragmentHtml + "</span>";
	}

	public static string ConvertStorageFormatToViewFormat(string storageHtml)
	{
		bool canCacheResults = false;
		return ConvertStorageFormatToViewFormat(storageHtml, out canCacheResults);
	}

	public static string ConvertStorageFormatToViewFormat(string storageHtml, out bool canCacheResults)
	{
		canCacheResults = true;
		CommonUtilities.ConfirmNotNull(storageHtml, "storageHtml");
		GetStorageIdSectionIndexes(storageHtml, out var storageIdSectionIndex, out var storageIdSectionSuffixIndex);
		if (storageIdSectionIndex < 0 || storageIdSectionSuffixIndex < 0)
		{
			return storageHtml;
		}
		List<string> list = new List<string>();
		Match match = ReusableFragmentStorageIdRegex.Match(storageHtml, storageIdSectionIndex);
		while (match.Success && match.Index < storageIdSectionSuffixIndex)
		{
			list.Add(match.Groups[1].Value);
			match = match.NextMatch();
		}
		StringBuilder stringBuilder = new StringBuilder(storageHtml.Length);
		int num = storageIdSectionSuffixIndex;
		int num2 = 0;
		Match match2 = ReusableFragmentStoragePlaceholderRegex.Match(storageHtml, storageIdSectionSuffixIndex);
		checked
		{
			while (match2.Success)
			{
				stringBuilder.Append(storageHtml.Substring(num, match2.Index - num));
				if (num2 == list.Count)
				{
					ULSEvent.eventCmsReusableContentMalformedHeader_s.Send(Resources.GetString("ReusableTextExtraPlaceholdersFoundInBody"));
					return storageHtml;
				}
				string text = Uri.UnescapeDataString(list[num2]);
				num2++;
				if (text.IndexOf(':') >= 0)
				{
					text = ServerRelativeUrlFromFullUrl(text);
				}
				string text2 = null;
				ICacheManager manager = CacheManagerFactory.GetManager(SPContext.Current.Site);
				ICachedListItem cachedListItem = manager.ObjectFactory.CreateListItemFromUrl(text, SPContext.Current.Web);
				if (cachedListItem != null)
				{
					canCacheResults = !cachedListItem.HasMinorVersion;
					if (cachedListItem.UserHasRights(SPContext.Current.Web, SPBasePermissions.ViewListItems))
					{
						try
						{
							text2 = GetReusableTextFieldValue(cachedListItem);
						}
						catch (KeyNotFoundException)
						{
							text2 = null;
						}
					}
				}
				if (text2 != null)
				{
					stringBuilder.Append(ConvertFragmentContentsToViewFormat(text, text2));
				}
				num = match2.Index + match2.Length;
				match2 = match2.NextMatch();
			}
			stringBuilder.Append(storageHtml.Substring(num));
			if (num2 == list.Count - 1)
			{
				ULSEvent.eventCmsReusableContentMalformedHeader_s.Send(Resources.GetString("ReusableTextNotEnoughPlaceholdersFoundInBody"));
			}
			return stringBuilder.ToString();
		}
	}

	internal static void GetStorageIdSectionIndexes(string storageHtml, out int storageIdSectionIndex, out int storageIdSectionSuffixIndex)
	{
		CommonUtilities.ConfirmNotNull(storageHtml, "storageHtml");
		storageIdSectionSuffixIndex = -1;
		int length = Math.Min(storageHtml.Length, 100);
		Match match = ReusableFragmentStorageIdSectionPrefixRegex.Match(storageHtml, 0, length);
		checked
		{
			storageIdSectionIndex = (match.Success ? (match.Index + match.Length) : (-1));
			if (storageIdSectionIndex >= 0)
			{
				Match match2 = ReusableFragmentStorageIdSectionSuffixRegex.Match(storageHtml, storageIdSectionIndex);
				storageIdSectionSuffixIndex = (match2.Success ? (match2.Index + match2.Length) : (-1));
				if (storageIdSectionSuffixIndex < 0)
				{
					ULSEvent.eventCmsReusableContentMalformedHeader_s.Send(Resources.GetString("ReusableTextIdSectionPrefixWithoutSuffix"));
				}
			}
		}
	}

	private static string ServerRelativeUrlFromFullUrl(string url)
	{
		Uri uri = new Uri(url);
		return Uri.UnescapeDataString(uri.AbsolutePath);
	}
}
