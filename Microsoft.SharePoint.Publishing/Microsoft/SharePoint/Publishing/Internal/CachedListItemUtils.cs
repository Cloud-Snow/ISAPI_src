using System;
using Microsoft.SharePoint.Publishing.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal;

internal static class CachedListItemUtils
{
	internal const string SPListItemUIVersionString = "_UIVersion";

	internal const int SPListItemMaxMinorVersion = 512;

	internal static DateTime GetDateTime(SPListItem item, Guid fieldId)
	{
		DateTime dateTime = DateTime.MinValue;
		object obj = item[fieldId];
		if (obj != null)
		{
			try
			{
				dateTime = (DateTime)obj;
				if (!item.ListItems.SourceQuery.DatesInUtc)
				{
					dateTime = ConsoleUtilities.CorrectDate(dateTime);
				}
			}
			catch (InvalidCastException)
			{
			}
		}
		return dateTime;
	}

	public static string GetItemId(PublishingPage page)
	{
		if (page == null)
		{
			return string.Empty;
		}
		return GetItemId(page.ListItem);
	}

	public static string GetItemId(SPListItem item)
	{
		return GetItemUrl(item).ToUpperInvariant();
	}

	public static string GetItemUrl(SPListItem item)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		string text = item.ParentList.ParentWeb.ServerRelativeUrl;
		if (!text.EndsWith("/", StringComparison.Ordinal))
		{
			text += "/";
		}
		return text + item.Url;
	}

	public static object GetValueAsEnum(ICachedListItem cachedListItem, Guid fieldIndex, Type enumType, object defaultValue)
	{
		if (cachedListItem != null)
		{
			return cachedListItem.GetValueAsEnum(fieldIndex, enumType, defaultValue);
		}
		return defaultValue;
	}
}
