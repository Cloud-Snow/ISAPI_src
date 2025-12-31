using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

internal class Utilities
{
	internal static string CropLongString(string strPropVal, int maxLength)
	{
		string text = "...";
		string text2 = StringResourceManager.GetString(LocStringId.ActivityFeed_CropStringEllipsis_Text);
		if (!string.IsNullOrEmpty(text2))
		{
			text = text2;
		}
		if (strPropVal.Length > maxLength)
		{
			return strPropVal.Substring(0, checked(maxLength - text.Length)) + text;
		}
		return strPropVal;
	}

	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	internal static string ImageToHtml(string uri, string alt, int width, int height)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (string.IsNullOrEmpty(uri))
		{
			throw new ArgumentNullException("uri");
		}
		stringBuilder.Append("<img src='" + SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(uri)));
		stringBuilder.Append("' width='");
		stringBuilder.Append(width.ToString(CultureInfo.InvariantCulture.NumberFormat));
		stringBuilder.Append("px");
		stringBuilder.Append("' height='");
		stringBuilder.Append(height.ToString(CultureInfo.InvariantCulture.NumberFormat));
		stringBuilder.Append("px");
		if (string.IsNullOrEmpty(alt))
		{
			stringBuilder.Append("' alt=''></img>");
		}
		else
		{
			stringBuilder.Append("' alt='" + HttpEncodingUtility.HtmlAttributeEncode(alt) + "'></img>");
		}
		return stringBuilder.ToString();
	}

	internal static string GetFeedCopyright()
	{
		string text = StringResourceManager.GetString(LocStringId.ActivityFeed_FeedCopyright);
		if (string.IsNullOrEmpty(text))
		{
			text = "Copyright (c) Microsoft Corporation.  All rights reserved.";
		}
		return text;
	}

	internal static string GetFeedTitle()
	{
		string text = StringResourceManager.GetString(LocStringId.ActivityFeed_FeedTitle);
		if (string.IsNullOrEmpty(text))
		{
			text = "ActivityFeed";
		}
		return text;
	}

	internal static string GetResourceString(string resourceFile, string resourceKey, uint language)
	{
		string source = "$Resources:{ResourceKeyPlaceholder_FileName},{ResourceKeyPlaceholder_KeyName};".Replace("{ResourceKeyPlaceholder_FileName}", resourceFile).Replace("{ResourceKeyPlaceholder_KeyName}", resourceKey);
		string localizedString = SPUtility.GetLocalizedString(source, "OsrvCore", language);
		if (localizedString.StartsWith("$Resources:", StringComparison.OrdinalIgnoreCase))
		{
			return string.Empty;
		}
		return localizedString;
	}
}
