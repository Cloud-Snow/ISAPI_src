using System;
using System.Globalization;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal static class WebPartTitleTranslator
{
	internal static void TranslateTitle(WebPart webPart)
	{
		checked
		{
			if (!string.IsNullOrEmpty(webPart.Title) && webPart.Title.StartsWith("$Resources:", StringComparison.Ordinal))
			{
				webPart.Title = SPUtility.GetLocalizedString(webPart.Title, null, (uint)CultureInfo.CurrentUICulture.LCID);
			}
			if (!string.IsNullOrEmpty(webPart.Description) && webPart.Description.StartsWith("$Resources:", StringComparison.Ordinal))
			{
				webPart.Description = SPUtility.GetLocalizedString(webPart.Description, null, (uint)CultureInfo.CurrentUICulture.LCID);
			}
		}
	}
}
