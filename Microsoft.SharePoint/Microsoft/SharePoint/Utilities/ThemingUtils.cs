using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.UI;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Utilities;

internal static class ThemingUtils
{
	private const long MAXIMUM_FILESIZE_CSS = 1048576L;

	private const long MAXIMUM_FILESIZE_IMAGE = 524288L;

	private const long MAXIMUM_FILESIZE_GENERAL = 262144L;

	internal const long MAXIMUM_FILESIZE_BACKGROUNDIMAGE = 153600L;

	internal const string ImagePickerTempFolderListRelativeUrl = "Images";

	internal const string KEY_PreviewThemedCssFolderUrl = "DesignPreviewThemedCssFolderUrl";

	internal const string KEY_PreviewLayoutUrl = "DesignPreviewLayoutUrl";

	internal const string SharePointNamespace = "http://schemas.microsoft.com/sharepoint/";

	internal const string ThemeOverrideKey = "ThemeOverride";

	internal const string ThemeOverrideNone = "none";

	internal const SPBasePermissions DesignRightsRequired = SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.ApplyThemeAndBorder | SPBasePermissions.ApplyStyleSheets;

	private static readonly Dictionary<string, string> ThemedExtensionMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
	{
		{ "css", "themedcss" },
		{ "bmp", "themedbmp" },
		{ "jpg", "themedjpg" },
		{ "jpeg", "themedjpg" },
		{ "png", "themedpng" },
		{ "gif", "themedgif" }
	};

	internal static bool UseClientSideTheming => IsFlightedFeatureEnabled(ExpFeatureId.ClientSideTheming);

	internal static bool UseClientSideThemingWithoutProcessingFiles
	{
		get
		{
			if (UseClientSideTheming)
			{
				return IsFlightedFeatureEnabled(ExpFeatureId.ClientSideThemingLessDB);
			}
			return false;
		}
	}

	internal static bool DetectMissingThemedCss
	{
		get
		{
			if (IsFlightedFeatureEnabled(ExpFeatureId.ClientSideThemingLessDB))
			{
				return !IsFlightedFeatureEnabled(ExpFeatureId.ClientSideTheming);
			}
			return false;
		}
	}

	internal static string MaybeUpdateFileNameForThemedExtension(string fileName)
	{
		if (!SPUtility.IsCompatibilityLevel15Up)
		{
			return fileName;
		}
		string text = null;
		try
		{
			text = Path.GetExtension(fileName);
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(2131208u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Couldn't get extension for file {0} due to invalid characters in the file name. File will be generated using its normal extension.", fileName);
		}
		if (!string.IsNullOrEmpty(text))
		{
			text = text.TrimStart('.');
			if (ThemedExtensionMap.ContainsKey(text))
			{
				return Path.ChangeExtension(fileName, ThemedExtensionMap[text]);
			}
		}
		return fileName;
	}

	internal static bool ValidateFileSize(long size, ThemingFileType type, string filename, bool throwException)
	{
		if (type == ThemingFileType.BackgroundImage)
		{
			switch (SPUtility.GetUrlLeafExtension(filename)?.ToUpperInvariant())
			{
			case "JPG":
			case "JPEG":
			case "BMP":
			case "THEMEDJPG":
			case "THEMEDBMP":
				return true;
			}
		}
		long num = 262144L;
		switch (type)
		{
		case ThemingFileType.CSSFile:
			num = 1048576L;
			break;
		case ThemingFileType.Image:
			num = 524288L;
			break;
		case ThemingFileType.BackgroundImage:
			num = 153600L;
			break;
		}
		if (size > num)
		{
			string text = SPResource.GetString(CultureInfo.CurrentUICulture, "ThemableFileMaximumSizeExceeded", filename, num);
			ULS.SendTraceTag(1681485616u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text);
			if (throwException)
			{
				throw new SPException(text);
			}
			return false;
		}
		return true;
	}

	internal static string GetDesignDataUrlScript(SPWeb web, StateBag overrideThemesProperties)
	{
		SPList catalog = web.GetCatalog(SPListTemplateType.DesignCatalog);
		SPList catalog2 = web.GetCatalog(SPListTemplateType.MasterPageCatalog);
		SPList catalog3 = web.Site.GetCatalog(SPListTemplateType.ThemeCatalog);
		int num = GenerateHashCode(catalog, catalog2, catalog3);
		int lCID = Thread.CurrentThread.CurrentUICulture.LCID;
		string urlToEncode = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "designdata.ashx"));
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "?hashcode={0}&lcid={1}", new object[2] { num, lCID });
		object obj = overrideThemesProperties["__OverrideThemesLocation"];
		string text = overrideThemesProperties["__NewThemesLocation"] as string;
		if (obj != null && text != null && (bool)obj && !string.IsNullOrEmpty(text))
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "&{0}={1}&{2}={3}", "__OverrideThemesLocation", (bool)obj, "__NewThemesLocation", SPHttpUtility.UrlKeyValueEncode(text));
		}
		return "\r\n                function GetDesignDataHashUrl()\r\n                {\r\n                    return '" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true)) + stringBuilder.ToString() + "';\r\n                }\r\n            ";
	}

	private static int GenerateHashCode(SPList list1, SPList list2, SPList list3)
	{
		DateTime dateTime = list1?.LastItemModifiedDate ?? DateTime.MinValue;
		DateTime dateTime2 = list2?.LastItemModifiedDate ?? DateTime.MinValue;
		DateTime dateTime3 = list3?.LastItemModifiedDate ?? DateTime.MinValue;
		DateTime dateTime4 = ((DateTime.Compare(dateTime, dateTime2) > 0) ? dateTime : dateTime2);
		return ((DateTime.Compare(dateTime4, dateTime3) > 0) ? dateTime4 : dateTime3).GetHashCode();
	}

	internal static void HideRibbonForPage(Page page)
	{
		SPRibbon current = SPRibbon.GetCurrent(page);
		if (current != null)
		{
			current.CommandUIVisible = false;
		}
	}

	internal static Stream OpenImage(string imageUrl, SPFolder themeOutputFolder, ThemingFileType type)
	{
		if (imageUrl == null)
		{
			throw new ArgumentNullException("imageUrl");
		}
		if (type == ThemingFileType.CSSFile)
		{
			throw new ArgumentException("ThemingFileType.CSSFile is not a valid type for this method.", "type");
		}
		string text = "/" + SPUtility.ContextLayoutsFolder + "/";
		if (imageUrl.StartsWith(text, StringComparison.OrdinalIgnoreCase))
		{
			string text2 = null;
			string contextImagesRoot = SPUtility.ContextImagesRoot;
			if (imageUrl.StartsWith(contextImagesRoot, StringComparison.OrdinalIgnoreCase))
			{
				text2 = SPUtility.GetCurrentGenericSetupPath(Path.Combine("template\\images", imageUrl.Substring(contextImagesRoot.Length).Replace('/', '\\')));
			}
			else
			{
				string localizedContextImagesRoot = SPUtility.LocalizedContextImagesRoot;
				text2 = ((!imageUrl.StartsWith(localizedContextImagesRoot, StringComparison.OrdinalIgnoreCase)) ? SPUtility.GetCurrentGenericSetupPath(Path.Combine("Template\\layouts", imageUrl.Substring(text.Length).Replace('/', '\\'))) : SPUtility.GetCurrentGenericSetupPath(Path.Combine(ThmxTheme.LayoutsLocalizedImagesPath, imageUrl.Substring(localizedContextImagesRoot.Length).Replace('/', '\\'))));
			}
			if (!string.IsNullOrEmpty(text2))
			{
				FileInfo fileInfo = new FileInfo(text2);
				ValidateFileSize(fileInfo.Length, type, text2, throwException: true);
				return File.Open(text2, FileMode.Open, FileAccess.Read, FileShare.Read);
			}
		}
		else
		{
			if (themeOutputFolder == null)
			{
				throw new ArgumentNullException("themeOutputFolder");
			}
			SPFile file = themeOutputFolder.ParentWeb.Site.RootWeb.GetFile(imageUrl);
			if (!file.Exists)
			{
				imageUrl = SPHttpUtility.UrlPathDecode(imageUrl, allowHashParameter: true);
				using SPWeb sPWeb = themeOutputFolder.ParentWeb.Site.OpenWeb(imageUrl, requireExactUrl: false);
				file = sPWeb.GetFile(imageUrl);
			}
			if (file != null && file.Exists)
			{
				ValidateFileSize(file.Length, type, imageUrl, throwException: true);
				return file.OpenBinaryStream();
			}
		}
		return null;
	}

	private static bool IsFlightedFeatureEnabled(ExpFeatureId featureId)
	{
		bool result = false;
		if (SPContext.Current != null && SPUtility.IsCompatibilityLevel15Up && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, featureId))
		{
			result = true;
		}
		return result;
	}
}
