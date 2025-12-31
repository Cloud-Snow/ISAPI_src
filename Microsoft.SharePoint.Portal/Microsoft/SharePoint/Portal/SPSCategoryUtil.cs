using System;
using System.Data;
using System.Globalization;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.SiteData;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

internal class SPSCategoryUtil
{
	private const string ListUrlPrefix = "/Lists/";

	private const string DocLibUrlPrefix = "/";

	private static readonly char[] Slash = new char[1] { '/' };

	private static readonly char[] Dot = new char[1] { '.' };

	public static void EnsureFilePublished(SPFile file, SPModerationStatusType status)
	{
		if (file.CheckOutType != SPFile.SPCheckOutType.None)
		{
			ULS.SendTraceTag(946288248u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Checking file in: {0}", file.Url);
			file.CheckIn("");
		}
		if (!file.InDocumentLibrary)
		{
			return;
		}
		SPList parentList = GetParentList(file.Item);
		if (parentList == null)
		{
			return;
		}
		if (parentList.EnableMinorVersions && file.MinorVersion != 0)
		{
			ULS.SendTraceTag(946288249u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Publishing file: {0}", file.Url);
			file.Publish("");
		}
		if (status != SPModerationStatusType.Approved && !parentList.EnableModeration)
		{
			ULS.SendTraceTag(947352369u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Requested status is {0}, however the parent list does not have moderation turned on.  Turning it on now...", status.ToString());
			parentList.EnableModeration = true;
			parentList.Update();
		}
		if (!parentList.EnableModeration)
		{
			return;
		}
		SPModerationInformation moderationInformation = file.Item.ModerationInformation;
		if (moderationInformation != null && moderationInformation.Status != status)
		{
			if (status == SPModerationStatusType.Scheduled)
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(file.ParentFolder.ParentWeb);
				PublishingPage publishingPage = publishingWeb.GetPublishingPages()[file.Item.UniqueId];
				ULS.SendTraceTag(946288250u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Scheduling file for appearance/expiration: {0}", file.Url);
				publishingPage.Schedule();
			}
			else
			{
				ULS.SendTraceTag(946288432u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Setting list item status to: {0}", status);
				moderationInformation.Status = status;
				file.Item.Update();
			}
		}
	}

	public static void EnsureFilePublished(SPFile file)
	{
		EnsureFilePublished(file, SPModerationStatusType.Approved);
	}

	public static void EnsureFileCheckedOut(SPFile file, SPUser currentUser)
	{
		SPList parentList = GetParentList(file.Item);
		if (parentList != null && parentList.ForceCheckout)
		{
			SPUser checkedOutByUser = file.CheckedOutByUser;
			if (currentUser == null || checkedOutByUser == null || checkedOutByUser.ID != currentUser.ID)
			{
				ULS.SendTraceTag(946288433u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Checking file out: {0}", file.Url);
				file.CheckOut();
			}
		}
	}

	private static SPList GetParentList(SPListItem item)
	{
		try
		{
			return item.ParentList;
		}
		catch (SPException ex)
		{
			if (ex.ErrorCode == -2146232832)
			{
				return null;
			}
			throw;
		}
	}

	public static DataTable GetV2ListItemCrossWeb(string filterColumn, string filterValue, SPSite site)
	{
		SPSiteDataQuery sPSiteDataQuery = new SPSiteDataQuery();
		sPSiteDataQuery.Webs = "<Webs Scope=\"Recursive\"/>";
		sPSiteDataQuery.Lists = "<Lists ServerTemplate=\"103\"><WithIndex FieldId=\"" + BackCompatOMConstant.FieldGuid.ContentType.ToString() + "\" Type=\"Choice\" Value=\"" + BackCompatOMConstant.SummaryLinkContentTypeName + "\"/></Lists>";
		sPSiteDataQuery.Query = "<Where><Eq><FieldRef Name=\"" + filterColumn + "\"/><Value Type=\"Text\">" + HttpEncodingUtility.HtmlAttributeEncode(filterValue) + "</Value></Eq></Where>";
		sPSiteDataQuery.ViewFields = "<FieldRef Name=\"URL\"/><FieldRef Name=\"GUID\"/><FieldRef Name=\"SummaryTitle\"/><FieldRef Name=\"Author\"/><FieldRef Name=\"_ModerationStatus\"/>";
		DataTable siteData = site.RootWeb.GetSiteData(sPSiteDataQuery);
		if (siteData != null)
		{
			ULS.SendTraceTag(946288434u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "GetV2ListItemCrossWeb -- returned {0} entries", siteData.Rows.Count);
		}
		return siteData;
	}

	public static string GetServerRelativeUrlFromWebId(Guid id)
	{
		string result = null;
		if (SPContext.Current.Web.ID == id)
		{
			result = SPContext.Current.Web.ServerRelativeUrl;
		}
		else
		{
			SPWeb sPWeb = null;
			try
			{
				sPWeb = SPContext.Current.Site.OpenWeb(id);
				result = sPWeb.ServerRelativeUrl;
			}
			catch (FileNotFoundException)
			{
				result = null;
			}
			finally
			{
				sPWeb?.Close();
			}
		}
		return result;
	}

	internal static Guid ParseGuid(string guidString)
	{
		Guid empty = Guid.Empty;
		if (string.IsNullOrEmpty(guidString))
		{
			return Guid.Empty;
		}
		try
		{
			return new Guid(guidString);
		}
		catch (FormatException)
		{
			return Guid.Empty;
		}
	}

	internal static string MakeFullUrlIfNeeded(string url, SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (url == null)
		{
			return null;
		}
		url = url.Trim();
		if (url.Length > 0 && !SPUrlUtility.IsUrlFull(url))
		{
			url = ((!url.StartsWith("/") && !url.StartsWith("\\")) ? StringUtils.ConcatUrls(web.Url, url) : web.Site.MakeFullUrl(url));
		}
		return url;
	}

	internal static bool IsDateTimeValid(DateTime dt, bool fThrow)
	{
		if (dt >= BackCompatOMConstant.MinDateTimeValue && dt <= BackCompatOMConstant.MaxDateTimeValue)
		{
			return true;
		}
		if (!fThrow)
		{
			return false;
		}
		throw CategoryExceptionBuilder.ArgumentOutOfRangeException("Datetime is not in the acceptable range");
	}

	internal static DateTime LocalTimeToUTC(SPTimeZone tz, DateTime localTime)
	{
		if (localTime <= BackCompatOMConstant.MinDateTimeValue || localTime >= BackCompatOMConstant.MaxDateTimeValue)
		{
			return localTime;
		}
		return tz.LocalTimeToUTC(localTime);
	}

	internal static DateTime UTCToLocalTime(SPTimeZone tz, DateTime utcTime)
	{
		if (utcTime <= BackCompatOMConstant.MinDateTimeValue || utcTime >= BackCompatOMConstant.MaxDateTimeValue)
		{
			return utcTime;
		}
		return tz.UTCToLocalTime(utcTime);
	}

	internal static SPList GetListByUrl(SPWeb web, string listUrlName, bool isDocLib)
	{
		string text = null;
		text = ((!web.IsRootWeb) ? web.ServerRelativeUrl : string.Empty);
		text = ((!isDocLib) ? (text + "/Lists/" + listUrlName) : (text + "/" + listUrlName));
		ULS.SendTraceTag(946288435u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "GetListByUrl -- Trying to get list at url: {0}", text);
		return web.GetList(text);
	}

	internal static string TrimStingToSize(string stringToTrim, int maxSize)
	{
		if (string.IsNullOrEmpty(stringToTrim))
		{
			return stringToTrim;
		}
		if (stringToTrim.Length > maxSize)
		{
			return SPStringUtility.SubstringSurrogateAware(stringToTrim, 0, maxSize);
		}
		return stringToTrim;
	}

	internal static string GetValidFileName(string desiredFileName)
	{
		if (desiredFileName == null)
		{
			desiredFileName = string.Empty;
		}
		string text = desiredFileName.Trim();
		checked
		{
			for (int num = SPUrlUtility.IndexOfIllegalCharInUrlLeafName(text); num != -1; num = SPUrlUtility.IndexOfIllegalCharInUrlLeafName(text))
			{
				ULS.SendTraceTag(946288436u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "GetValidFileName -- found invalid char at index \"{0}\" for file name \"{1}\"", num, text);
				string text2 = text.Substring(0, num);
				string text3 = string.Empty;
				if (num < text.Length - 1)
				{
					num++;
					text3 = text.Substring(num);
				}
				text = text2 + text3;
			}
			text = TrimStingToSize(text, 119);
			if (text.Length < 1)
			{
				text = "content listing " + Guid.NewGuid().ToString();
			}
			text = text.TrimEnd(Dot);
			text += ".aspx";
			ULS.SendTraceTag(946288437u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "GetValidFileName -- valid file name is: {0}", text);
			return text;
		}
	}

	internal static string GetUniqueFileName(string fileName, SPWeb webParent)
	{
		SPList sPList = webParent.Lists[PublishingWeb.GetPagesListId(webParent)];
		string text = StringUtils.ConcatUrls(sPList.RootFolder.ServerRelativeUrl, fileName);
		ULS.SendTraceTag(946288438u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Desired file server relative url is: {0}", text);
		text = UrlUtility.GetUniqueObjectUrl(webParent.Site, text, ".aspx", 9998);
		if (text == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Unable to create a unique name for file \"{0}\" under \"{1}\", \"{0}\"0 through \"{0}\"" + 9998 + " are all taken", new object[2]
			{
				fileName,
				sPList.RootFolder.Url
			}));
		}
		ULS.SendTraceTag(946288439u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Server relative url of GetUniqueFileName is: {0}", text);
		string[] array = text.Split(Slash);
		fileName = array[checked(array.Length - 1)];
		ULS.SendTraceTag(946288440u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Unique file name is: {0}", fileName);
		return fileName;
	}

	internal static string GetUniqueWebUrl(SPSite site, string webUrl)
	{
		webUrl = UrlUtility.GetUniqueObjectUrl(site, webUrl, null, 9998);
		if (webUrl == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.UniqueWebUrlResolution_ErrorText), new object[2] { webUrl, site.Url }));
		}
		return webUrl;
	}

	internal static string GetUniqueWebName(string webName, SPWeb webParent)
	{
		string text = StringUtils.ConcatUrls(webParent.ServerRelativeUrl, webName);
		ULS.SendTraceTag(946288441u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Checking for collision at url: {0}", text);
		text = GetUniqueWebUrl(webParent.Site, text);
		ULS.SendTraceTag(946288481u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Server relative url of GetUniqueWebName is: {0}", text);
		string[] array = text.Split(Slash);
		webName = array[checked(array.Length - 1)];
		ULS.SendTraceTag(946288482u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "Unique web name is: {0}", webName);
		return webName;
	}

	internal static string GetUrlFromWSSUrlFormat(string wssUrl)
	{
		if (!string.IsNullOrEmpty(wssUrl))
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(wssUrl);
			if (sPFieldUrlValue != null)
			{
				string url = sPFieldUrlValue.Url;
				if (!string.IsNullOrEmpty(url))
				{
					wssUrl = url;
				}
			}
		}
		if (!string.IsNullOrEmpty(wssUrl))
		{
			wssUrl = wssUrl.Trim();
		}
		return wssUrl;
	}

	internal static void ConfirmNotNull(object value, string parameterName)
	{
		if (value == null)
		{
			throw new ArgumentNullException(parameterName);
		}
	}
}
