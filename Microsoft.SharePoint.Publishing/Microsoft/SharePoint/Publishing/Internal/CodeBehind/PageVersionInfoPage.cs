using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PageVersionInfoPage : UnsecuredLayoutsPageBase
{
	private const string BulletGif = "/_layouts/images/bullet.gif";

	private const string CssClass = "ms-descriptiontext";

	private const string StartDate = "PublishingStartDate";

	private const string ExpirationDate = "PublishingExpirationDate";

	private const string ExpirationDate0 = "PublishingExpirationDate0";

	private string pageTitle;

	private string currentVersions;

	private string requestedFileUrl;

	protected HtmlTableCell bodyText;

	public string PageTitle => pageTitle;

	public string CurrentVersions => currentVersions;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		pageTitle = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PageDetails"));
		requestedFileUrl = SPHttpUtility.UrlKeyValueDecode(HttpContext.Current.Request.QueryString.Get("FileName"));
		SPFile fileFromUrl = GetFileFromUrl(requestedFileUrl);
		PersonalizationScope personalizationScopeFromCurrentQueryString = ConsoleUtilities.GetPersonalizationScopeFromCurrentQueryString();
		((DialogMaster)Page.Master).OkButton.OnClientClick = "doCancel()";
		((DialogMaster)Page.Master).OkButton.Focus();
		if (fileFromUrl != null)
		{
			bodyText.InnerHtml = GenerateDetailsTextFromFile(fileFromUrl, personalizationScopeFromCurrentQueryString);
		}
		else
		{
			bodyText.InnerHtml = "<table width=\"100%\" border=0><tr><td class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncode(Resources.GetFormattedString("ErrorPageVersionInfoFileNotFound", requestedFileUrl)) + "</td></tr></table>";
			ULS.SendTraceTag(926431609u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PageVersionInfo: Could not find SPFile corresponding to the URL {0}", requestedFileUrl);
		}
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "ClientCancelButtonSuppressor", "document.getElementById('CancelButton').style.display = 'none';var cancelButton = document.getElementById('CancelButton');var cancelButtonTd = cancelButton.parentElement;cancelButtonTd.style.display = 'none';");
	}

	private static SPFile GetFileFromUrl(string fileUrl)
	{
		SPWeb web = SPContext.GetContext(HttpContext.Current).Web;
		return web.GetFile(fileUrl);
	}

	private static DateTime GetDateTimeFromVersion(SPListItemVersion version, string fieldName, DateTime defaultDateTime)
	{
		DateTime result = defaultDateTime;
		try
		{
			result = Convert.ToDateTime(version[fieldName], CultureInfo.InvariantCulture);
		}
		catch (ArgumentException)
		{
		}
		catch (NullReferenceException)
		{
		}
		return result;
	}

	private string GenerateDetailsTextFromFile(SPFile myFile, PersonalizationScope scope)
	{
		SPListItem item = myFile.Item;
		if (item == null || myFile == null)
		{
			string result = "<table width=\"100%\" border=0><tr><td class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncode(Resources.GetFormattedString("ErrorPageVersionInfoFileNotFound", requestedFileUrl)) + "</td></tr></table>";
			ULS.SendTraceTag(926431610u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PageVersionInfo: Either SPFile or SPListItem corresponding to the following URL could not be found: {0}", requestedFileUrl);
			return result;
		}
		string checkoutUserName = CommonUtilities.GetCheckoutUserName(myFile);
		SPListItemVersion sPListItemVersion = null;
		SPListItemVersion sPListItemVersion2 = null;
		string empty = string.Empty;
		empty = (string.IsNullOrEmpty(checkoutUserName) ? Resources.GetFormattedString("PageDetailsCheckedOutNonexistent") : Resources.GetFormattedString("PageDetailsCheckedOutExists", checkoutUserName));
		SPListItemVersionCollection versions = item.Versions;
		foreach (SPListItemVersion item2 in versions)
		{
			if (item2.Level == SPFileLevel.Published && (sPListItemVersion == null || item2.VersionId > sPListItemVersion.VersionId))
			{
				sPListItemVersion = item2;
			}
			if (item2.Level == SPFileLevel.Draft && (sPListItemVersion2 == null || item2.VersionId > sPListItemVersion2.VersionId))
			{
				sPListItemVersion2 = item2;
			}
		}
		if (sPListItemVersion2 != null && sPListItemVersion != null && sPListItemVersion2.VersionId < sPListItemVersion.VersionId)
		{
			sPListItemVersion2 = null;
		}
		string valueToEncode = string.Empty;
		string text = string.Empty;
		bool flag = false;
		DateTime dateTime = DateTime.MinValue;
		DateTime dateTime2 = DateTime.MinValue;
		DateTime minValue = DateTime.MinValue;
		DateTime minValue2 = DateTime.MinValue;
		minValue2 = myFile.TimeLastModified;
		try
		{
			if (sPListItemVersion != null && sPListItemVersion.VersionId != myFile.UIVersion)
			{
				flag = true;
				dateTime = ConsoleUtilities.CorrectDate(GetDateTimeFromVersion(sPListItemVersion, "PublishingStartDate", DateTime.MinValue));
				dateTime2 = ConsoleUtilities.CorrectDate(GetDateTimeFromVersion(sPListItemVersion, "PublishingExpirationDate", DateTime.MinValue));
				minValue = ConsoleUtilities.CorrectDate(GetDateTimeFromVersion(sPListItemVersion, "PublishingExpirationDate0", DateTime.MinValue));
				if (minValue > dateTime2)
				{
					dateTime2 = minValue;
				}
				text = sPListItemVersion.VersionLabel;
			}
			else if (myFile.Level == SPFileLevel.Published)
			{
				flag = true;
				PublishingPage publishingPage = new PublishingPage(item);
				dateTime = ConsoleUtilities.GetPageStartPublishDate(publishingPage, myFile);
				dateTime2 = publishingPage.EndDate;
				text = myFile.UIVersionLabel;
			}
			else
			{
				valueToEncode = Resources.GetFormattedString("PageDetailsMajorStatusNonexistent");
			}
			if (flag)
			{
				valueToEncode = Resources.GetFormattedString("PageDetailsMajorStatusLive", text);
			}
		}
		catch (NullReferenceException)
		{
			ULS.SendTraceTag(1667315253u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "PageVersionInfo: Failed to get page properties for URL {0}", requestedFileUrl);
			valueToEncode = Resources.GetFormattedString("PageDetailsMajorStatusLiveNoDates", text);
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(1667315254u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "PageVersionInfo: Failed to get the publishing dates for URL {0}", requestedFileUrl);
			valueToEncode = Resources.GetFormattedString("PageDetailsMajorStatusLiveNoDates", text);
		}
		string valueToEncode2 = string.Empty;
		if (sPListItemVersion2 != null && sPListItemVersion2.VersionId != myFile.UIVersion)
		{
			valueToEncode2 = Resources.GetFormattedString("PageDetailsMinorCheckedIn", sPListItemVersion2.VersionLabel);
		}
		else if (myFile.Level == SPFileLevel.Draft)
		{
			SPModerationInformation moderationInformation = item.ModerationInformation;
			SPModerationStatusType sPModerationStatusType = SPModerationStatusType.Draft;
			if (moderationInformation != null)
			{
				sPModerationStatusType = item.ModerationInformation.Status;
			}
			if (moderationInformation == null || sPModerationStatusType == SPModerationStatusType.Draft || sPModerationStatusType == SPModerationStatusType.Approved)
			{
				valueToEncode2 = Resources.GetFormattedString("PageDetailsMinorCheckedIn", myFile.UIVersionLabel);
			}
			else
			{
				switch (sPModerationStatusType)
				{
				case SPModerationStatusType.Pending:
					valueToEncode2 = Resources.GetFormattedString("PageDetailsMinorPending", myFile.UIVersionLabel);
					break;
				case SPModerationStatusType.Scheduled:
					valueToEncode2 = Resources.GetFormattedString("PageDetailsMinorScheduled", myFile.UIVersionLabel);
					break;
				case SPModerationStatusType.Denied:
					valueToEncode2 = Resources.GetFormattedString("PageDetailsMinorDenied", myFile.UIVersionLabel);
					break;
				}
			}
		}
		else
		{
			valueToEncode2 = Resources.GetFormattedString("PageDetailsMinorNonexistent");
		}
		currentVersions = Resources.GetFormattedString("PageDetailsCurrentVersions");
		string valueToEncode3 = string.Empty;
		if (scope == PersonalizationScope.User)
		{
			valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusPersonal");
		}
		else if (myFile.Level == SPFileLevel.Published)
		{
			valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusMajor");
		}
		else if (myFile.Level == SPFileLevel.Draft)
		{
			SPModerationInformation moderationInformation2 = item.ModerationInformation;
			SPModerationStatusType sPModerationStatusType2 = SPModerationStatusType.Draft;
			if (moderationInformation2 != null)
			{
				sPModerationStatusType2 = item.ModerationInformation.Status;
			}
			if (moderationInformation2 == null || sPModerationStatusType2 == SPModerationStatusType.Draft)
			{
				valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusMinor");
			}
			else
			{
				switch (sPModerationStatusType2)
				{
				case SPModerationStatusType.Pending:
					valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusPending");
					break;
				case SPModerationStatusType.Scheduled:
					valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusScheduled");
					break;
				case SPModerationStatusType.Denied:
					valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusDenied");
					break;
				}
			}
		}
		else if (myFile.Level == SPFileLevel.Checkout)
		{
			valueToEncode3 = Resources.GetFormattedString("PageDetailsLastModifiedStatusCheckedOut");
		}
		string formattedString = Resources.GetFormattedString("PageDetailsLastModifiedDate", SPUtility.FormatDate(ConsoleUtilities.ContextualWeb, minValue2, SPDateFormat.DateTime));
		string text2 = "<table width=\"100%\" border=0><tr><td colspan=4 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode3) + "</td></tr><tr><td colspan=4 style=\"height:7px\"></td></tr><tr><td colspan=4 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(formattedString) + "</td></tr><tr><td colspan=4 style=\"height:7px\"></td></tr><tr><td colspan=4 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(currentVersions) + "</td></tr><tr><td colspan=4 style=\"height:7px\"></td></tr><tr><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;</td><td colspan=3 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode) + "</td></tr>";
		SPList parentList = item.ParentList;
		if (flag && parentList != null && parentList.EnableMinorVersions && ScheduledItem.GetIsSchedulingEnabledOnList(parentList))
		{
			text2 += "<tr rowspan=2><td></td><td colspan=3><table cellpadding=0 cellspacing=0 border=0>";
			if (dateTime == DateTime.MinValue)
			{
				string text3 = text2;
				text2 = text3 + "<tr><td></td><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;&nbsp;</td><td class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("VersionInfoPublishedDate")) + "</td><td>&nbsp;</td><td align=\"left\" class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("PageDetailsNoPublishDate")) + "</td></tr>";
			}
			else
			{
				string text4 = text2;
				text2 = text4 + "<tr><td></td><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;&nbsp;</td><td class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("VersionInfoPublishedDate")) + "</td><td>&nbsp;</td><td align=\"left\" class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(SPUtility.FormatDate(ConsoleUtilities.ContextualWeb, ConsoleUtilities.CorrectDate(dateTime.ToLocalTime()), SPDateFormat.DateTime)) + "</td></tr>";
			}
			if (dateTime2 == ScheduledItem.NeverEndDate || dateTime2 == DateTime.MinValue)
			{
				string text5 = text2;
				text2 = text5 + "<tr><td></td><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;&nbsp;</td><td class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("VersionInfoEndDate")) + "</td><td>&nbsp;</td><td align=\"left\" class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("PageDetailsNoExpireDate")) + "</td></tr>";
			}
			else
			{
				string text6 = text2;
				text2 = text6 + "<tr><td></td><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;&nbsp;</td><td class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("VersionInfoEndDate")) + "</td><td>&nbsp;</td><td align=\"left\" class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(SPUtility.FormatDate(ConsoleUtilities.ContextualWeb, ConsoleUtilities.CorrectDate(dateTime2.ToLocalTime()), SPDateFormat.DateTime)) + "</td></tr>";
			}
			text2 += "</table></td></tr>";
		}
		string text7 = text2;
		text2 = text7 + "<tr><td colspan=4 style=\"height:7px\"></td></tr><tr><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;</td><td colspan=3 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode2) + "</td></tr><tr><td colspan=4 style=\"height:7px\"></td></tr><tr><td align=center class=\"ms-descriptiontext\">&nbsp;<img alt=\"\" src=\"/_layouts/images/bullet.gif\">&nbsp;</td><td colspan=3 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(empty) + "</td></tr>";
		try
		{
			PublishingPage publishingPage2 = new PublishingPage(item);
			SPFile sPFile = null;
			if (!string.IsNullOrEmpty(publishingPage2.LayoutUrl.Url))
			{
				sPFile = CommonUtilities.GetFileFromUrl(publishingPage2.LayoutUrl.Url, ConsoleUtilities.ContextualSite);
				if (sPFile != null && sPFile.Exists)
				{
					string text8 = (string.IsNullOrEmpty(sPFile.Title) ? sPFile.Name : sPFile.Title);
					text2 = text2 + "<tr><td colspan=4 style=\"height:7px\"></td></tr><tr><td colspan=4 class=\"ms-descriptiontext\">" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetFormattedString("PageVersionInfoSelectedLayout", text8)) + "</td></tr>";
					sPFile.ParentFolder.ParentWeb.Close();
				}
			}
		}
		catch (NullReferenceException)
		{
			ULS.SendTraceTag(1667315255u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "PageVersionInfo: Failed to get page layout information for {0}", requestedFileUrl);
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(1667315256u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "PageVersionInfo: Failed to get file for URL {0}", requestedFileUrl);
		}
		return text2 + "</table>";
	}
}
