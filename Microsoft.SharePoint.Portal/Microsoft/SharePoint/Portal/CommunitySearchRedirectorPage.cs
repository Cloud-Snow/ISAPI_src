using System;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CommunitySearchRedirectorPage : LayoutsPageBase
{
	internal const string WebParameterName = "Web";

	internal const string ListParameterName = "List";

	internal const string ItemIdParameterName = "ID";

	internal const string MessageRedirectUrlTemplate = "{0}/{1}/Flat.aspx?Paged=TRUE&p_Modified={2}&p_ID={3}&RootFolder={4}&PageFirstRow=1&TreeField=Folders&TreeValue={5}&ProcessQStringToCAML=1&&View={6}";

	protected PlaceHolder ListFormWebPartPlaceHolder;

	private static string BuildRedirectUrl(SPList list, SPListItem item)
	{
		ULS.SendTraceTag(139338u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: Building redirection url for list: \"" + list.ID.ToString("B", CultureInfo.InvariantCulture) + "\" and item #" + item.ID.ToString(CultureInfo.InvariantCulture) + ".");
		string text = null;
		string text2 = list.ParentWeb.Url.ToString(CultureInfo.InvariantCulture);
		string text3 = list.RootFolder.Url.ToString(CultureInfo.InvariantCulture);
		string str = ((DateTime)item[SPBuiltInFieldId.Modified]).Subtract(new TimeSpan(0, 0, 1)).ToUniversalTime().ToString("yyyyMMdd HH:mm:ss", CultureInfo.InvariantCulture);
		string s = item.ID.ToString(CultureInfo.InvariantCulture);
		int num = int.Parse(s, NumberStyles.Integer, CultureInfo.InvariantCulture);
		int num2 = checked(num - 1);
		int id = (int)item[SPBuiltInFieldId.ParentFolderId];
		SPListItem itemById = list.GetItemById(id);
		string str2 = (string)itemById[SPBuiltInFieldId.FileRef];
		string str3 = (string)itemById[SPBuiltInFieldId.Title];
		string text4 = list.Views.GetViewByBaseViewId("2").ID.ToString("B", CultureInfo.InvariantCulture);
		text = string.Format(CultureInfo.InvariantCulture, "{0}/{1}/Flat.aspx?Paged=TRUE&p_Modified={2}&p_ID={3}&RootFolder={4}&PageFirstRow=1&TreeField=Folders&TreeValue={5}&ProcessQStringToCAML=1&&View={6}", text2, text3, SPEncode.UrlEncode(str), num2.ToString(CultureInfo.InvariantCulture), SPEncode.UrlEncode(str2), SPEncode.UrlEncode(str3), text4);
		ULS.SendTraceTag(139339u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: Redirecting url: \"" + text + "\"");
		return text;
	}

	private void AddListFormWebPart(SPList list, int itemId)
	{
		ListFormWebPart listFormWebPart = new ListFormWebPart();
		listFormWebPart.ListId = list.ID;
		listFormWebPart.PageType = PAGETYPE.PAGE_DISPLAYFORM;
		listFormWebPart.ListItemId = itemId;
		listFormWebPart.ChromeType = PartChromeType.None;
		ListFormWebPart child = listFormWebPart;
		ListFormWebPartPlaceHolder.Controls.Add(child);
	}

	protected void Page_Load(object sender, EventArgs e)
	{
		bool flag = false;
		bool flag2 = true;
		LocStringId lsid = LocStringId.Communities_UnknownSearchRedirectError;
		string text = null;
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "Web");
		string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "List");
		string value3 = SPRequestParameterUtility.GetValue<string>(base.Request, "ID");
		Guid? guid = SPRequestParameterUtility.TryGetValue<Guid?>(base.Request, "Web");
		Guid? guid2 = SPRequestParameterUtility.TryGetValue<Guid?>(base.Request, "List");
		int? num = SPRequestParameterUtility.TryGetValue<int?>(base.Request, "ID");
		if (string.IsNullOrEmpty(value2))
		{
			lsid = LocStringId.Communities_ListParameterRequired;
			ULS.SendTraceTag(139341u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: List parameter is missing.");
		}
		else if (string.IsNullOrEmpty(value3))
		{
			lsid = LocStringId.Communities_ItemIdParameterRequired;
			ULS.SendTraceTag(139342u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: ID parameter is missing.");
		}
		else if (!string.IsNullOrEmpty(value) && !guid.HasValue)
		{
			lsid = LocStringId.Communities_WebParameterIncorrectFormat;
			ULS.SendTraceTag(139343u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: Web parameter is not a valid Guid.");
		}
		else if (!guid2.HasValue)
		{
			lsid = LocStringId.Communities_ListParameterIncorrectFormat;
			ULS.SendTraceTag(139344u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: List parameter is not a valid Guid.");
		}
		else if (!num.HasValue)
		{
			lsid = LocStringId.Communities_ItemIdParameterIncorrectFormat;
			ULS.SendTraceTag(139345u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: ID parameter is not a valid integer.");
		}
		else
		{
			SPSite site = SPContext.Current.Site;
			if (!guid.HasValue)
			{
				guid = SPContext.Current.Web.ID;
			}
			using SPWeb sPWeb = site.OpenWeb(guid.Value);
			if (sPWeb != null)
			{
				SPList sPList = null;
				try
				{
					sPList = sPWeb.Lists.GetList(guid2.Value, fetchMetadata: false);
				}
				catch (SPException)
				{
					lsid = LocStringId.Communities_ListNotFound;
					ULS.SendTraceTag(139346u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: List Guid does not identify a List.");
				}
				if (sPList != null)
				{
					if (SPRequestParameterUtility.GetValue<string>(base.Request, "SearchRedirect") == "0")
					{
						AddListFormWebPart(sPList, num.Value);
						flag2 = false;
					}
					else
					{
						SPListItem sPListItem = null;
						try
						{
							sPListItem = sPList.GetItemById(num.Value);
						}
						catch (SPException)
						{
							lsid = LocStringId.Communities_ItemNotFound;
							ULS.SendTraceTag(139347u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: Item ID does not identify an Item.");
						}
						if (sPListItem != null)
						{
							text = BuildRedirectUrl(sPList, sPListItem);
							flag = true;
						}
					}
				}
			}
			else
			{
				lsid = LocStringId.Communities_WebNotFound;
				ULS.SendTraceTag(139348u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunitySearchRedirector.Page_Load: Web Guid does not identify a Web.");
			}
		}
		if (!flag2)
		{
			return;
		}
		try
		{
			if (flag)
			{
				if (!string.IsNullOrEmpty(text))
				{
					text = ServerApplication.GetMappedUrl(ServerApplication.GetCanonicalUrl(text));
					text = SPUtility.GetServerRelativeUrlFromPrefixedUrl(text);
					if (!SPUtility.Redirect(text, SPRedirectFlags.Trusted | SPRedirectFlags.DoNotEncodeUrl, Context))
					{
						lsid = LocStringId.Communities_IncorrectMessageUrl;
						flag = false;
					}
				}
			}
			else
			{
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(lsid));
			}
		}
		catch (ThreadAbortException)
		{
			throw;
		}
	}
}
