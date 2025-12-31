using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI.Central;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchResultRemoval : SearchApplicationAdminPageBase
{
	protected const string queryPostProcessingParameter = "ResultsRemoval_PostProcessing";

	protected const string sessionsRemovalList = "ResultsRemoval_RemovalList_Text";

	protected const string sessionsTimeoutInSeconds = "ResultsRemoval_SearchResultRemovalTimeoutInSeconds";

	protected InputFormTextBox removalList;

	protected InputFormCustomValidator addressesError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Label removalStatusLabel;

	protected override void OnInit(EventArgs e)
	{
		base.AccessibleInReadOnlyMode = false;
		base.OnInit(e);
		if (base.Request.QueryString["ResultsRemoval_PostProcessing"] != null && Session["ResultsRemoval_RemovalList_Text"] != null)
		{
			removalList.Text = (string)Session["ResultsRemoval_RemovalList_Text"];
			Session["ResultsRemoval_RemovalList_Text"] = null;
			removalStatusLabel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_SearchResultRemovalFailed_Text);
			if (Session["ResultsRemoval_SearchResultRemovalTimeoutInSeconds"] != null)
			{
				removalStatusLabel.Text += string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemoval_SubmitToCTSTimeout_Text), new object[1] { (int)Session["ResultsRemoval_SearchResultRemovalTimeoutInSeconds"] });
				Session["ResultsRemoval_SearchResultRemovalTimeoutInSeconds"] = null;
			}
			addressesError.IsValid = false;
			addressesError.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_SearchResultRemovalFailed_ErrorText);
		}
	}

	protected void OnClickRemove(object sender, EventArgs e)
	{
		removalStatusLabel.Text = string.Empty;
		if (!base.IsValid)
		{
			return;
		}
		string value = "*";
		char[] separator = new char[2] { '\n', '\r' };
		List<string> list = new List<string>();
		string[] array = removalList.Text.Split(separator, StringSplitOptions.RemoveEmptyEntries);
		foreach (string text in array)
		{
			string text2 = text.Trim();
			if (text2.Contains(value))
			{
				addressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchResultRemoval_AddressContainsAsterisk_Error), new object[1] { text2 });
				addressesError.IsValid = false;
				return;
			}
			if (list.Contains(text2))
			{
				addressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchResultRemoval_DuplicateAddress_Error), new object[1] { text2 });
				addressesError.IsValid = false;
				return;
			}
			list.Add(text2);
		}
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		if (searchServiceApplication == null)
		{
			SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SSPNotCreated_Error)));
			return;
		}
		CrawlLog crawlLog = new CrawlLog(searchServiceApplication);
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		List<string> list2 = new List<string>();
		foreach (string item in list)
		{
			int? docIDFromDisplayURL = crawlLog.GetDocIDFromDisplayURL(item);
			if (!docIDFromDisplayURL.HasValue)
			{
				list2.Add(item);
			}
			else
			{
				dictionary.Add(docIDFromDisplayURL.Value, item);
			}
		}
		if (list2.Count > 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (string item2 in list2)
			{
				string text3 = string.Empty;
				if (!item2.StartsWith("*"))
				{
					text3 = "*";
				}
				stringBuilder.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2] { text3, item2 }));
			}
			foreach (string value2 in dictionary.Values)
			{
				stringBuilder.AppendLine(value2);
			}
			removalList.Text = stringBuilder.ToString();
			removalStatusLabel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_URLsNotFound_Text);
			addressesError.IsValid = false;
			addressesError.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_URLsNotFound_ErrorText);
			return;
		}
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.Begin();
		bool timedOut = false;
		List<int> list3 = crawlLog.RemoveDocumentsFromSearchResults(new List<int>(dictionary.Keys), out timedOut);
		removalList.Text = string.Empty;
		removalStatusLabel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_SearchResultRemovalSucceeded_Text);
		if (list3.Count > 0)
		{
			StringBuilder stringBuilder2 = new StringBuilder();
			foreach (int item3 in list3)
			{
				if (dictionary.ContainsKey(item3))
				{
					stringBuilder2.AppendLine(dictionary[item3]);
				}
			}
			Session["ResultsRemoval_RemovalList_Text"] = stringBuilder2.ToString();
			if (timedOut)
			{
				Session["ResultsRemoval_SearchResultRemovalTimeoutInSeconds"] = crawlLog.SearchResultRemovalTimeoutInSeconds;
			}
		}
		string originalServerRelativeRequestUrl = SPUtility.OriginalServerRelativeRequestUrl;
		originalServerRelativeRequestUrl = ((originalServerRelativeRequestUrl.IndexOf('?') == -1) ? (originalServerRelativeRequestUrl + "?ResultsRemoval_PostProcessing=true") : (originalServerRelativeRequestUrl + "&ResultsRemoval_PostProcessing=true"));
		sPLongOperation.End(originalServerRelativeRequestUrl, SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current, string.Empty);
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("/searchadministration.aspx"), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultRemoval_PageTitle_Label), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultRemoval_PageTitle_Label), new object[1] { base.CurrentSearchApplication.Name }));
	}
}
