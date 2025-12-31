using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchResultRemoval : SearchAdminPageBase
{
	protected const string queryPostProcessingParameter = "ResultsRemoval_PostProcessing";

	private readonly int MaxURLsToRemovePerExecution = 1000;

	protected InputFormTextBox removalList;

	protected InputFormCustomValidator addressesError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Label removalStatusLabel;

	protected int removalOperationTimeout = 300;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (base.Request.QueryString["ResultsRemoval_PostProcessing"] != null)
		{
			removalList.Text = string.Empty;
			if (base.Request.QueryString["ResultsRemoval_PostProcessing"] == "success")
			{
				removalStatusLabel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_SearchResultRemovalSucceeded_Text);
				return;
			}
			removalStatusLabel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_SearchResultRemovalFailed_Text);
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
		if (list.Count > MaxURLsToRemovePerExecution)
		{
			addressesError.IsValid = false;
			addressesError.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_TooManyURLs_ErrorText);
			return;
		}
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		if (current.SiteSubscription == null || null == SPContext.Current.Site.SiteSubscription.Id)
		{
			throw new InvalidOperationException("No site subscription.");
		}
		Guid id = current.Site.SiteSubscription.Id.Id;
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		List<string> list2 = SearchAdminPageBase.CurrentSearchApplicationProxy.CheckURLsToRemove(id, list);
		if (list2.Count > 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (string item in list2)
			{
				string text3 = string.Empty;
				if (!item.StartsWith("*"))
				{
					text3 = "*";
				}
				stringBuilder.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2] { text3, item }));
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
		dictionary = SearchAdminPageBase.CurrentSearchApplicationProxy.GetDocIDsToRemove(id, list);
		if (dictionary.Count == 0)
		{
			StringBuilder stringBuilder2 = new StringBuilder();
			foreach (string item2 in list)
			{
				stringBuilder2.AppendLine(item2);
			}
			removalList.Text = stringBuilder2.ToString();
			removalStatusLabel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SSAAdmin_SearchResultRemovalPage_SearchResultRemovalSucceeded_Text);
			return;
		}
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		List<string> list3 = new List<string>();
		sPLongOperation.Begin();
		try
		{
			list3 = SearchAdminPageBase.CurrentSearchApplicationProxy.RemoveDocumentsFromSearchResults(id, list);
		}
		catch (Exception)
		{
			List<int> list4 = new List<int>(dictionary.Keys);
			DateTime utcNow = DateTime.UtcNow;
			while ((DateTime.UtcNow - utcNow).TotalSeconds < (double)removalOperationTimeout)
			{
				List<int> list5 = SearchAdminPageBase.CurrentSearchApplicationProxy.CheckIfItemsRemoved(id, list4);
				foreach (int item3 in list5)
				{
					list4.Remove(item3);
				}
				if (list4.Count == 0)
				{
					break;
				}
				Thread.Sleep(10000);
			}
			if (list4.Count > 0)
			{
				list3.Clear();
				foreach (int item4 in list4)
				{
					list3.Add(dictionary[item4]);
				}
			}
		}
		string text4 = "success";
		if (list3.Count > 0)
		{
			text4 = "failure";
		}
		string originalServerRelativeRequestUrl = SPUtility.OriginalServerRelativeRequestUrl;
		originalServerRelativeRequestUrl = ((originalServerRelativeRequestUrl.IndexOf('?') == -1) ? (originalServerRelativeRequestUrl + "?ResultsRemoval_PostProcessing=" + text4) : (originalServerRelativeRequestUrl + "&ResultsRemoval_PostProcessing=" + text4));
		sPLongOperation.End(originalServerRelativeRequestUrl, SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current, string.Empty);
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect("TA_searchadministration.aspx", SPRedirectFlags.Static, HttpContext.Current);
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultRemoval_TenantAdmin_PageTitle_Label)));
		pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultRemoval_TenantAdmin_PageTitle_Label)));
	}
}
