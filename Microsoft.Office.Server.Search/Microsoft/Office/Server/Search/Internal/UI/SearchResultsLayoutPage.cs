using System;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class SearchResultsLayoutPage : PublishingLayoutPage
{
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = HttpContext.Current.Request.QueryString["k"];
		string locResourceString = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PageTitle);
		string text2 = "";
		if (!string.IsNullOrWhiteSpace(text))
		{
			if (text.Contains('#'))
			{
				text = text.Substring(text.IndexOf('#'));
			}
			text2 = string.Format(locResourceString, text);
		}
		else
		{
			text2 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PageTitleEmptyQuery);
		}
		if (Page.Master.FindControl("PlaceHolderPageTitle") is ContentPlaceHolder contentPlaceHolder)
		{
			EncodedLiteral encodedLiteral = new EncodedLiteral();
			encodedLiteral.Text = SPHttpUtility.HtmlEncode(text2);
			encodedLiteral.EncodeMethod = SPEncodeMethod.NoEncode;
			contentPlaceHolder.Controls.Clear();
			contentPlaceHolder.Controls.Add(encodedLiteral);
		}
		else
		{
			ULS.SendTraceTag(6296722u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchResultsLayoutPage::PlaceHolderPageTitle is null");
		}
		ULS.SendTraceTag(6296723u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, $"SearchResultsLayoutPage::Search results page title is '{text2}'");
	}
}
