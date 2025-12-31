using System;
using System.Collections.Specialized;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

public class OneDriveNextRedirect : WebControl
{
	private const string NoRedirectQueryStringKey = "noRedirect";

	private const string RootFolderQueryStringKey = "rootFolder";

	private const string IdQueryStringKey = "id";

	private const string allASPXRelativeUrl = "Documents/Forms/All.aspx";

	private string oneDriveNextRelativeUrl;

	private int allASPXRelativeUrlPos;

	protected override void OnPreRender(EventArgs e)
	{
		oneDriveNextRelativeUrl = SPUtility.ContextLayoutsFolder + "/onedrive.aspx";
		try
		{
			base.OnPreRender(e);
			if (SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneDriveNextRedirectAll))
			{
				return;
			}
			allASPXRelativeUrlPos = SPAlternateUrl.ContextUri.AbsolutePath.LastIndexOf("Documents/Forms/All.aspx", StringComparison.OrdinalIgnoreCase);
			if (-1 == allASPXRelativeUrlPos)
			{
				return;
			}
			string mySiteDocumentLibraryListDefaultViewUrl = MySiteDocumentLibraryUtil.MySiteDocumentLibraryListDefaultViewUrl;
			if (string.IsNullOrEmpty(mySiteDocumentLibraryListDefaultViewUrl) || !mySiteDocumentLibraryListDefaultViewUrl.EndsWith(oneDriveNextRelativeUrl, StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "noRedirect");
			if (string.IsNullOrEmpty(value))
			{
				HttpCookie httpCookie = null;
				HttpContext current = HttpContext.Current;
				if (current != null)
				{
					httpCookie = current.Request.Cookies["odbnu"];
				}
				if (httpCookie == null || httpCookie.Value != "0")
				{
					RedirectToOneDriveNext();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(8709076u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ex, "MySiteDocLib:OneDriveNextRedirect.OnPreRender");
			throw;
		}
	}

	private void RedirectToOneDriveNext()
	{
		SPUtility.Redirect(GetOneDriveNextUrl(), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private string GetOneDriveNextUrl()
	{
		string text = string.Empty;
		string query = Page.Request.Url.Query;
		if (!string.IsNullOrEmpty(query))
		{
			NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(query);
			string value = nameValueCollection.Get("rootFolder");
			if (!string.IsNullOrEmpty(value))
			{
				nameValueCollection.Remove("rootFolder");
				nameValueCollection.Add("id", value);
			}
			text = "#" + nameValueCollection.ToString();
		}
		return SPAlternateUrl.ContextUri.AbsolutePath.Substring(0, allASPXRelativeUrlPos) + oneDriveNextRelativeUrl + text;
	}
}
