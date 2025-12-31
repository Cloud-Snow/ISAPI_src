using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AddLinkToSiteButton : SPLinkButton
{
	private string GetHrefString()
	{
		string result = "";
		string keyOrValueToEncode = (base.DesignMode ? string.Empty : SPAlternateUrl.ContextUri.ToString());
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb != null)
		{
			SPList siteDirectoryList = SiteDirectoryUtil.GetSiteDirectoryList(contextWeb);
			if (siteDirectoryList != null)
			{
				string url = contextWeb.Url;
				string url2 = siteDirectoryList.RootFolder.Url;
				result = url + "/" + url2 + "/NewForm.aspx?Source=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode);
			}
		}
		return result;
	}

	protected override void OnInit(EventArgs e)
	{
		if (base.InDesign)
		{
			base.NavigateUrl = GetHrefString();
			base.Text = StringResourceManager.GetString(LocStringId.SiteRegistry_ActionBar_NewList_Text);
		}
		base.OnInit(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (!base.InDesign && Visible)
		{
			base.NavigateUrl = GetHrefString();
			base.Text = StringResourceManager.GetString(LocStringId.SiteRegistry_ActionBar_NewList_Text);
		}
		base.OnPreRender(e);
	}
}
