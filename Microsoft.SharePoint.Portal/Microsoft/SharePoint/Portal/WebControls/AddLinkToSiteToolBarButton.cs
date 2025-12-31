using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AddLinkToSiteToolBarButton : ToolBarButton
{
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		SPRights permissionMask = SPRights.AddListItems;
		if (!SiteInfo.HasPermissions(permissionMask))
		{
			Visible = false;
		}
		base.OnPreRender(e);
	}

	protected override string GetHrefString()
	{
		string text = "";
		string keyOrValueToEncode = SPAlternateUrl.ContextUri.ToString();
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		SPList siteDirectoryList = GetSiteDirectoryList(contextWeb);
		if (siteDirectoryList == null)
		{
			return string.Empty;
		}
		string url = contextWeb.Url;
		string url2 = siteDirectoryList.RootFolder.Url;
		return url + "/" + url2 + "/NewForm.aspx?Source=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode);
	}

	private SPList GetSiteDirectoryList(SPWeb currentWeb)
	{
		SPListCollection lists = currentWeb.Lists;
		if (lists == null)
		{
			return null;
		}
		foreach (SPList item in lists)
		{
			if (item != null)
			{
				int baseTemplate = (int)item.BaseTemplate;
				if (baseTemplate == 300)
				{
					return item;
				}
			}
		}
		return null;
	}

	public AddLinkToSiteToolBarButton()
	{
	}
}
