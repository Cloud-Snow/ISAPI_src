using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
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
public class EditViewToolBarButton : ToolBarButton
{
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		SQM.SetDpBitsOr(SQMDP.DATAID_UPGRADEWEBCONTROLSOM, 32768u);
		base.OnInit(e);
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		SPRights permissionMask = SPRights.ManageWeb;
		if (!SiteInfo.HasPermissions(permissionMask))
		{
			Visible = false;
		}
		base.OnPreRender(e);
	}

	protected override string GetHrefString()
	{
		string text = SPAlternateUrl.ContextUri.ToString();
		SPWeb sPWeb = null;
		SPList sPList = null;
		if (DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
		{
			return "http://www.microsoft.com";
		}
		sPWeb = SPControl.GetContextWeb(HttpContext.Current);
		string url = sPWeb.Url;
		string text2 = text.Substring(length: checked(((text.IndexOf("?") <= 0) ? text.Length : text.IndexOf("?")) - url.Length), startIndex: url.Length);
		if (text2.StartsWith("/"))
		{
			text2 = text2.Remove(0, 1);
		}
		sPList = SiteRegCatPicker.GetList(Page.Request);
		SPViewCollection views = sPList.Views;
		Guid guid = Guid.Empty;
		foreach (SPView item in views)
		{
			if (item.Url.Equals(text2))
			{
				guid = item.ID;
				break;
			}
		}
		return url + ResourceFilePath.FixLCID("/_layouts/%LCID%/") + "ViewEdit.aspx?List=" + SPHttpUtility.UrlKeyValueEncode("{" + sPList.ID.ToString().ToUpperInvariant() + "}") + "&View=" + SPHttpUtility.UrlKeyValueEncode("{" + guid.ToString().ToUpperInvariant() + "}");
	}

	public EditViewToolBarButton()
	{
	}
}
