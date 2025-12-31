using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AddDocumentToolBarButton : ToolBarButton
{
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		SQM.SetDpBitsOr(SQMDP.DATAID_UPGRADEWEBCONTROLSOM, 512u);
		base.OnInit(e);
	}

	protected override string GetHrefString()
	{
		string uploadUrl = null;
		Guid siteId = SPContext.Current.Site.ID;
		Guid webId = SPContext.Current.Web.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteId);
			SPWeb sPWeb = null;
			try
			{
				sPWeb = sPSite.OpenWeb(webId);
				if (sPWeb != null)
				{
					SPFolder sPFolder = sPWeb.RootFolder.SubFolders["Document Library"];
					uploadUrl = CategoryUtil.MakeUrlSiteRelative("/_layouts/upload.aspx?List=");
					uploadUrl += SPHttpUtility.UrlKeyValueEncode(sPFolder.ContainingDocumentLibrary.ToString());
					uploadUrl += "&RootFolder=";
					uploadUrl += SPHttpUtility.UrlKeyValueEncode(sPFolder.ServerRelativeUrl);
					uploadUrl += "&Source=";
					uploadUrl += SPHttpUtility.UrlKeyValueEncode(SPAlternateUrl.ContextUri.OriginalString);
				}
			}
			catch (Exception ex)
			{
				uploadUrl = null;
				ULS.SendTraceTag(897087086u, ULSCat.msoulscat_toolbar_cs_pp, ULSTraceLevel.High, "Exception occured trying to constructor upload url to \"Document Library\" list.  Disabling AddDocumentToolBarButton control." + ex.ToString());
			}
			finally
			{
				sPWeb?.Close();
			}
		});
		if (uploadUrl == null)
		{
			base.Enabled = false;
			return string.Empty;
		}
		return uploadUrl;
	}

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

	public AddDocumentToolBarButton()
	{
	}
}
