using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EditCategoryToolBarButton : ToolBarButton
{
	public LocStringId EditTextLocId = LocStringId.SiteFrom_EditLink_Text;

	public LocStringId ViewTextLocId = LocStringId.SiteForm_ViewLink_Text;

	public LocStringId EditToolTipLocId = LocStringId.SiteFrom_EditLink_Text;

	public LocStringId ViewToolTipLocId = LocStringId.SiteForm_ViewLink_Text;

	public bool AddAllUserParam
	{
		get
		{
			object obj = ViewState["AddAllUserParam"];
			if (obj == null)
			{
				return true;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["AddAllUserParam"] = value;
		}
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		SQM.SetDpBitsOr(SQMDP.DATAID_UPGRADEWEBCONTROLSOM, 8192u);
		base.OnInit(e);
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		SPRights permissionMask = SPRights.EditListItems;
		if (!SiteInfo.HasPermissions(permissionMask))
		{
			Visible = false;
		}
		base.OnPreRender(e);
	}

	protected override string GetHrefString()
	{
		if (DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
		{
			return "http://www.microsoft.com";
		}
		CURLBuilder cURLBuilder = new CURLBuilder(HttpEncodingUtility.UrlPathDecode(SPAlternateUrl.ContextUri.ToString().Split('?')[0]));
		CURLBuilder.GetParam(EURLParam.CategoryViewMode);
		PageInfo pageInfo = PageInfo.GetPageInfo();
		bool isInEditMode = pageInfo.IsInEditMode;
		cURLBuilder.CopyAllParams();
		cURLBuilder.RemoveParam(EURLParam.PageView);
		cURLBuilder.SetParam(EURLParam.CategoryViewMode, isInEditMode ? "View" : "Edit");
		if (isInEditMode)
		{
			base.TextLocId = ViewTextLocId;
			base.ToolTipLocId = ViewToolTipLocId;
		}
		else
		{
			if (AddAllUserParam)
			{
				cURLBuilder.SetParam(EURLParam.PageView, "Shared");
			}
			base.TextLocId = EditTextLocId;
			base.ToolTipLocId = EditToolTipLocId;
		}
		return cURLBuilder.URL;
	}

	public EditCategoryToolBarButton()
	{
	}
}
