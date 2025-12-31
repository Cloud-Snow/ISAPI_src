using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the Merge button.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MergeButton : SPLinkButton
{
	private static ViewToolBar GetParentToolbar(Control control)
	{
		Control parent = control.Parent;
		while (parent != null && !(parent is HtmlForm))
		{
			if (parent is ViewToolBar)
			{
				return (ViewToolBar)parent;
			}
			parent = parent.Parent;
		}
		return null;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible)
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextMerge"));
			}
			if (string.IsNullOrEmpty(base.ImageUrl))
			{
				base.ImageUrl = SPHttpUtility.NoEncode("/" + SPUtility.ContextLayoutsFolder + "/images/merge.gif");
			}
			if (string.IsNullOrEmpty(AccessKey))
			{
				AccessKey = SPResource.GetString("ButtonTextMergeAK");
			}
			ViewToolBar parentToolbar;
			if (string.IsNullOrEmpty(base.OnClientClick) && (parentToolbar = GetParentToolbar(this)) != null)
			{
				string documentTemplate = parentToolbar.RenderContext.List.ContentTypes[0].DocumentTemplate;
				string text = SPHttpUtility.EcmaScriptStringLiteralEncode(parentToolbar.RenderContext.Web.Url + '/' + parentToolbar.RenderContext.List.RootFolder.Url);
				base.OnClientClick = "javascript:CoreInvoke('combineDocuments','" + SPUtility.MapToControl(parentToolbar.RenderContext.Web, documentTemplate, "") + "','" + documentTemplate + "','" + text + "');return false;";
			}
		}
	}

	public MergeButton()
	{
	}
}
