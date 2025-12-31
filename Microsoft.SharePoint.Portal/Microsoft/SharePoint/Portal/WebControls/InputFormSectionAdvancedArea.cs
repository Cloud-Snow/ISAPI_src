using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(ChildrenAsProperties = false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InputFormSectionAdvancedArea : Control
{
	public string Title
	{
		get
		{
			object obj = ViewState["Title"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["Title"] = value;
		}
	}

	public LocStringId TitleLocId
	{
		get
		{
			object obj = ViewState["TitleLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["TitleLocId"] = value;
			Title = StringResourceManager.GetString(value);
		}
	}

	public int TitleLocIdNum
	{
		get
		{
			return (int)TitleLocId;
		}
		set
		{
			TitleLocId = (LocStringId)value;
		}
	}

	public bool AdvancedMode
	{
		get
		{
			object obj = ViewState["AdvancedMode"];
			if (obj == null)
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["AdvancedMode"] = value;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		LinkButtonLoc linkButtonLoc = new LinkButtonLoc();
		linkButtonLoc.ID = "idAdvancedOptions";
		linkButtonLoc.TextLocId = TitleLocId;
		linkButtonLoc.Click += AdvancedOptions_Click;
		Controls.Add(linkButtonLoc);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (AdvancedMode)
		{
			Parent.Visible = false;
		}
	}

	private void AdvancedOptions_Click(object sender, EventArgs e)
	{
		AdvancedMode = true;
	}

	protected override void Render(HtmlTextWriter output)
	{
		output.Write("<td valign=\"top\" colspan=\"3\"><table><tr><td class=\"ms-pvtbicon\" width=\"0\" nowrap><img alt=\"\"");
		HttpEncodingUtility.HtmlUrlAttributeEncode("src", ResourceFilePath.SharedOrStsGlobalAdminImageUrl("blank.gif"), output);
		output.Write("/></td><td class=\"ms-pvtbbutton ms-vb\" nowrap>");
		base.Render(output);
		output.Write("</td></tr></table></td>");
	}
}
