using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(ChildrenAsProperties = false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ControlPanelSections : Control
{
	public string Description
	{
		get
		{
			object obj = ViewState["Description"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["Description"] = value;
		}
	}

	public LocStringId DescriptionLocId
	{
		get
		{
			object obj = ViewState["DescriptionLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["DescriptionLocId"] = value;
			Description = StringResourceManager.GetString(value);
		}
	}

	public int DescriptionLocIdNum
	{
		get
		{
			return (int)DescriptionLocId;
		}
		set
		{
			DescriptionLocId = (LocStringId)value;
		}
	}

	public string HelpLinkText
	{
		get
		{
			object obj = ViewState["HelpLinkText"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["HelpLinkText"] = value;
		}
	}

	public LocStringId HelpLinkTextLocId
	{
		get
		{
			object obj = ViewState["HelpLinkTextLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["HelpLinkTextLocId"] = value;
			HelpLinkText = StringResourceManager.GetString(value);
		}
	}

	public int HelpLinkTextLocIdNum
	{
		get
		{
			return (int)HelpLinkTextLocId;
		}
		set
		{
			HelpLinkTextLocId = (LocStringId)value;
		}
	}

	public string HelpLinkKey
	{
		get
		{
			object obj = ViewState["HelpLinkKey"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["HelpLinkKey"] = value;
		}
	}

	protected override void Render(HtmlTextWriter output)
	{
		if (Description != null && Description.Length > 0)
		{
			output.Write("<div class=ms-descriptiontext>");
			SPHttpUtility.HtmlEncode(Description, output);
			if (!string.IsNullOrEmpty(HelpLinkText))
			{
				output.Write(" <a href=javascript:HelpWindowKey(\"");
				output.Write(SPHttpUtility.EcmaScriptStringLiteralEncode(HelpLinkKey));
				output.Write("\")>");
				output.Write(SPHttpUtility.HtmlEncode(HelpLinkText));
				output.Write("</a>");
			}
			output.Write("</div>");
		}
		output.Write("<table cellpadding=0 cellspacing=0 border=0 width=\"100%\">");
		output.Write("<tr><td width=\"1%\"><img\talt=\"\" height=1 width=60 ");
		HttpEncodingUtility.HtmlUrlAttributeEncode("src", ResourceFilePath.SharedOrStsGlobalAdminImageUrl("blank.gif"), output);
		output.Write("></td><td\twidth=\"40%\"></td><td width=\"20%\"></td><td width=\"20%\"></td><td width=\"20%\"></td></tr>");
		base.Render(output);
		output.Write("</table>");
	}
}
