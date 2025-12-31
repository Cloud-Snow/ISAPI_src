using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class Tab : Control, IPostBackEventHandler
{
	public const string TabSelectCommandName = "TabSelect";

	public string SectionGroup;

	public string ImageUrl;

	public string Text
	{
		get
		{
			object obj = ViewState["Text"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["Text"] = value;
		}
	}

	public LocStringId TextLocId
	{
		get
		{
			object obj = ViewState["TextLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["TextLocId"] = value;
			Text = StringResourceManager.GetString(value);
		}
	}

	public int TextLocIdNum
	{
		get
		{
			return (int)TextLocId;
		}
		set
		{
			TextLocId = (LocStringId)value;
		}
	}

	public string ImageUrlFileName
	{
		get
		{
			object obj = ViewState["ImageUrlFileName"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["ImageUrlFileName"] = value;
			ImageUrlFileContext = ImageUrlFileContext;
		}
	}

	public ResourceFileContext ImageUrlFileContext
	{
		get
		{
			object obj = ViewState["ImageUrlFileContext"];
			if (obj != null)
			{
				return (ResourceFileContext)obj;
			}
			return ResourceFileContext.Null;
		}
		set
		{
			ViewState["ImageUrlFileContext"] = value;
			if (ImageUrlFileName != null && ImageUrlFileName.Length > 0)
			{
				ImageUrl = ResourceFilePath.GetResourceFileUrl(value, ImageUrlFileName);
			}
			else
			{
				ImageUrl = string.Empty;
			}
		}
	}

	public string CommandName
	{
		get
		{
			object obj = ViewState["CommandName"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["CommandName"] = value;
		}
	}

	public string CommandArgument
	{
		get
		{
			object obj = ViewState["CommandArgument"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["CommandArgument"] = value;
		}
	}

	protected bool IsSelected
	{
		get
		{
			if (Parent is TabStrip tabStrip && string.Compare(tabStrip.Selected, ID, StringComparison.Ordinal) == 0)
			{
				return true;
			}
			return false;
		}
	}

	public event TabClickEventHandler TabClick;

	public event CommandEventHandler Command;

	/// <param name="tcea"></param>
	protected virtual void OnTabClick(TabClickEventArgs tcea)
	{
		if (this.TabClick != null)
		{
			this.TabClick(this, tcea);
		}
		RaiseBubbleEvent(this, tcea);
	}

	/// <param name="cea"></param>
	protected virtual void OnCommand(CommandEventArgs cea)
	{
		if (this.Command != null)
		{
			this.Command(this, cea);
		}
		RaiseBubbleEvent(this, cea);
	}

	/// <param name="eventArgument"></param>
	void IPostBackEventHandler.RaisePostBackEvent(string eventArgument)
	{
		OnTabClick(new TabClickEventArgs(this));
		if (CommandName != null && CommandName.Length > 0 && CommandArgument != null && CommandArgument.Length > 0)
		{
			OnCommand(new CommandEventArgs(CommandName, CommandArgument));
		}
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		output.Write("<a ");
		HttpEncodingUtility.HtmlAttributeEncode("id", UniqueID, output);
		output.Write(' ');
		output.Write("href");
		output.Write("=\"");
		HttpEncodingUtility.HtmlAttributeEncode(Page.ClientScript.GetPostBackClientHyperlink(this, ""), output);
		output.Write('"');
		output.Write('>');
		SPHttpUtility.HtmlEncode(Text, output);
		output.Write("</a>");
	}

	public Tab()
	{
	}
}
