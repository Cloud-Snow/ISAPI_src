using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LiteralStringLoc : Control
{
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

	/// <param name="writer"></param>
	protected override void Render(HtmlTextWriter writer)
	{
		try
		{
			SPHttpUtility.HtmlEncode(Text, writer);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(926508906u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Unexpected, "Exception thrown while rendering LiteralStringLoc control. " + ex.ToString());
			writer.Write("<div>");
			writer.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MultiPage_ErrorMessage_GeneralException)));
			writer.Write("</div>");
		}
	}

	public LiteralStringLoc()
	{
	}
}
