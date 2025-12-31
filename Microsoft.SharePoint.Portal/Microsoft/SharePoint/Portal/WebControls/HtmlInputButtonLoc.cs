using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class HtmlInputButtonLoc : HtmlInputButton
{
	public LocStringId ValueLocId
	{
		get
		{
			object obj = ViewState["ValueLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["ValueLocId"] = value;
			Value = StringResourceManager.GetString(value);
		}
	}

	public int ValueLocIdNum
	{
		get
		{
			return (int)ValueLocId;
		}
		set
		{
			ValueLocId = (LocStringId)value;
		}
	}

	public LocStringId AccessKeyLocId
	{
		get
		{
			object obj = ViewState["AccessKeyLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["AccessKeyLocId"] = value;
			base.Attributes["AccessKey"] = StringResourceManager.GetString(value);
		}
	}

	public int AccessKeyLocIdNum
	{
		get
		{
			return (int)AccessKeyLocId;
		}
		set
		{
			AccessKeyLocId = (LocStringId)value;
		}
	}

	protected override void Render(HtmlTextWriter output)
	{
		if (SearchCommon.IsIE55Plus(Page.Request.Browser))
		{
			string text = base.Attributes["class"];
			if (text != null)
			{
				base.Attributes.Remove("class");
				base.Attributes.Add("class", text + " ms-ButtonHeightWidth2");
			}
			else
			{
				base.Attributes.Add("class", "ms-ButtonHeightWidth2");
			}
		}
		else
		{
			Value = StringUtils.AddButtonLabelPadding(Value);
		}
		base.Render(output);
	}
}
