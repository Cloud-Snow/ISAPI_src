using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class HtmlMenuItemLoc : HtmlMenuItem
{
	public string TargetURLFileName
	{
		get
		{
			object obj = ViewState["TargetURLFileName"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["TargetURLFileName"] = value;
			TargetURLFileContext = TargetURLFileContext;
		}
	}

	public ResourceFileContext TargetURLFileContext
	{
		get
		{
			object obj = ViewState["TargetURLFileContext"];
			if (obj != null)
			{
				return (ResourceFileContext)obj;
			}
			return ResourceFileContext.Null;
		}
		set
		{
			ViewState["TargetURLFileContext"] = value;
			if (TargetURLFileName != null && TargetURLFileName.Length > 0)
			{
				base.TargetURL = ResourceFilePath.GetResourceFileUrl(value, TargetURLFileName);
			}
			else
			{
				base.TargetURL = string.Empty;
			}
		}
	}

	public string ImageURLFileName
	{
		get
		{
			object obj = ViewState["ImageURLFileName"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["ImageURLFileName"] = value;
			ImageURLFileContext = ImageURLFileContext;
		}
	}

	public ResourceFileContext ImageURLFileContext
	{
		get
		{
			object obj = ViewState["ImageURLFileContext"];
			if (obj != null)
			{
				return (ResourceFileContext)obj;
			}
			return ResourceFileContext.Null;
		}
		set
		{
			ViewState["ImageURLFileContext"] = value;
			if (ImageURLFileName != null && ImageURLFileName.Length > 0)
			{
				base.ImageURL = ResourceFilePath.GetResourceFileUrl(value, ImageURLFileName);
			}
			else
			{
				base.ImageURL = string.Empty;
			}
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
			base.Text = StringResourceManager.GetString(value);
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
			AccessKey = StringResourceManager.GetString(value);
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

	public LocStringId ToolTipLocId
	{
		get
		{
			object obj = ViewState["ToolTipLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["ToolTipLocId"] = value;
			ToolTip = StringResourceManager.GetString(value);
		}
	}

	public int ToolTipLocIdNum
	{
		get
		{
			return (int)ToolTipLocId;
		}
		set
		{
			ToolTipLocId = (LocStringId)value;
		}
	}
}
