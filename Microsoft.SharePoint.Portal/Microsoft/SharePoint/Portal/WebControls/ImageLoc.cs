using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ImageLoc : Image
{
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
}
