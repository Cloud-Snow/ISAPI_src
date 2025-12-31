using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TableLoc : Table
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

	public string BackImageUrlFileName
	{
		get
		{
			object obj = ViewState["BackImageUrlFileName"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["BackImageUrlFileName"] = value;
			BackImageUrlFileContext = BackImageUrlFileContext;
		}
	}

	public ResourceFileContext BackImageUrlFileContext
	{
		get
		{
			object obj = ViewState["BackImageUrlFileContext"];
			if (obj != null)
			{
				return (ResourceFileContext)obj;
			}
			return ResourceFileContext.Null;
		}
		set
		{
			ViewState["BackImageUrlFileContext"] = value;
			if (BackImageUrlFileName != null && BackImageUrlFileName.Length > 0)
			{
				BackImageUrl = ResourceFilePath.GetResourceFileUrl(value, BackImageUrlFileName);
			}
			else
			{
				BackImageUrl = string.Empty;
			}
		}
	}

	public TableLoc()
	{
		BorderStyle = BorderStyle.None;
		CellPadding = 0;
		CellSpacing = 0;
	}
}
