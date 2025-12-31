using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ExemptFieldControl : BaseFieldControl
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="output"></param>
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Assert, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		try
		{
			SPListItem itemById = base.List.GetItemById(Convert.ToInt32(base.Item.ID));
			Policy policy = Policy.GetPolicy(itemById.ContentType);
			if (policy == null)
			{
				return;
			}
		}
		catch
		{
			return;
		}
		if (ItemFieldValue == null || 1 == 0)
		{
			output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.ItemInPolicy));
			output.Write(string.Concat(" <a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "exemptpolicy.aspx?List={", base.List.ID, "}&ID=", base.Item.ID, "&Op=set'>", Utility.GetResourceString(PolicyResourceManager.Ids.ExemptItem), "</a>"));
		}
		else
		{
			output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.ItemOutOfPolicy));
			output.Write(string.Concat(" <a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "exemptpolicy.aspx?List={", base.List.ID, "}&ID=", base.Item.ID, "&Op=remove'>", Utility.GetResourceString(PolicyResourceManager.Ids.RemoveExemption), "</a>"));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ExemptFieldControl()
	{
	}
}
