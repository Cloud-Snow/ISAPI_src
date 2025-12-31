using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.RecordsManagement.Holds;

/// <summary>Reserved for internal use.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HoldStatusFieldControl : BaseFieldControl
{
	/// <summary>Reserved for internal use.</summary>
	/// <param name="output">Reserved for internal use.</param>
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Assert, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (ItemFieldValue == null)
		{
			output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.HoldActive));
			output.Write("<br>");
			output.Write(string.Concat("<a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "searchAndAddToHold.aspx?ID=", base.Item.ID, "&List=", base.List.ID, "'>", Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndAddToHold), "</a>"));
			output.Write("<br>");
			output.Write(string.Concat("<a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "releasehold.aspx?ID=", base.Item.ID, "&List=", base.List.ID, "'>", Utility.GetResourceString(PolicyResourceManager.Ids.ReleaseHold), "</a>"));
		}
		else
		{
			output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.HoldPendingRelease));
		}
		output.Write("<br>");
		output.Write(string.Concat("<a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "holdreport.aspx?ID=", base.Item.ID, "&List=", base.List.ID, "'>", Utility.GetResourceString(PolicyResourceManager.Ids.ViewHoldReport), "</a>"));
	}

	/// <summary>Reserved for internal use.</summary>
	public HoldStatusFieldControl()
	{
	}
}
