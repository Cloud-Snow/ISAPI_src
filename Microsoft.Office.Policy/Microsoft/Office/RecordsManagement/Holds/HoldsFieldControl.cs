using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.RecordsManagement.Holds;

/// <summary>Reserved for internal use.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HoldsFieldControl : BaseFieldControl
{
	/// <summary>Reserved for internal use.</summary>
	/// <param name="output">Reserved for internal use.</param>
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Assert, ObjectModel = true)]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue((string)ItemFieldValue);
		if (sPFieldMultiChoiceValue.Count == 0)
		{
			output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.ItemNotOnHold));
			output.Write("<br>");
			output.Write(string.Concat("<a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "hold.aspx?List={", base.List.ID, "}&ID=", base.Item.ID, "'>", Utility.GetResourceString(PolicyResourceManager.Ids.AddToAHold), "</a>"));
			return;
		}
		output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.ItemOnFollowingHolds));
		SPList holdsList = Hold.GetHoldsList(Web);
		for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
		{
			bool flag = false;
			SPListItem sPListItem = null;
			try
			{
				sPListItem = holdsList.GetItemById(Convert.ToInt32(sPFieldMultiChoiceValue[i], NumberFormatInfo.InvariantInfo));
			}
			catch (ArgumentException)
			{
				flag = true;
			}
			if (i > 0)
			{
				output.Write(", ");
			}
			if (!flag)
			{
				output.Write("<a href='" + holdsList.ParentWebUrl + "/" + holdsList.RootFolder.Url + "/DispForm.aspx?ID=" + sPListItem.ID.ToString(CultureInfo.InvariantCulture) + "'>");
				SPHttpUtility.HtmlEncode(sPListItem.Title, output);
				output.Write("</a>");
			}
			else
			{
				output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.UnknownHold));
			}
		}
		output.Write("<br>");
		output.Write(Utility.GetResourceString(PolicyResourceManager.Ids.CannotDeleteItemOnHold));
		output.Write("<br>");
		output.Write(string.Concat("<a href='", SPUtility.GetWebLayoutsFolder(base.List.ParentWeb), "hold.aspx?List={", base.List.ID, "}&ID=", base.Item.ID, "'>", Utility.GetResourceString(PolicyResourceManager.Ids.AddRemoveHold), "</a>"));
	}

	/// <summary>Reserved for internal use.</summary>
	public HoldsFieldControl()
	{
	}
}
