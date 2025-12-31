using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the UnlinkCopyButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UnlinkCopyButton : FormComponent
{
	/// <summary>Gets or sets a value that indicates whether the button is visible on the current form.</summary>
	/// <returns>true if the button is visible on the current form; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.ControlMode == SPControlMode.New || base.ItemContext.InSavePostBack || !CopySourceInfo.IsCopySourceValid(ListItem.CopySource))
			{
				return false;
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	public override bool ComponentRequiresPostback => false;

	protected override string DefaultTemplateName => "UnlinkCopyButton";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool OnBubbleEvent(object source, EventArgs e)
	{
		bool result = false;
		if (e is CommandEventArgs)
		{
			CommandEventArgs e2 = (CommandEventArgs)e;
			if (e2.CommandName == "UnlinkCopy")
			{
				SPListItem itemById = ListItem.ListItems.GetItemById(ListItem.ID);
				itemById.UnlinkFromCopySource();
				itemById.Update();
				ListItem["owshiddenversion"] = itemById["owshiddenversion"];
				result = true;
			}
		}
		return result;
	}

	/// <summary>Initializes a new instance of the UnlinkCopyButton class.</summary>
	public UnlinkCopyButton()
	{
	}
}
