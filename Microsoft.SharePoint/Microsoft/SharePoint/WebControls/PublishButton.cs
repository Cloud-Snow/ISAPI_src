using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Displays a publish button on a form that is used to publish a list item, usually a blog post or comment. When this button is clicked, the draft version of the current list item is approved.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PublishButton : SaveButton
{
	private string m_command = "Ribbon.ListForm.Edit.Commit.Publish";

	[Category("Behavior")]
	[DefaultValue("")]
	public override string RibbonCommand
	{
		get
		{
			return m_command;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_command = value;
			ViewState["RibbonCommand"] = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the button is visible on the current form. </summary>
	/// <returns>true if the button is visible on the current form; otherwise, false. </returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.List == null || (base.List.EnableModeration && !base.List.DoesUserHavePermissionsForUI(SPBasePermissions.ApproveItems)))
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

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs args)
	{
		base.OnPreRender(args);
		if (Visible && !string.IsNullOrEmpty(RibbonCommand) && base.RenderContext.CurrentPageComponent != null && base.RenderContext.CurrentPageComponent is SPToolbarRibbonAdapter)
		{
			((SPListFormWebPartPageComponent)base.RenderContext.CurrentPageComponent).AddFormSubmitButton(this);
		}
	}

	/// <summary>Saves a list item and sets its status to approved. </summary>
	/// <returns>true if the operation is successful; otherwise, false. (This override always returns true. See the Remarks section.)</returns>
	protected override bool SaveItem()
	{
		if (base.List.EnableModeration)
		{
			base.ItemContext.Item["_ModerationStatus"] = 0;
		}
		return base.SaveItem();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.PublishButton" /> class. </summary>
	public PublishButton()
	{
	}
}
