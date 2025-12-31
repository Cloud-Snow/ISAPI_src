using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents an ApprovalButton object.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ApprovalButton : FormButton
{
	private string m_command = "Ribbon.ListForm.Display.Manage.ApproveReject";

	/// <summary>Gets or sets a Boolean flag that indicates if the button is visible.</summary>
	/// <returns>true if the button is visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (ControlMode != SPControlMode.Display || base.List == null || !base.List.EnableModeration || SPUtility.IsCheckedOut(base.Item))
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

	/// <summary>Gets the button ID.</summary>
	/// <returns>A string that contains the button ID.</returns>
	public override string ButtonID
	{
		get
		{
			if (base.ButtonID == null)
			{
				return "diidIOAppDenyItem";
			}
			return base.ButtonID;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public override string RibbonCommand => m_command;

	/// <summary>Handles the load event of an ApprovalButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible)
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextApproveRejectItem"));
			}
			if (string.IsNullOrEmpty(AccessKey))
			{
				AccessKey = SPResource.GetString("ButtonTextApproveRejectItemAK");
			}
			if (string.IsNullOrEmpty(base.NavigateUrl) && base.List != null)
			{
				string keyOrValueToEncode = Convert.ToString(base.ItemId, CultureInfo.InvariantCulture);
				base.NavigateUrl = base.Web.GetServerRelativeUrlFromUrl(SPUtility.ContextLayoutsFolder + "/approve.aspx?List=") + base.ListIdForUrlKeyValue + "&ID=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode) + "&Source=" + SPHttpUtility.UrlKeyValueEncode(SPHttpUtility.UrlPathEncode(RedirectUrl, allowHashParameter: true));
			}
			base.PermissionContext = PermissionContext.CurrentItem;
			if (base.Permissions == SPBasePermissions.EmptyMask)
			{
				base.Permissions = SPBasePermissions.ApproveItems;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ApprovalButton" /> class.</summary>
	public ApprovalButton()
	{
	}
}
