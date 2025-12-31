using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a ChangePasswordButton object.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ChangePasswordButton : FormButton
{
	/// <summary>Gets the button ID.</summary>
	/// <returns>A string that contains the button ID.</returns>
	public override string ButtonID
	{
		get
		{
			if (base.ButtonID == null)
			{
				return "diidIOChangePassword";
			}
			return base.ButtonID;
		}
	}

	/// <summary>Handles the Load event of an ChangePasswordButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		Visible = base.Web.IsADAccountCreationMode && base.Web.CurrentUser != null && (base.Web.CurrentUser.ID == base.ItemId || base.Web.CurrentUser.IsSiteAdmin) && base.Web.CurrentUser.ID != 1073741823;
		base.OnLoad(e);
		if (Visible)
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextChangePassword"));
			}
			if (string.IsNullOrEmpty(AccessKey))
			{
				AccessKey = SPResource.GetString("ButtonTextChangePasswordAK");
			}
			base.NavigateUrl = base.Web.GetServerRelativeUrlFromUrl(SPUtility.ContextLayoutsFolder + "/password.aspx?ID=" + SPHttpUtility.UrlKeyValueEncode(base.ItemId) + "&Source=" + SPHttpUtility.UrlKeyValueEncode(SPHttpUtility.UrlPathEncode(RedirectUrl, allowHashParameter: true)));
		}
	}

	/// <summary>Initializes a new instance of the T:Microsoft.SharePoint.WebControls.ChangePasswordButton class.</summary>
	public ChangePasswordButton()
	{
	}
}
