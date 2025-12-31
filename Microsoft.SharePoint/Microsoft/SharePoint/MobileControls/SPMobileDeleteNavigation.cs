using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable delete control on a form for a mobile Web site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileDeleteNavigation : SPMobileButtonNavigation
{
	/// <summary>Gets or sets the URL of the page that opens when a user clicks the Delete control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page that opens when a user clicks the Delete control.</returns>
	public override string RedirectUrl
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (string.IsNullOrEmpty(base.RedirectUrl))
			{
				base.RedirectUrl = SPMobileUtility.GetViewUrl(List);
			}
			return base.RedirectUrl;
		}
		set
		{
			base.RedirectUrl = value;
		}
	}

	/// <summary>Recycles or deletes the current list item.</summary>
	public virtual void DeleteItem()
	{
		if (base.RecycleBinEnabled)
		{
			ListItem.Recycle();
		}
		else
		{
			ListItem.Delete();
		}
	}

	/// <summary>Represents the method that handles the <see cref="E:System.Web.UI.MobileControls.Command.Click" /> event of the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation.CommandControl" /> property of a <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDeleteNavigation" />. </summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnClick(object sender, EventArgs e)
	{
		DeleteItem();
		SPMobileUtility.Redirect(RedirectUrl, SPRedirectFlags.DoNotEncodeUrl, Context);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDeleteNavigation" /> class. </summary>
	public SPMobileDeleteNavigation()
	{
	}
}
