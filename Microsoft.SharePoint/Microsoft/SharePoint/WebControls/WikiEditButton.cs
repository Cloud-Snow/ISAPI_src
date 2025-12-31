using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the WikiEditButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WikiEditButton : EditItemButton
{
	/// <summary>Gets or sets a value that indicates whether the button is visible on the current form. </summary>
	/// <returns>true if the button is visible on the current form; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return false;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.WikiEditButton" /> class.</summary>
	public WikiEditButton()
	{
	}
}
