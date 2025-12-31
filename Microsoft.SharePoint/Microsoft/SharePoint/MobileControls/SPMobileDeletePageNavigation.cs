using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a hyperlink to a page on a mobile web site on which a list item can be deleted.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileDeletePageNavigation : SPMobileLinkNavigation
{
	/// <summary>Gets the file name of the mobile delete form. </summary>
	/// <returns>A <see cref="T:System.String" /> representing the file name for the form for deleting list items on the mobile web site.</returns>
	protected override string PageFileName
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return "delete.aspx";
		}
	}

	/// <summary>Gets a value indicating whether the hyperlink is visible.</summary>
	/// <returns>true if the hyperlink is visible; otherwise, false.</returns>
	protected override bool DisplayNavigation => AllowDelete(ListItem);

	/// <summary>Gets the URL of the delete item form.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the URL of the form for deleting list items on the mobile web site.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string urlWithListId = SPMobileUtility.GetUrlWithListId(PageFileName, List);
		if (!string.IsNullOrEmpty(urlWithListId))
		{
			return SPMobileUtility.AppendListItemId(urlWithListId, ListItem, SharePointContext);
		}
		return base.GenerateUrl();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDeletePageNavigation" /> class. </summary>
	public SPMobileDeletePageNavigation()
	{
	}
}
