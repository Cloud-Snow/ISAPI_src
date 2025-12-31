using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable delete control on a delete post form for a mobile blog site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePostsDeleteNavigation : SPMobileDeleteNavigation
{
	/// <summary>Gets the URL of the page that opens when a user clicks the Delete control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the Delete Posts page for the blog.</returns>
	public override string RedirectUrl
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string pageFileName = "bloghome.aspx";
			return SPMobileUtility.GetPageUrl(pageFileName, Web);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsDeleteNavigation" /> class. </summary>
	public SPMobilePostsDeleteNavigation()
	{
	}
}
