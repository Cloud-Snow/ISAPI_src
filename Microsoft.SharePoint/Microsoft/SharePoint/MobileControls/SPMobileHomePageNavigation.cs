using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to the home page of a mobile web site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileHomePageNavigation : SPMobileLinkNavigation
{
	/// <summary>Gets the URL of the home page.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the URL of the home page.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string url = SPHttpUtility.UrlPathEncode(Web.Url + '/', allowHashParameter: true, encodeUnicodeCharacters: true);
		return SPMobileUtility.AppendMobileQueryString(url, redirectToMobilePage: true);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileHomePageNavigation" /> class. </summary>
	public SPMobileHomePageNavigation()
	{
	}
}
