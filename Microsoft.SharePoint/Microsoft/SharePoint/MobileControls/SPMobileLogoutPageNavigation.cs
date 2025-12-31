using System;
using System.Security.Permissions;
using System.Web;
using System.Web.Configuration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control, on a mobile page, that opens a logout page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileLogoutPageNavigation : SPMobileLinkNavigation
{
	/// <summary>Gets the file name of the logout page.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the file name of the logout form.</returns>
	protected override string PageFileName => "mbllogout.aspx";

	/// <summary>Gets a value that indicates whether the navigation control is visible.</summary>
	/// <returns>true if the control is visible; otherwise, false. </returns>
	protected override bool DisplayNavigation
	{
		get
		{
			if (AuthenticationMode.Forms == SPSecurity.AuthenticationMode && !SPUtility.IsAnonymousAccess)
			{
				return !SPUtility.IsClaimsWindowsUser();
			}
			return false;
		}
	}

	/// <summary>Gets the URL of the logout page. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the logout form.</returns>
	protected override string GenerateUrl()
	{
		return SPMobileUtility.AppendSourceQueryString(SPMobileUtility.GetPageUrl(PageFileName, Web), SPMobileUtility.GetCurrentUrl());
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLogoutPageNavigation" /> class. </summary>
	public SPMobileLogoutPageNavigation()
	{
	}
}
