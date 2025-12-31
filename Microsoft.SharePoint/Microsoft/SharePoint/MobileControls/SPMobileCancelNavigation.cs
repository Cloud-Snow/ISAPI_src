using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable Cancel control on a form for a mobile site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileCancelNavigation : SPMobileButtonNavigation
{
	/// <summary>Gets the URL of the page that opens when a user clicks the Cancel control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page that opens when a user clicks the Cancel control.</returns>
	public override string RedirectUrl
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (string.IsNullOrEmpty(base.RedirectUrl))
			{
				string url = SPMobileUtility.GetViewUrl(List, View, SharePointContext, MobileContext.CurrentFolder);
				SPMobilePageViewMode viewMode = SPMobileUtility.GetViewMode();
				if (viewMode != SPMobilePageViewMode.Simple)
				{
					url = SPMobileUtility.AppendViewModeQueryString(url, viewMode);
				}
				base.RedirectUrl = SPMobileUtility.TryAppendFilterQueryStringsFromCurrentUrl(url);
			}
			return base.RedirectUrl;
		}
		set
		{
			base.RedirectUrl = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCancelNavigation" /> class. </summary>
	public SPMobileCancelNavigation()
	{
	}
}
