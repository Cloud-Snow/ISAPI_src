using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to the parent folder of the current subfolder on a mobile SharePoint site. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileUpFolderNavigation : SPMobileLinkNavigation
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string result = string.Empty;
		if (IsView && MobileContext.IsInSubFolder && MobileContext.CurrentFolder != null && MobileContext.CurrentFolder.ParentFolder != null)
		{
			result = SPMobileUtility.GetViewUrl(List, View, MobileContext.CurrentFolder.ParentFolder);
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileUpFolderNavigation" /> class. </summary>
	public SPMobileUpFolderNavigation()
	{
	}
}
