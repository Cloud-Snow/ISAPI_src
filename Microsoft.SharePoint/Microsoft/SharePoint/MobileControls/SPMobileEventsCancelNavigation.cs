using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable Cancel control on a create event or edit event form for a mobile site. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileEventsCancelNavigation : SPMobileCancelNavigation
{
	protected override bool DisplayNavigation
	{
		get
		{
			if (base.DisplayNavigation)
			{
				return !SPMobileUtility.NeedRecurrenceId(Item, SharePointContext);
			}
			return base.DisplayNavigation;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileEventsCancelNavigation" /> class. </summary>
	public SPMobileEventsCancelNavigation()
	{
	}
}
