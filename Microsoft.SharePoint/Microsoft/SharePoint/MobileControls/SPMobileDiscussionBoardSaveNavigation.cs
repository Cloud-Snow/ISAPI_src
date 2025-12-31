using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control on a "create discussion board" form, for a mobile Web site, that saves the discussion board. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileDiscussionBoardSaveNavigation : SPMobileSaveNavigation
{
	public override bool TrySaveItem()
	{
		if (ListItem == null)
		{
			return false;
		}
		ListItem["ThreadIndex"] = SPUtility.CreateThreadIndex(null, Web.ServerNow);
		if (PageType == PAGETYPE.PAGE_NEWFORM)
		{
			ListItem.SetAsDiscussionRoot();
		}
		return base.TrySaveItem();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDiscussionBoardSaveNavigation" /> class. </summary>
	public SPMobileDiscussionBoardSaveNavigation()
	{
	}
}
