using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to a form that enables the editing of a particular event. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("Use SPMobileEditFormNavigation class instead.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileEventsEditFormNavigation : SPMobileEditFormNavigation
{
	protected override bool DisplayNavigation
	{
		get
		{
			SPRecurrenceEventType recurrenceEventType = SPMobileUtility.GetRecurrenceEventType(Item);
			if (recurrenceEventType == SPRecurrenceEventType.Event_Excp_Delete || recurrenceEventType == SPRecurrenceEventType.Event_Recurring || SPMobileUtility.NeedRecurrenceId(Item, SharePointContext))
			{
				return false;
			}
			return base.DisplayNavigation;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileEventsEditFormNavigation" /> class. </summary>
	public SPMobileEventsEditFormNavigation()
	{
	}
}
