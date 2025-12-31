using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides a method for handling the sending of an alert.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IAlertNotifyHandler
{
	/// <summary>Occurs after an alert is sent and returns information about the alert notification.</summary>
	/// <returns>true if Windows SharePoint Services marks the notification as processed; otherwise false.</returns>
	/// <param name="ahp">An <see cref="T:Microsoft.SharePoint.SPAlertHandlerParams" /> structure that contains information about the alert.           </param>
	bool OnNotification(SPAlertHandlerParams ahp);
}
