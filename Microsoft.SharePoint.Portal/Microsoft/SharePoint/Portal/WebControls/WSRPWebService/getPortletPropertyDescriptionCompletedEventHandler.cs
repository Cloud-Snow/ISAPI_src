using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
/// <param name="sender"></param>
/// <param name="e"></param>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public delegate void getPortletPropertyDescriptionCompletedEventHandler(object sender, getPortletPropertyDescriptionCompletedEventArgs e);
