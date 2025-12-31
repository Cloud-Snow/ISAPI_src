using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class CustomQueryControl : UserControl
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public abstract Hashtable Query { get; set; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected CustomQueryControl()
	{
	}
}
