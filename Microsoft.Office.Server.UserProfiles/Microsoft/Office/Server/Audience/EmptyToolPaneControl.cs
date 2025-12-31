using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Audience;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EmptyToolPaneControl : WebControl, IToolPaneControl
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string Text
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public EmptyToolPaneControl()
	{
	}
}
