using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a collection of calendar items.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPCalendarItemCollection : ArrayList
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.SPCalendarItemCollection" /> class.</summary>
	public SPCalendarItemCollection()
	{
	}
}
