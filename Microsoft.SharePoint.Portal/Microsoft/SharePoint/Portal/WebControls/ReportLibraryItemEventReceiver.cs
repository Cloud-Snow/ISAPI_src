using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ReportLibraryItemEventReceiver : SPItemEventReceiver
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void ItemUpdating(SPItemEventProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void ItemDeleting(SPItemEventProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ReportLibraryItemEventReceiver()
	{
	}
}
