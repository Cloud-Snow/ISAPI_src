using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ListItemWrapper
{
	internal abstract SPListItem ListItem { get; }

	internal abstract void Initialize(SPListItem listItem);

	internal abstract void Initialize(SPListItem listItem, bool isNew);

	/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code.</summary>
	protected ListItemWrapper()
	{
	}
}
