using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents the base class for the <see cref="T:Microsoft.SharePoint.SPUser" /> and <see cref="T:Microsoft.SharePoint.SPGroup" /> classes. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public abstract class SPMember
{
	/// <summary>Gets the member ID for the user or group. </summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public abstract int ID { get; }

	internal SPMember()
	{
	}
}
