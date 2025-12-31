using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the scope for a user resource (<see cref="T:Microsoft.SharePoint.SPUserResource" />).</summary>
[ClientCallableType(Name = "UserResourceScope", ServerTypeId = "{159F28D2-02D4-4295-A365-1C9A2C65D4EC}")]
[SubsetCallableType]
public enum SPResourceScope
{
	/// <summary>Web site scope.</summary>
	Web,
	/// <summary>List scope.</summary>
	List
}
