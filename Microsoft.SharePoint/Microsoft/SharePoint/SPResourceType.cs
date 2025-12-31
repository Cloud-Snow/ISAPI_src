using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of string that is used for a user resource (<see cref="T:Microsoft.SharePoint.SPUserResource" />).</summary>
[ClientCallableType(Name = "UserResourceType", ServerTypeId = "{2D547585-ED67-4CB5-836F-E860F2B283CA}")]
[SubsetCallableType]
public enum SPResourceType
{
	/// <summary>A single line string with less than 256 characters.</summary>
	SingleLine,
	/// <summary>A multi-line string with more than 256 characters.</summary>
	MultiLine
}
