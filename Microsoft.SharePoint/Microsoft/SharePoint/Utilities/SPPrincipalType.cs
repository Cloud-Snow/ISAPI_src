using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies the principal type.</summary>
[ClientCallableType(Name = "PrincipalType", ServerTypeId = "{c74ae150-6b15-4584-8d21-190f8560e84c}")]
[Flags]
[SubsetCallableType]
public enum SPPrincipalType
{
	/// <summary>No principal type.</summary>
	None = 0,
	/// <summary>A user principal type.</summary>
	User = 1,
	/// <summary>A distribution list principal type.</summary>
	DistributionList = 2,
	/// <summary>A security group principal type.</summary>
	SecurityGroup = 4,
	/// <summary>A SharePoint group principal type.</summary>
	SharePointGroup = 8,
	/// <summary>All principal types.</summary>
	All = 0xF
}
