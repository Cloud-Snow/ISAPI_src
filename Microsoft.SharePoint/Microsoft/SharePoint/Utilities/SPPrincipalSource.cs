using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies the source of the current principal.</summary>
[ClientCallableType(Name = "PrincipalSource", ServerTypeId = "{fb45d8db-3caf-4062-b9e7-6b0b6c6c4d7d}")]
[Flags]
[SubsetCallableType]
public enum SPPrincipalSource
{
	/// <summary>Do not specify a source.</summary>
	None = 0,
	/// <summary>Use the user information list as the source.</summary>
	UserInfoList = 1,
	/// <summary>Use Windows as the source.</summary>
	Windows = 2,
	/// <summary>Use the membership provider as the source.</summary>
	MembershipProvider = 4,
	/// <summary>Use the role provider as the source</summary>
	RoleProvider = 8,
	/// <summary>Use all sources.</summary>
	All = 0xF
}
