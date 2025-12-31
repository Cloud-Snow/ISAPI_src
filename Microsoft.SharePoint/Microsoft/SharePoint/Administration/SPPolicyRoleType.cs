namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies a policy role type to apply globally in a SharePoint Web application to a user or group.</summary>
public enum SPPolicyRoleType
{
	/// <summary>No role type assigned.</summary>
	None,
	/// <summary>Deny all rights.</summary>
	DenyAll,
	/// <summary>Deny write permissions.</summary>
	DenyWrite,
	/// <summary>Grant full read permissions.</summary>
	FullRead,
	/// <summary>Grant full control.</summary>
	FullControl
}
