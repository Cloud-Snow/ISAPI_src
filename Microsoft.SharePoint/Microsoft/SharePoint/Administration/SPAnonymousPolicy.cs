namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies a security policy to use for anonymous users</summary>
public enum SPAnonymousPolicy
{
	/// <summary>Do not specify rights for anonymous users.</summary>
	None,
	/// <summary>Deny write permission to anonymous users.</summary>
	DenyWrite,
	/// <summary>Deny all rights to anonymous users.</summary>
	DenyAll
}
