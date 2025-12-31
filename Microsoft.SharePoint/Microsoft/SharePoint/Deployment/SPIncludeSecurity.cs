namespace Microsoft.SharePoint.Deployment;

/// <summary>Contains values that describe the user and group information to include during an export or import operation. </summary>
public enum SPIncludeSecurity
{
	/// <summary>(Default) No user or group information is migrated.</summary>
	None,
	/// <summary>Includes user memberships and role assignments such as out of the box roles like Web Designer, or any custom roles that extend from the out of the box roles. The ACL for each object is migrated. No user information defined in the DAP or LDAP servers is included.</summary>
	WssOnly,
	/// <summary>Includes user memberships and role assignments such as out of the box roles like Web Designer, or any custom roles that extend from the out of the box roles. The ACL for each object is migrated. In addition, user information defined in the DAP or LDAP servers is included. </summary>
	All
}
