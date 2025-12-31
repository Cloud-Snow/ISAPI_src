using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Exposes the role assignments for an object and manages the permissions of the object.</summary>
[Obsolete("Use the SPSecurableObject class instead")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISecurableObject
{
	/// <summary>Gets the role assignments for a uniquely securable object type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleAssignmentCollection" /> object that represents the role assignments.</returns>
	SPRoleAssignmentCollection RoleAssignments { get; }

	/// <summary>Gets a Boolean value indicating whether the object has unique security or inherits its role assignments from a parent object.</summary>
	/// <returns>true if the object has unique security; otherwise, false.</returns>
	bool HasUniqueRoleAssignments { get; }

	/// <summary>Gets the current user's effective base permissions on the object, including group membership and policies.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that indicates the base permissions.</returns>
	SPBasePermissions EffectiveBasePermissions { get; }

	/// <summary>Gets an opaque object representing the raw access control list (ACL) information of the securable object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents the raw ACL information.</returns>
	SPReusableAcl ReusableAcl { get; }

	/// <summary>Gets the first unique ancestor for the object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.ISecurableObject" /> interface that represents the first unique ancestor.</returns>
	ISecurableObject FirstUniqueAncestor { get; }

	/// <summary>Gets all the role definitions for the current user.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinitionBindingCollection" /> object that represents the role definitions.</returns>
	SPRoleDefinitionBindingCollection AllRolesForCurrentUser { get; }

	/// <summary>Checks the permissions for a given set of rights.</summary>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies a set of rights to check.</param>
	void CheckPermissions(SPBasePermissions permissionMask);

	/// <summary>Checks the permissions of the user for a given set of rights.</summary>
	/// <returns>true if the permissions of the user include the set of rights; otherwise, false.</returns>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies a set of rights to check.</param>
	bool DoesUserHavePermissions(SPBasePermissions permissionMask);

	/// <summary>Removes the local role assignments and reverts to role assignments from the parent object.</summary>
	void ResetRoleInheritance();

	/// <summary>Creates unique role assignments for the object.</summary>
	/// <param name="CopyRoleAssignments">true to copy the role assignments from the parent object; if false, the role assignments are empty except for the current user.</param>
	void BreakRoleInheritance(bool copyRoleAssignments);
}
