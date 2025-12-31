using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "SecurableObject", ServerTypeId = "{1B1BF348-994E-44FD-823F-0748F5AD94C8}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.UnsupportedSPType, ExcludeInterface = typeof(ISecurableObject))]
[SubsetCallableType]
public abstract class SPSecurableObject : ISecurableObject
{
	internal abstract SPSecurableObjectImpl SecurableObjectImpl { get; }

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public virtual SPRoleAssignmentCollection RoleAssignments => SecurableObjectImpl.RoleAssignments;

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	public virtual bool HasUniqueRoleAssignments => SecurableObjectImpl.HasUniqueRoleAssignments;

	public virtual SPRoleDefinitionBindingCollection AllRolesForCurrentUser => SecurableObjectImpl.AllRolesForCurrentUser;

	public abstract SPBasePermissions EffectiveBasePermissions { get; }

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public abstract SPReusableAcl ReusableAcl { get; }

	[Obsolete("Use FirstUniqueAncestorSecurableObject instead")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public ISecurableObject FirstUniqueAncestor => FirstUniqueAncestorSecurableObject;

	[ClientCallableProperty]
	public abstract SPSecurableObject FirstUniqueAncestorSecurableObject { get; }

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPSecurableObject()
	{
	}

	[ClientCallableExceptionConstraint(FixedId = "1", Condition = "There are uncommited changes for the Site object and this method is called.", ErrorType = typeof(InvalidOperationException))]
	[ClientCallable]
	public virtual void ResetRoleInheritance()
	{
		SecurableObjectImpl.ResetRoleInheritance();
	}

	public virtual void BreakRoleInheritance(bool copyRoleAssignments)
	{
		BreakRoleInheritance(copyRoleAssignments, clearSubscopes: false);
	}

	public virtual bool DoesUserHavePermissions(SPBasePermissions permissionMask)
	{
		if (permissionMask == SPBasePermissions.EmptyMask)
		{
			return true;
		}
		return (EffectiveBasePermissions & permissionMask) == permissionMask;
	}

	public virtual void CheckPermissions(SPBasePermissions permissionMask)
	{
		if (!DoesUserHavePermissions(permissionMask))
		{
			ULS.SendTraceTag(2409236u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "Permission check failed. asking for 0x{0:x}, have 0x{1:x}", (ulong)permissionMask, (ulong)EffectiveBasePermissions);
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
	}

	internal abstract SPReusableAcl GetReusableAcl(bool requirePermissionCheck, bool useCache);

	[ClientCallableExceptionConstraint(FixedId = "System.InvalidOperationException$0", ErrorType = typeof(InvalidOperationException), Condition = "There are uncommitted changes for this securable object when this method is called.", ErrorCode = 0)]
	[ClientCallable]
	public virtual void BreakRoleInheritance(bool copyRoleAssignments, bool clearSubscopes)
	{
		SecurableObjectImpl.BreakRoleInheritance(copyRoleAssignments, clearSubscopes);
	}

	public abstract SPBasePermissions GetUserEffectivePermissions(string userName);

	internal abstract SPBasePermissions GetUserEffectivePermissionsOptimized(SPUser user);

	public abstract SPPermissionInfo GetUserEffectivePermissionInfo(string userName);
}
