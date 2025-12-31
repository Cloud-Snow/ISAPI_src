using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a user or group that can be assigned permissions in Windows SharePoint Services to control security.</summary>
[ClientCallableType(Name = "Principal", ServerTypeId = "{8a76e712-17a1-4a40-b2df-cca7c060d78f}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public abstract class SPPrincipal : SPMember
{
	/// <summary>Stores the Web site object.</summary>
	protected SPWeb m_web;

	internal SPSecurableObject m_SecurableObject;

	/// <summary>Stores the member data as a two-dimensional array.  </summary>
	protected object[,] m_arrMembersData;

	/// <summary>Contains the index into the <see cref="F:Microsoft.SharePoint.SPPrincipal.m_arrMembersData" /> array for the current member.</summary>
	protected uint m_index;

	/// <summary>Contains a Boolean value indicating whether the data is initialized.</summary>
	protected bool m_bDataInitialized;

	/// <summary>Gets the parent Web site for the principal.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site.</returns>
	public SPWeb ParentWeb => m_web;

	private SPRoleDefinitionBindingCollection RoleBindings
	{
		get
		{
			try
			{
				return m_web.RoleAssignments.GetAssignmentByPrincipal(this).RoleDefinitionBindings;
			}
			catch (ArgumentException)
			{
				return new SPRoleDefinitionBindingCollection();
			}
		}
	}

	/// <summary>Gets the collection of roles associated with the principal.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleCollection" /> object that represents the roles. </returns>
	[Obsolete("Use the SPRoleAssignment class instead")]
	public SPRoleCollection Roles => new SPRoleCollection(m_web, RoleBindings);

	[ClientCallable]
	internal abstract SPPrincipalType PrincipalType { get; }

	/// <summary>Gets or sets the name of the principal.</summary>
	/// <returns>A string that contains the name of the principal.</returns>
	[ClientCallable(Name = "Title")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	public abstract string Name { get; set; }

	[ClientCallable]
	public abstract string LoginName { get; }

	[ClientCallable(Name = "Id")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxValue, Value = 2147483647u)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = 1)]
	public override int ID => 0;

	[ClientCallable]
	public virtual bool IsHiddenInUI => false;

	internal SPPrincipal(SPWeb web, SPSecurableObject scope, object[,] arrMembersData, uint index)
	{
		if (web == null)
		{
			throw new ArgumentException();
		}
		m_web = web;
		m_SecurableObject = scope;
		m_index = index;
		m_arrMembersData = arrMembersData;
		m_bDataInitialized = arrMembersData != null;
	}

	/// <summary>Initializes the member.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected abstract void InitMember();

	/// <param name="fieldIndex"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected object GetField(uint fieldIndex)
	{
		if (!m_bDataInitialized)
		{
			InitMember();
		}
		if (m_arrMembersData == null)
		{
			throw new ArgumentException();
		}
		if (fieldIndex > m_arrMembersData.GetUpperBound(0))
		{
			return null;
		}
		return m_arrMembersData[fieldIndex, m_index];
	}

	/// <param name="fieldIndex"></param>
	/// <param name="value"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void SetField(uint fieldIndex, object value)
	{
		if (!m_bDataInitialized)
		{
			InitMember();
		}
		if (m_arrMembersData == null)
		{
			throw new ArgumentException();
		}
		m_arrMembersData[fieldIndex, m_index] = value;
	}
}
