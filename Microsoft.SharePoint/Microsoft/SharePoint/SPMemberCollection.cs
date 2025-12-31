using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>An abstract class encapsulating the behavior of user collections and group collections.  </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public abstract class SPMemberCollection : SPBaseCollection
{
	private bool m_preloadRoles;

	/// <summary>Store the Web site to which the collection belongs.</summary>
	protected SPWeb m_web;

	/// <summary>Store the role definition data as a two-dimensional array. </summary>
	protected object[,] m_arrRolesData;

	/// <summary>Store the number of role definitions.</summary>
	protected uint m_dwCountRoles;

	internal SPSecurableObject m_SecurableObject;

	/// <summary>Store the role definition to which the collection belongs.</summary>
	protected SPRoleDefinition m_role;

	/// <summary>Gets or sets a Boolean value that specifies whether to preload roles for users to increase performance.</summary>
	/// <returns>true to preload roles to increase performance; otherwise, false.</returns>
	public bool RetrieveAllRoles
	{
		get
		{
			return m_preloadRoles;
		}
		set
		{
			m_preloadRoles = value;
		}
	}

	/// <summary>Gets the Web site to which the collection belongs.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb Web => m_web;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPMemberCollection" /> class.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPMemberCollection()
	{
	}

	internal virtual void ClearAllVars()
	{
		m_dwCountRoles = 0u;
		m_arrRolesData = null;
		m_web.InvalidatePermsCollections();
	}
}
