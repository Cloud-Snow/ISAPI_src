using System;
using System.Web;

namespace Microsoft.SharePoint;

internal class SPSecurableObjectImpl
{
	private SPWeb m_web;

	private SPSecurableObject m_parent;

	private Guid m_guid;

	private string m_strObjectId;

	private bool m_bHasUniquePerm;

	private string m_strListName;

	private SPObjectType m_objectType;

	private SPRoleAssignmentCollection m_roleAssignments;

	internal Guid ScopeId => m_guid;

	internal string ObjectId => m_strObjectId;

	internal SPObjectType ObjectType => m_objectType;

	internal SPRoleAssignmentCollection RoleAssignments
	{
		get
		{
			if (m_roleAssignments == null)
			{
				m_roleAssignments = new SPRoleAssignmentCollection(m_web, m_parent, m_guid);
			}
			return m_roleAssignments;
		}
	}

	internal bool HasUniqueRoleAssignments => m_bHasUniquePerm;

	internal SPRoleDefinitionBindingCollection AllRolesForCurrentUser => m_web.GetAllRolesForCurrentUserAtScope(m_guid);

	private void RevertRoleInheritance(bool copyRoleAssignments, bool clearSubScopes)
	{
		if (m_objectType == SPObjectType.Web && m_web.IsDirty)
		{
			throw new InvalidOperationException(SPResource.GetString("SPWebHasUnCommittedChange"));
		}
		if (m_strListName != null)
		{
			SPSecurity.SetListInHttpContext(HttpContext.Current, m_strListName);
		}
		m_web.Request.ResetSecurityScope(m_web.Url, (uint)m_objectType, m_strObjectId, Guid.Empty, !m_bHasUniquePerm, copyRoleAssignments, clearSubScopes, out m_guid, out var _);
		m_bHasUniquePerm = !m_bHasUniquePerm;
		m_roleAssignments = null;
		if (m_bHasUniquePerm && m_objectType == SPObjectType.Item)
		{
			((SPListItem)m_parent).ParentList.DirtyProps();
		}
		if (m_objectType == SPObjectType.Web)
		{
			m_web.Invalidate();
		}
		else if (m_objectType == SPObjectType.List)
		{
			m_web.Request.ClearListCache();
		}
	}

	internal SPSecurableObjectImpl(SPWeb web, SPSecurableObject parent, Guid guidScopeId, string objectId, bool hasUniquePerm, SPObjectType objType, string listName)
	{
		m_web = web;
		m_parent = parent;
		m_guid = guidScopeId;
		m_strObjectId = objectId;
		m_bHasUniquePerm = hasUniquePerm;
		m_strListName = listName;
		m_objectType = objType;
	}

	internal void ResetRoleInheritance()
	{
		if (m_bHasUniquePerm)
		{
			RevertRoleInheritance(copyRoleAssignments: true, clearSubScopes: false);
		}
	}

	internal void BreakRoleInheritance(bool copyRoleAssignments, bool clearSubscopes)
	{
		if (!m_bHasUniquePerm)
		{
			RevertRoleInheritance(copyRoleAssignments, clearSubscopes);
		}
	}

	internal void BreakRoleDefinitionsInheritance(bool CopyRoleDefinitions, bool KeepRoleAssignments)
	{
		if (m_parent != m_web)
		{
			throw new ArgumentException();
		}
		if (m_web.IsRootWeb)
		{
			throw new SPException(SPResource.GetString("CannotChangeRootwebPerm", m_web.Url));
		}
		if (!m_web.HasUniqueRoleDefinitions)
		{
			if (!CopyRoleDefinitions && KeepRoleAssignments)
			{
				throw new ArgumentException();
			}
			m_web.Request.BreakRoleDefsInheritance(m_web.Url, CopyRoleDefinitions, KeepRoleAssignments, out m_guid);
			m_bHasUniquePerm = true;
			m_web.Invalidate();
			m_roleAssignments = null;
		}
	}
}
