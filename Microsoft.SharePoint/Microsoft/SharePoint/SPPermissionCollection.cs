using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, <see cref="T:Microsoft.SharePoint.SPRole" /> represented a collection of <see cref="T:Microsoft.SharePoint.SPPermission" /> objects and is maintained for backward compatibility.)</summary>
[Obsolete("Use the SPRoleAssignmentCollection class instead")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPPermissionCollection : SPBaseCollection
{
	internal enum PermFields
	{
		SiteID = 0,
		WebID = 1,
		MemberID = 2,
		Mask = 3,
		MemberIsUser = 4,
		MemberGlobal = 5,
		MaxPermDescription = 6,
		UserID = 6,
		UserSID = 7,
		UserName = 8,
		UserLogin = 9,
		UserEmail = 10,
		UserNotes = 11,
		UserSiteAdmin = 12,
		UserDomainGroup = 13,
		GroupID = 14,
		GroupName = 15,
		GroupDescription = 16,
		GroupOwnerID = 17,
		GroupOwnerIsUser = 18,
		GroupType = 19,
		Mask64Low = 20,
		Mask64High = 21,
		Max = 22
	}

	private SPWeb m_web;

	private ISecurableObject m_TargetObject;

	private bool m_fInherited;

	private uint m_dwCount;

	private object[,] m_arrPermsData;

	private bool m_bPermsDataInitialized;

	internal override bool IsDirty => !m_bPermsDataInitialized;

	/// <summary>Gets the number of permissions in the collection.</summary>
	/// <returns>A 32-bit integer that specifies the number of permissions.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (!m_bPermsDataInitialized)
			{
				InitPermissions();
			}
			return (int)m_dwCount;
		}
	}

	/// <summary>Gets the permission object with the specified member from the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPPermissionCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPPermission" /> object that represents the permission.</returns>
	/// <param name="member">An <see cref="T:Microsoft.SharePoint.SPMember" /> object that specifies the member.</param>
	public SPPermission this[SPMember member]
	{
		get
		{
			if (!m_bPermsDataInitialized)
			{
				InitPermissions();
			}
			return new SPPermission(m_web, this, m_arrPermsData, FindPerm(PermFields.MemberID, member.ID));
		}
	}

	/// <summary>Gets the permission object at the specified index in the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPPermissionCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPPermission" /> object that represents the permission.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPPermission this[int index]
	{
		get
		{
			if (!m_bPermsDataInitialized)
			{
				InitPermissions();
			}
			if (index >= 0 && index < m_dwCount && m_dwCount != 0)
			{
				return new SPPermission(m_web, this, m_arrPermsData, (uint)index);
			}
			throw new ArgumentOutOfRangeException();
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the collection is inherited from the parent object.</summary>
	/// <returns>true if the permissions are inherited; otherwise, false.</returns>
	public bool Inherited
	{
		get
		{
			if (!m_bPermsDataInitialized)
			{
				InitPermissions();
			}
			return m_fInherited;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether request for access is enabled for a list.</summary>
	/// <returns>true if request for access is enabled for the list; otherwise, false.</returns>
	public bool RequestAccess
	{
		get
		{
			if (m_TargetObject is SPWeb)
			{
				if (!m_web.HasUniqueRoleAssignments)
				{
					throw new SPException(SPResource.GetString("RequestAccessUniqueWebs"));
				}
				return m_web.RequestAccessEnabled;
			}
			if (m_TargetObject is SPList)
			{
				return ((SPList)m_TargetObject).RequestAccessEnabled;
			}
			throw new ArgumentException();
		}
		set
		{
			if (m_web.Site.WebApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts)
			{
				throw new NotSupportedException();
			}
			if (m_TargetObject is SPWeb)
			{
				throw new SPException(SPResource.GetString("NoSetReqAccWeb"));
			}
			if (m_TargetObject is SPList)
			{
				((SPList)m_TargetObject).RequestAccessEnabled = value;
				return;
			}
			throw new ArgumentException();
		}
	}

	/// <summary>Gets or sets whether request for access is enabled for a site and specifies the e-mail address to which requests are sent.</summary>
	/// <returns>A string that contains the e-mail address. If set to an empty string, request for access to the site is not enabled.</returns>
	public string RequestAccessEmail
	{
		get
		{
			if (m_TargetObject is SPWeb)
			{
				if (!m_web.HasUniqueRoleAssignments)
				{
					throw new SPException(SPResource.GetString("RequestAccessUniqueWebs"));
				}
				return m_web.RequestAccessEmail;
			}
			if (m_TargetObject is SPList)
			{
				SPList sPList = (SPList)m_TargetObject;
				sPList.CheckPermissions(SPBasePermissions.EnumeratePermissions);
				return sPList.ParentWeb.RequestAccessEmail;
			}
			throw new ArgumentException();
		}
		set
		{
			if (!(m_TargetObject is SPWeb))
			{
				throw new SPException(SPResource.GetString("RequestAccessWebOnly"));
			}
			m_web.RequestAccessEmail = value;
		}
	}

	/// <summary>Gets the collection of permissions in XML format.</summary>
	/// <returns>A string that contains the XML representation of the collection.</returns>
	public string Xml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetXml(sPXmlTextWriter);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	/// <summary>Gets the collection of permissions in XML format.</summary>
	/// <returns>A string that contains the XML representation of the collection.</returns>
	public string Xml2
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetXml2(sPXmlTextWriter);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	/// <summary>Gets the parent object for the collection of permissions, which can be a list or a site.</summary>
	/// <returns>An object that represents the parent object for the collection.</returns>
	public object Parent => m_TargetObject;

	internal SPPermissionCollection(SPWeb web, object TargetObject)
	{
		if (web == null)
		{
			throw new ArgumentException();
		}
		m_web = web;
		m_TargetObject = (ISecurableObject)TargetObject;
		m_dwCount = 0u;
		m_arrPermsData = null;
		m_bPermsDataInitialized = false;
		SQM.DpIncrementOne(SQMDP.DATAID_SPPERMISSIONCOLLECTIONCOUNT);
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		if (!m_bPermsDataInitialized)
		{
			InitPermissions();
		}
	}

	internal void GetXml(XmlTextWriter w)
	{
		Undirty();
		w.WriteStartElement("Permissions");
		for (int i = 0; i < m_dwCount; i++)
		{
			this[i].GetXml(w);
		}
		w.WriteEndElement();
	}

	internal void GetXml2(XmlTextWriter w)
	{
		Undirty();
		if (m_TargetObject is SPWeb)
		{
			SPRoleDefinitionCollection roleDefinitions = m_web.RoleDefinitions;
			w.WriteStartElement("Permissions");
			for (int i = 0; i < roleDefinitions.Count; i++)
			{
				SPRoleDefinition sPRoleDefinition = roleDefinitions[i];
				w.WriteStartElement("Permission");
				w.WriteAttributeString("MemberID", sPRoleDefinition.Id.ToString(CultureInfo.InvariantCulture));
				w.WriteAttributeString("Mask", ((int)sPRoleDefinition.BasePermissions).ToString(CultureInfo.InvariantCulture));
				w.WriteAttributeString("MemberIsUser", "False");
				w.WriteAttributeString("MemberGlobal", "False");
				w.WriteAttributeString("RoleName", sPRoleDefinition.Name);
				w.WriteEndElement();
			}
			w.WriteEndElement();
		}
		else
		{
			w.WriteStartElement("Permissions");
			for (int j = 0; j < m_dwCount; j++)
			{
				this[j].GetXml(w);
			}
			w.WriteEndElement();
		}
	}

	internal SPRoleDefinition FindRoleDef(SPRights perm)
	{
		SPRoleDefinition sPRoleDefinition = null;
		SPBasePermissions sPBasePermissions = SecurityUpgrade.ConvertSPRightsToSPBasePermissions(perm, bDontRevoke: false);
		bool flag = m_TargetObject is SPList;
		bool bDocLib = false;
		int num = -1;
		if (flag)
		{
			bDocLib = ((SPList)m_TargetObject).BaseType == SPBaseType.DocumentLibrary;
		}
		num = SecurityUpgrade.IdRoleMatch((uint)perm, flag, bDocLib);
		if (num != -1)
		{
			foreach (SPRoleDefinition roleDefinition in m_web.RoleDefinitions)
			{
				if (num == roleDefinition.Id)
				{
					sPRoleDefinition = roleDefinition;
					break;
				}
			}
		}
		if (sPRoleDefinition == null)
		{
			foreach (SPRoleDefinition roleDefinition2 in m_web.RoleDefinitions)
			{
				if (sPBasePermissions == roleDefinition2.BasePermissions)
				{
					sPRoleDefinition = roleDefinition2;
					break;
				}
			}
		}
		if (sPRoleDefinition == null)
		{
			Guid guid = Guid.NewGuid();
			if (!m_web.HasUniqueRoleDefinitions)
			{
				m_web.RoleDefinitions.BreakInheritance(CopyRoleDefinitions: true, KeepRoleAssignments: true);
			}
			sPRoleDefinition = new SPRoleDefinition();
			sPRoleDefinition.Name = SPResource.GetString("AutoCreatedRoleName", guid.ToString());
			sPRoleDefinition.Description = SPResource.GetString("AutoCreatedRoleDescription");
			sPRoleDefinition.BasePermissions = sPBasePermissions;
			m_web.RoleDefinitions.Add(sPRoleDefinition);
			sPRoleDefinition = m_web.RoleDefinitions[sPRoleDefinition.Name];
		}
		return sPRoleDefinition;
	}

	private SPRoleAssignment FindRoleAssignment(SPPrincipal principal)
	{
		try
		{
			return m_TargetObject.RoleAssignments.GetAssignmentByPrincipal(principal);
		}
		catch (ArgumentException)
		{
			return new SPRoleAssignment(principal);
		}
	}

	private void AddRoleAssignment(SPRoleAssignment assignment, SPRoleDefinition roledef)
	{
		if (!assignment.RoleDefinitionBindings.Contains(roledef))
		{
			assignment.RoleDefinitionBindings.Add(roledef);
			if (!m_TargetObject.HasUniqueRoleAssignments)
			{
				m_TargetObject.BreakRoleInheritance(copyRoleAssignments: true);
			}
			m_TargetObject.RoleAssignments.Add(assignment);
		}
	}

	private void AddPrincipal(SPPrincipal principal, SPRoleDefinition roledef)
	{
		SPRoleAssignment assignment = FindRoleAssignment(principal);
		AddRoleAssignment(assignment, roledef);
	}

	private void ChangeRoleDefinition(SPWeb web, SPRole role)
	{
		if (!web.HasUniqueRoleDefinitions)
		{
			return;
		}
		SPRoleDefinitionCollection roleDefinitions = web.RoleDefinitions;
		foreach (SPRoleDefinition item in roleDefinitions)
		{
			if (item.Id == role.ID)
			{
				item.BasePermissions = (SPBasePermissions)role.PermissionMask;
				item.Update();
			}
		}
	}

	/// <summary>Creates a permission object with the specified member and permissions in the collection.</summary>
	/// <param name="member">An <see cref="T:Microsoft.SharePoint.Member" /> object that represents the member.</param>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPRights" /> value that specifies the permissions.</param>
	public void Add(SPMember member, SPRights permissionMask)
	{
		SPRoleDefinition sPRoleDefinition = null;
		if (member is SPPrincipal)
		{
			sPRoleDefinition = FindRoleDef(permissionMask);
			AddPrincipal((SPPrincipal)member, sPRoleDefinition);
		}
		else
		{
			SPRole sPRole = (SPRole)member;
			if (m_TargetObject is SPWeb)
			{
				ChangeRoleDefinition((SPWeb)m_TargetObject, sPRole);
			}
			else if (m_TargetObject is SPList)
			{
				sPRoleDefinition = FindRoleDef(permissionMask);
				foreach (SPUser user in sPRole.Users)
				{
					AddPrincipal(user, sPRoleDefinition);
				}
				foreach (SPGroup group in sPRole.Groups)
				{
					AddPrincipal(group, sPRoleDefinition);
				}
			}
		}
		ClearAllVars();
	}

	/// <summary>Removes from the collection the permission that is associated with the specified member.</summary>
	/// <param name="member">An <see cref="T:Microsoft.SharePoint.SPMember" /> object that contains the member to remove.</param>
	public void Remove(SPMember member)
	{
		RemovePermission(member.ID);
	}

	/// <summary>Removes the permission object at the given index in the collection.</summary>
	/// <param name="index">A 32-bit integer that specifies the index of the object to remove.</param>
	public void Remove(int index)
	{
		if (!m_bPermsDataInitialized)
		{
			InitPermissions();
		}
		if (index >= 0 && index < m_dwCount && m_dwCount != 0)
		{
			RemovePermission((int)m_arrPermsData[2u, (uint)index]);
			return;
		}
		throw new ArgumentOutOfRangeException();
	}

	private void RemovePermission(int id)
	{
		ISecurableObject targetObject = m_TargetObject;
		targetObject.BreakRoleInheritance(copyRoleAssignments: true);
		targetObject.RoleAssignments.RemoveById(id);
		m_fInherited = false;
		ClearAllVars();
	}

	/// <summary>Resets the permissions inherited from the parent object.</summary>
	public void ResetPermissions()
	{
		ISecurableObject targetObject = m_TargetObject;
		targetObject.ResetRoleInheritance();
		ClearAllVars();
	}

	/// <summary>Adds users and their permissions to a list, modifies the permissions of users for a list, modifies the permissions of an existing group for a list, or modifies the permissions of an existing role for a site.</summary>
	/// <param name="addUsersInfo">An <see cref="T:Microsoft.SharePoint.SPUserInfo" /> array that specifies information about users, including user names, e-mail addresses, display names, and notes about the users.</param>
	/// <param name="addUsersPermissions">An <see cref="T:Microsoft.SharePoint.SPRights" /> array that specifies permissions for a user.</param>
	/// <param name="addGroupsNames">A string array that specifies group names.</param>
	/// <param name="addGroupsPermissions">An <see cref="T:Microsoft.SharePoint.SPRights" /> array that specifies permissions for a group.</param>
	/// <param name="addRolesNames">A string array that specifies role names.</param>
	/// <param name="addRolesPermissions">An <see cref="T:Microsoft.SharePoint.SPRights" /> array that specifies permissions for a role.</param>
	public void AddCollection(SPUserInfo[] addUsersInfo, SPRights[] addUsersPermissions, string[] addGroupsNames, SPRights[] addGroupsPermissions, string[] addRolesNames, SPRights[] addRolesPermissions)
	{
		bool flag = false;
		if (addUsersInfo != null && addUsersPermissions != null)
		{
			for (int i = 0; i < addUsersInfo.Length; i++)
			{
				SPRoleAssignment assignment = new SPRoleAssignment(addUsersInfo[i].LoginName, addUsersInfo[i].Name, addUsersInfo[i].Email, addUsersInfo[i].Notes);
				SPRoleDefinition roledef = FindRoleDef(addUsersPermissions[i]);
				AddRoleAssignment(assignment, roledef);
			}
		}
		if (addGroupsNames != null && addGroupsPermissions != null)
		{
			for (int i = 0; i < addGroupsNames.Length; i++)
			{
				try
				{
					SPGroup member = m_web.SiteGroups[addGroupsNames[i]];
					Add(member, addGroupsPermissions[i]);
				}
				catch (SPException)
				{
				}
			}
		}
		if (addRolesNames != null && addRolesPermissions != null)
		{
			for (int i = 0; i < addRolesNames.Length; i++)
			{
				try
				{
					SPRole member2 = m_web.Roles[addRolesNames[i]];
					Add(member2, addRolesPermissions[i]);
				}
				catch (ArgumentException)
				{
				}
			}
		}
		if (flag)
		{
			m_web.Update();
			ClearAllVars();
		}
	}

	/// <summary>Removes the permissions represented by an integer array of member IDs from the collection.</summary>
	/// <param name="removeIds">A 32-bit integer array that specifies an array of member IDs.</param>
	public void RemoveCollection(int[] removeIds)
	{
		ISecurableObject targetObject = m_TargetObject;
		targetObject.RoleAssignments.RemoveMembers(removeIds, -1);
		m_fInherited = false;
		ClearAllVars();
	}

	/// <summary>Verifies whether the current user has the specified permissions for the list or site and, if not, throws an Access Denied exception. </summary>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPRights" /> value that specifies the rights.</param>
	public void CheckPermissions(SPRights permissionMask)
	{
		m_TargetObject.CheckPermissions((SPBasePermissions)permissionMask);
	}

	/// <summary>Returns a value that indicates whether the current user has the specified permissions.</summary>
	/// <returns>true if the current user has the specified permissions; otherwise, raises an access-denied exception and prompts the user for authentication.</returns>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPRights" /> value that specifies the permissions.</param>
	public bool DoesUserHavePermissions(SPRights permissionMask)
	{
		return m_TargetObject.DoesUserHavePermissions((SPBasePermissions)permissionMask);
	}

	private void InitPermissions()
	{
		uint pdwColCount = 0u;
		uint pdwRowCount = 0u;
		object pvarDataSet = null;
		bool pbHasInheritedPermissions;
		if (m_TargetObject is SPWeb)
		{
			m_web.Request.GetPermissionsDataAsSafeArray(m_web.Url, 0u, null, out pdwColCount, out pdwRowCount, out pvarDataSet, out pbHasInheritedPermissions);
		}
		else
		{
			if (!(m_TargetObject is SPList))
			{
				throw new ArgumentException();
			}
			SPSecurity.SetListInHttpContext(HttpContext.Current, ((SPList)m_TargetObject).InternalName);
			m_web.Request.GetPermissionsDataAsSafeArray(m_web.Url, 1u, ((SPList)m_TargetObject).ID.ToString("B").ToUpper(CultureInfo.InvariantCulture), out pdwColCount, out pdwRowCount, out pvarDataSet, out pbHasInheritedPermissions);
		}
		m_arrPermsData = (object[,])pvarDataSet;
		m_dwCount = pdwRowCount;
		m_fInherited = !pbHasInheritedPermissions;
		m_bPermsDataInitialized = true;
	}

	private void ClearAllVars()
	{
		m_dwCount = 0u;
		m_arrPermsData = null;
		m_bPermsDataInitialized = false;
		m_web.InvalidatePermsCollections();
	}

	internal uint FindPerm(PermFields field, int iSearchValue)
	{
		for (uint num = 0u; num < m_dwCount; num++)
		{
			if ((int)m_arrPermsData[(uint)field, num] == iSearchValue)
			{
				return num;
			}
		}
		throw new SPException(SPResource.GetString("CannotFindPermission"));
	}
}
