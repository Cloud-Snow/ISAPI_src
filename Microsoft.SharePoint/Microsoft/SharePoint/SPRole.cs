using System;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, <see cref="T:Microsoft.SharePoint.SPRole" /> represented a site group and is maintained for backward compatibility.)</summary>
[Obsolete("Use the SPRoleDefinition class instead")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPRole : SPMember
{
	private string m_name;

	private SPRoleDefinition m_roleDef;

	private SPWeb m_web;

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Name property returned or set the name for the role and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the name.</returns>
	public string Name
	{
		get
		{
			return RoleDef.Name;
		}
		set
		{
			RoleDef.Name = value;
		}
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Users property returned the collection of users that belong to the role and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserCollection" /> object that represents the users.</returns>
	public SPUserCollection Users => new SPUserCollection(m_web, null, m_web, RoleDef, SPUserCollectionType.UCT_RoleUsers);

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Groups property returned the collection of groups that are assigned to the role and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroupCollection" /> object that represents the groups.</returns>
	public SPGroupCollection Groups => new SPGroupCollection(m_web, null, m_web, RoleDef, ownedGroups: false, SPGroupCollectionType.GRCT_GroupRole);

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Type property returned the type of the role is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleType" /> value that specifies the type of role.</returns>
	public SPRoleType Type => RoleDef.Type;

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Description property returned or set the description for the role and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the description.</returns>
	public string Description
	{
		get
		{
			return RoleDef.Description;
		}
		set
		{
			RoleDef.Description = value;
		}
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Xml property returned the role in XML format and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the role in XML format.</returns>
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

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the ID property returned the member ID for the role and is maintained for backward compatibility.)</summary>
	/// <returns>A 32-bit integer that specifies the member ID.</returns>
	public override int ID => RoleDef.Id;

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the PermissionMask property returned or set the permission mask for the role is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRights" /> value that specifies rights for the permission mask.</returns>
	public SPRights PermissionMask
	{
		get
		{
			return (SPRights)RoleDef.BasePermissions;
		}
		set
		{
			RoleDef.BasePermissions = SecurityUpgrade.ConvertSPRightsToSPBasePermissions(value, bDontRevoke: false);
		}
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the ParentWeb property returned the parent Web site for the role and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb ParentWeb => m_web;

	private SPRoleDefinition RoleDef
	{
		get
		{
			if (m_roleDef == null)
			{
				m_roleDef = m_web.RoleDefinitions[m_name];
			}
			return m_roleDef;
		}
	}

	internal SPRole(SPWeb web, string name)
	{
		m_web = web;
		m_name = name;
		SQM.DpIncrementOne(SQMDP.DATAID_SPROLECOUNT);
	}

	internal void GetXml(XmlTextWriter w)
	{
		w.WriteStartElement("Role");
		w.WriteAttributeString("ID", ID.ToString(CultureInfo.InvariantCulture));
		w.WriteAttributeString("Name", Name);
		w.WriteAttributeString("Description", Description);
		w.WriteAttributeString("Type", ((int)RoleDef.Type).ToString(CultureInfo.InvariantCulture));
		w.WriteEndElement();
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the ToString method returned the name of the role and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the name.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Name;
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Update method updated the database with changes made to the role and is maintained for backward compatibility.)</summary>
	public void Update()
	{
		RoleDef.Update();
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the AddUser method added the specified user to the role and is maintained for backward compatibility.)</summary>
	/// <param name="user"></param>
	public void AddUser(SPUser user)
	{
		AddPrincipal(user);
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the AddUser method added the user specified by user name, e-mail address, display name, and notes to the role and is maintained for backward compatibility.)</summary>
	/// <param name="loginName">A string that contains the user name (DOMAIN\User_Alias).</param>
	/// <param name="email"></param>
	/// <param name="name"></param>
	/// <param name="notes"></param>
	public void AddUser(string loginName, string email, string name, string notes)
	{
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(loginName, email, name, notes);
		sPRoleAssignment.RoleDefinitionBindings.Add(RoleDef);
		m_web.RoleAssignments.Add(sPRoleAssignment);
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the AddGroup method added the specified group to the role and is maintained for backward compatibility.)</summary>
	/// <param name="group"></param>
	public void AddGroup(SPGroup group)
	{
		AddPrincipal(group);
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the RemoveUser method removed the specified user from the role and is maintained for backward compatibility.)</summary>
	/// <param name="user"></param>
	public void RemoveUser(SPUser user)
	{
		RemovePrincipal(user);
	}

	/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the RemoveGroup method removed the specified group from the role and is maintained for backward compatibility.)</summary>
	/// <param name="group"></param>
	public void RemoveGroup(SPGroup group)
	{
		RemovePrincipal(group);
	}

	private void AddPrincipal(SPPrincipal principal)
	{
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(principal);
		sPRoleAssignment.RoleDefinitionBindings.Add(RoleDef);
		m_web.RoleAssignments.Add(sPRoleAssignment);
	}

	private void RemovePrincipal(SPPrincipal principal)
	{
		SPRoleAssignment assignmentByPrincipal = m_web.RoleAssignments.GetAssignmentByPrincipal(principal);
		assignmentByPrincipal.RoleDefinitionBindings.Remove(RoleDef);
		assignmentByPrincipal.Update();
	}
}
