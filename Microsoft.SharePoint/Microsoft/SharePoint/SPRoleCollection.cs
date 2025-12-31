using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, <see cref="T:Microsoft.SharePoint.SPRoleCollection" /> represented a collection of <see cref="T:Microsoft.SharePoint.SPRole" /> objects and is maintained for backward compatibility.)</summary>
[Obsolete("Use the SPRoleDefinitionCollection class instead")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPRoleCollection : SPBaseCollection
{
	private SPWeb m_web;

	private SPRoleDefinitionCollection m_roleDefs;

	private SPRoleDefinitionBindingCollection m_roleBindings;

	internal override bool IsDirty
	{
		get
		{
			if (m_roleDefs != null)
			{
				return m_roleDefs.IsDirty;
			}
			return m_roleBindings.IsDirty;
		}
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Count property returned the number of roles in the collection and is maintained for backward compatibility.). </summary>
	/// <returns>A 32-bit integer that indicates the number of roles.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (m_roleDefs != null)
			{
				return m_roleDefs.Count;
			}
			return m_roleBindings.Count;
		}
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Item property returned the role object with the specified name from the collection and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRole" /> object that represents the role.</returns>
	/// <param name="name">A string that contains the name.</param>
	public SPRole this[string name]
	{
		get
		{
			if (m_roleDefs != null)
			{
				return new SPRole(m_web, m_roleDefs[name].Name);
			}
			throw new ArgumentException();
		}
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Item property returned the role object at the specified index in the collection and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRole" /> object that represents the role.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPRole this[int index]
	{
		get
		{
			if (m_roleDefs != null)
			{
				return new SPRole(m_web, m_roleDefs[index].Name);
			}
			return new SPRole(m_web, m_roleBindings[index].Name);
		}
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Xml property returned the collection of roles in XML format and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the XML.</returns>
	public string Xml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				if (m_roleDefs != null)
				{
					m_roleDefs.GetXml(sPXmlTextWriter);
				}
				else
				{
					m_roleBindings.GetXml(sPXmlTextWriter);
				}
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Web property returned the parent Web site for the collection of roles and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent site.</returns>
	public SPWeb Web => m_web;

	internal SPRoleCollection(SPWeb web)
	{
		m_web = web;
		m_roleDefs = web.RoleDefinitions;
		SQM.DpIncrementOne(SQMDP.DATAID_SPROLECOLLECTIONCOUNT);
	}

	internal SPRoleCollection(SPWeb web, SPRoleDefinitionCollection roleDefs)
	{
		m_web = web;
		m_roleDefs = roleDefs;
		SQM.DpIncrementOne(SQMDP.DATAID_SPROLECOLLECTIONCOUNT);
	}

	internal SPRoleCollection(SPWeb web, SPRoleDefinitionBindingCollection roleBindings)
	{
		m_web = web;
		m_roleBindings = roleBindings;
		SQM.DpIncrementOne(SQMDP.DATAID_SPROLECOLLECTIONCOUNT);
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		if (m_roleDefs != null)
		{
			m_roleDefs.Undirty();
		}
		else
		{
			m_roleBindings.Undirty();
		}
	}

	internal void GetXml(XmlTextWriter w)
	{
		Undirty();
		if (m_roleDefs != null)
		{
			m_roleDefs.GetXml(w);
		}
		else
		{
			m_roleBindings.GetXml(w);
		}
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the GetByID method returned the role with the specified member ID and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRole" /> object that represents the role.</returns>
	/// <param name="id">A 32-bit integer that specifies the member ID.</param>
	public SPRole GetByID(int id)
	{
		if (m_roleDefs != null)
		{
			return new SPRole(m_web, m_roleDefs.GetById(id).Name);
		}
		throw new ArgumentException();
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Add method created a role object with the specified name, description, and permission mask in the collection and is maintained for backward compatibility.)</summary>
	/// <param name="name">A string that contains the name of the role.</param>
	/// <param name="description">A string that contains the description of the role.</param>
	/// <param name="permissionMask">An<see cref="T:Microsoft.SharePoint.SPRights" />value that specifies rights for the permission mask.</param>
	public void Add(string name, string description, SPRights permissionMask)
	{
		if (m_roleDefs != null)
		{
			SPRoleDefinition sPRoleDefinition = new SPRoleDefinition();
			sPRoleDefinition.Name = name;
			sPRoleDefinition.Description = description;
			sPRoleDefinition.BasePermissions = SecurityUpgrade.ConvertSPRightsToSPBasePermissions(permissionMask, bDontRevoke: false);
			m_roleDefs.Add(sPRoleDefinition);
			return;
		}
		throw new ArgumentException();
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Remove method removed the role with the specified name from the collection and is maintained for backward compatibility.)</summary>
	/// <param name="name">A string that contains the name.</param>
	public void Remove(string name)
	{
		if (m_roleDefs != null)
		{
			m_roleDefs.Delete(name);
			return;
		}
		throw new ArgumentException();
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the RemoveByID method removed the role with the specified member ID from the collection and is maintained for backward compatibility.)</summary>
	/// <param name="id">A 32-bit integer that specifies the ID.</param>
	public void RemoveByID(int id)
	{
		if (m_roleDefs != null)
		{
			m_roleDefs.DeleteById(id);
			return;
		}
		throw new ArgumentException();
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the Remove method removed the role at the specified index in the collection and is maintained for backward compatibility.)</summary>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public void Remove(int index)
	{
		if (m_roleDefs != null)
		{
			m_roleDefs.Delete(index);
			return;
		}
		throw new ArgumentException();
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the GetCollection method returned the roles specified by an array of names from the collection and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleCollection" /> object that represents the roles.</returns>
	/// <param name="names">A string array that contains the names.</param>
	public SPRoleCollection GetCollection(string[] names)
	{
		if (names == null)
		{
			throw new ArgumentException();
		}
		if (m_roleDefs == null)
		{
			throw new InvalidOperationException();
		}
		for (int i = 0; i < names.GetUpperBound(0) + 1; i++)
		{
			SPGlobal.FilterBlankSize(names[i], 255, "names");
		}
		SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
		foreach (string name in names)
		{
			try
			{
				sPRoleDefinitionBindingCollection.AddInternal(m_roleDefs[name]);
			}
			catch (SPException)
			{
			}
		}
		return new SPRoleCollection(m_web, sPRoleDefinitionBindingCollection);
	}

	/// <summary>Obsolete. Use the new <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> and <see cref="T:Microsoft.SharePoint.SPRoleAssignment" /> classes instead, to define roles and to assign users to them. For more information, see Changes in the Authorization Object Model. (In Windows SharePoint Services 2.0, the GetCollection method returned a system role specified by its type and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRole" /> object that represents the role.</returns>
	/// <param name="roleType">An <see cref="T:Microsoft.SharePoint.SPRoleType" /> value that specifies the type.</param>
	public SPRole GetSpecialRole(SPRoleType roleType)
	{
		if (m_roleDefs != null)
		{
			return new SPRole(m_web, m_web.RoleDefinitions.GetByType(roleType).Name);
		}
		throw new ArgumentException();
	}
}
