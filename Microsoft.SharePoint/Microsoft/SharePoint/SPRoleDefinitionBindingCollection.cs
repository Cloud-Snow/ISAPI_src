using System;
using System.Collections;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Defines the role definitions that are bound to a role assignment object.</summary>
[ClientCallableType(Name = "RoleDefinitionBindingCollection", ServerTypeId = "{07bf1941-6953-4761-b114-58374b4aaf57}", CollectionIndexerMethodClientName = "GetById", CollectionChildItemType = typeof(SPRoleDefinition), SampleUrl = "{apiroot}/web/RoleAssignments({principalid})/RoleDefinitionBindings")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRoleDefinitionBindingCollection : SPBaseCollection
{
	private ArrayList m_arrRoles = new ArrayList();

	private SPWeb m_web;

	private Guid m_guidRoleDefinitionWebId;

	/// <summary>Gets the number of role definitions in the binding collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of role definitions.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_arrRoles.Count;
		}
	}

	/// <summary>Gets the role definition at the specified index in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPRoleDefinition this[int index]
	{
		get
		{
			if (m_web == null)
			{
				throw new ArgumentOutOfRangeException();
			}
			return m_web.RoleDefinitions.GetById((int)m_arrRoles[index]);
		}
	}

	/// <summary>Gets the role definitions of the binding collection in XML format.</summary>
	/// <returns>A string that contains the role definitions in XML format.</returns>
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

	internal override bool IsDirty => false;

	internal void GetXml(XmlTextWriter w)
	{
		Undirty();
		w.WriteStartElement("Roles");
		for (int i = 0; i < Count; i++)
		{
			this[i].GetXml(w);
		}
		w.WriteEndElement();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRoleDefinitionBindingCollection" /> class.</summary>
	[ClientCallable]
	public SPRoleDefinitionBindingCollection()
	{
	}

	internal void AddInternal(SPRoleDefinition roleDefinition)
	{
		if (roleDefinition.ParentWeb == null)
		{
			throw new SPException(SPResource.GetString("CannotAddOrphanedRoleDefinition"));
		}
		if (m_web == null)
		{
			m_web = roleDefinition.ParentWeb;
			m_guidRoleDefinitionWebId = roleDefinition.ParentWeb.RoleDefinitions.WebId;
		}
		else if (m_guidRoleDefinitionWebId != roleDefinition.ParentWeb.RoleDefinitions.WebId)
		{
			throw new SPException(SPResource.GetString("CannotAddRoleDefinitionFromAnotherWeb"));
		}
		for (int i = 0; i < m_arrRoles.Count; i++)
		{
			SPRoleDefinition byId = m_web.RoleDefinitions.GetById((int)m_arrRoles[i]);
			if (byId.Order > roleDefinition.Order)
			{
				m_arrRoles.Insert(i, roleDefinition.Id);
				return;
			}
			if (byId.Order == roleDefinition.Order)
			{
				if (byId.Type < roleDefinition.Type)
				{
					m_arrRoles.Insert(i, roleDefinition.Id);
					return;
				}
				if (byId.Id == roleDefinition.Id)
				{
					throw new SPException(SPResource.GetString("RoleDefinitionAlreadyAdded"));
				}
			}
		}
		m_arrRoles.Add(roleDefinition.Id);
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
	}

	/// <summary>Returns a Boolean value that indicates whether the specified role definition is in the binding collection.</summary>
	/// <returns>true if the collection contains the role definition; otherwise, false.</returns>
	/// <param name="roleDefinition">An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</param>
	public bool Contains(SPRoleDefinition roleDefinition)
	{
		bool result = false;
		if (m_arrRoles.Contains(roleDefinition.Id) && m_guidRoleDefinitionWebId == roleDefinition.ParentWeb.RoleDefinitions.WebId)
		{
			result = true;
		}
		return result;
	}

	/// <summary>Adds the specified role definition to the binding collection.</summary>
	/// <param name="roleDefinition">An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition to add.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful, ClientMethodEndCodeSnippet = "AddChild({0});")]
	public void Add([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPRoleDefinition roleDefinition)
	{
		if (roleDefinition.Type == SPRoleType.Guest)
		{
			throw new SPException(SPResource.GetString("CannotAddUserToGuests"));
		}
		AddInternal(roleDefinition);
	}

	[ClientCallableExceptionConstraint(FixedId = "System.ArgumentException$1", ErrorType = typeof(ArgumentException), ErrorCode = 0, Condition = "The role definition does not exist in the collection at the given scope")]
	[ClientCallableMethod(ReturnObjectIdentity = true, OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPRoleDefinition GetById(int id)
	{
		if (m_web == null)
		{
			throw new ArgumentOutOfRangeException();
		}
		return m_web.RoleDefinitions.GetById(id);
	}

	/// <summary>Removes the role definition at the specified index in the collection.</summary>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public void Remove(int index)
	{
		m_arrRoles.RemoveAt(index);
	}

	/// <summary>Removes the specified role definition from the binding collection.</summary>
	/// <param name="roleDefinition">An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful, RemoveParameterFromCollection = 0)]
	public void Remove([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPRoleDefinition roleDefinition)
	{
		if (m_web != null && m_guidRoleDefinitionWebId == roleDefinition.ParentWeb.RoleDefinitions.WebId)
		{
			m_arrRoles.Remove(roleDefinition.Id);
		}
	}

	/// <summary>Removes all role definitions from the binding collection.</summary>
	[ClientCallableMethod(ClientMethodEndCodeSnippet = "OnRemoveAll();")]
	public void RemoveAll()
	{
		m_arrRoles.Clear();
	}
}
