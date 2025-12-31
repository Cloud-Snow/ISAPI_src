using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents the collection of <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> objects defining the role definitions that are available for use within the Web site.</summary>
[ClientCallableType(Name = "RoleDefinitionCollection", ServerTypeId = "{964b9ab0-d026-4487-99d1-e06450963cc9}", CollectionIndexerMethodClientName = "GetById", CollectionCreateEntityMethodClientName = "Create", CollectionChildItemType = typeof(SPRoleDefinition), SampleUrl = "{apiroot}/web/roledefinitions")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRoleDefinitionCollection : SPBaseCollection
{
	private bool m_bInited;

	private uint m_dwCount;

	private SPWeb m_web;

	private ArrayList m_arrRoleDefinition;

	private Guid m_guidRoleDefinitionWebId;

	/// <summary>Gets the number of role definitions in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of role definitions.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (!m_bInited)
			{
				Init();
			}
			return (int)m_dwCount;
		}
	}

	/// <summary>Gets the role definition at the specified index in the collection of role definition objects.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</returns>
	/// <param name="index"></param>
	public SPRoleDefinition this[int index]
	{
		get
		{
			if (!m_bInited)
			{
				Init();
			}
			if (index >= 0 && index < m_dwCount && m_dwCount != 0)
			{
				return (SPRoleDefinition)m_arrRoleDefinition[index];
			}
			throw new ArgumentOutOfRangeException();
		}
	}

	/// <summary>Gets the role definition with the specified display name from the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</returns>
	/// <param name="name"></param>
	public SPRoleDefinition this[[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "$0$NotEmpty", Value = "Trimmed name MUST NOT be empty.")][ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string name]
	{
		[ClientCallableMethod(Name = "GetByName", CacheReturnValue = true, ReturnObjectIdentity = true, OperationType = OperationType.Read)]
		get
		{
			SPGlobal.FilterBlankSize(name, 255, "name");
			for (int i = 0; i < Count; i++)
			{
				if (string.Compare(this[i].Name, name, ignoreCase: true, CultureInfo.CurrentUICulture) == 0)
				{
					return this[i];
				}
			}
			throw new SPException(SPResource.GetString("CannotFindRole"));
		}
	}

	/// <summary>Gets the role definitions for the Web site in XML format.</summary>
	/// <returns>A string that contains the role definitions.</returns>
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

	internal Guid WebId
	{
		get
		{
			if (!m_bInited)
			{
				Init();
			}
			return m_guidRoleDefinitionWebId;
		}
	}

	internal override bool IsDirty => !m_bInited;

	internal void GetXml(XmlTextWriter w)
	{
		Undirty();
		w.WriteStartElement("Roles");
		for (int i = 0; i < m_dwCount; i++)
		{
			this[i].GetXml(w);
		}
		w.WriteEndElement();
	}

	private void Init()
	{
		if (!m_bInited)
		{
			object pvarDataSet = null;
			object[,] array = null;
			Guid pguidScopeId = Guid.Empty;
			m_web.Request.GetRoleDefsDataAsSafeArray(m_web.Url, 0u, ref pguidScopeId, out m_dwCount, out pvarDataSet);
			array = (object[,])pvarDataSet;
			m_arrRoleDefinition = new ArrayList((int)m_dwCount);
			for (int i = 0; i < m_dwCount; i++)
			{
				int iHigh = (int)array[7, (int)checked((nint)i)];
				int iLow = (int)array[8, (int)checked((nint)i)];
				ulong permissionMask = SPUtility.ConvertInt32PairToULong(iHigh, iLow);
				m_arrRoleDefinition.Add(new SPRoleDefinition(this, m_web, (int)array[0, (int)checked((nint)i)], (string)array[1, (int)checked((nint)i)], (string)array[2, (int)checked((nint)i)], (bool)array[3, (int)checked((nint)i)], (int)array[4, (int)checked((nint)i)], (SPRoleType)(byte)array[5, (int)checked((nint)i)], (SPBasePermissions)permissionMask, (int)array[9, (int)checked((nint)i)]));
			}
			m_guidRoleDefinitionWebId = new Guid((byte[])array[6u, 0u]);
			m_bInited = true;
		}
	}

	internal void ClearAllVars()
	{
		m_bInited = false;
	}

	internal void Delete(SPRoleDefinition roleDefinition)
	{
		if (!m_web.HasUniqueRoleDefinitions)
		{
			throw new ArgumentException(SPResource.GetString("CannotCustomizeRoleDefinitionOnInheritedWeb"));
		}
		if (roleDefinition.Type == SPRoleType.Guest || roleDefinition.Type == SPRoleType.Administrator)
		{
			throw new SPException(SPResource.GetString("CannotRemoveSysRole"));
		}
		m_web.Request.RemoveRoleDef(m_web.Url, roleDefinition.Id);
		ClearAllVars();
	}

	internal SPRoleDefinitionCollection(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentException();
		}
		m_web = web;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		if (!m_bInited)
		{
			Init();
		}
	}

	internal SPRoleDefinition GetByIdNoThrow(int id)
	{
		for (int i = 0; i < Count; i++)
		{
			if (id == this[i].Id)
			{
				return this[i];
			}
		}
		return null;
	}

	/// <summary>Adds a new role definition to the collection.</summary>
	/// <param name="role"></param>
	public void Add(SPRoleDefinition role)
	{
		AddCore(role, allowType: false);
	}

	internal void AddInternal(SPRoleDefinition role)
	{
		AddCore(role, allowType: true);
	}

	private int AddCore(SPRoleDefinition role, bool allowType)
	{
		if (!m_web.HasUniqueRoleDefinitions)
		{
			throw new ArgumentException(SPResource.GetString("CannotCustomizeRoleDefinitionOnInheritedWeb"));
		}
		int result = m_web.Request.AddRoleDef(m_web.Url, role.NameInternal, role.DescriptionInternal, bHidden: false, role.Order, (ulong)role.BasePermissions, (byte)(allowType ? ((byte)role.Type) : 0), 0);
		ClearAllVars();
		return result;
	}

	[ClientCallableExceptionConstraint(FixedId = "SPException$1", ErrorType = typeof(SPException), ErrorCode = -2130575259, Condition = "There are more than 1000 role definitions added to the same site")]
	[ClientCallableMethod(Name = "Add", ReturnObjectIdentity = true, AddReturnValueToCollection = true, ClientLibraryTargets = ClientLibraryTargets.NonRESTful, ClientMethodEndCodeSnippet = "ret.InitFromCreationInformation({0});")]
	internal SPRoleDefinition Add_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPRoleDefinitionCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		SPRoleDefinition sPRoleDefinition = new SPRoleDefinition();
		sPRoleDefinition.Name = parameters.Name;
		sPRoleDefinition.Description = parameters.Description;
		sPRoleDefinition.Order = parameters.Order;
		sPRoleDefinition.BasePermissions = parameters.BasePermissions.BasePermissions;
		int id = AddCore(sPRoleDefinition, allowType: false);
		return GetById(id);
	}

	[ClientCallableExceptionConstraint(FixedId = "SPException$0", ErrorType = typeof(SPException), ErrorCode = -2130575293, Condition = "A role definition with the same characteristics already exists")]
	[ClientCallableExceptionConstraint(FixedId = "SPException$1", ErrorType = typeof(SPException), ErrorCode = -2130575259, Condition = "There are more than 1000 role definitions added to the same site")]
	[ClientCallableExceptionConstraint(FixedId = "System.ArgumentException$0", ErrorType = typeof(ArgumentException), ErrorCode = 0, Condition = "HasUniqueRoleDefinitions property is not set to true for the current site")]
	[ClientCallableMethod(Name = "Create", ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal SPRoleDefinition Create_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPRoleDefinitionEntityData parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		SPRoleDefinition sPRoleDefinition = new SPRoleDefinition();
		sPRoleDefinition.Name = parameters.Name;
		sPRoleDefinition.Description = parameters.Description;
		sPRoleDefinition.BasePermissions = parameters.BasePermissions.BasePermissions;
		int id = AddCore(sPRoleDefinition, allowType: false);
		sPRoleDefinition = GetById(id);
		if (sPRoleDefinition != null && RESTfulCreateOperationContext.Current != null)
		{
			RESTfulCreateOperationContext.Current.Update(sPRoleDefinition);
			sPRoleDefinition.Update();
		}
		return sPRoleDefinition;
	}

	[ClientCallable]
	public void RecreateMissingDefaultRoleDefinitions()
	{
		if (!m_web.HasUniqueRoleDefinitions)
		{
			throw new InvalidOperationException(SPResource.GetString("CannotCustomizeRoleDefinitionOnInheritedWeb"));
		}
		m_web.Request.RecreateMissingDefaultRoleDefinitions(m_web.Url);
		ClearAllVars();
	}

	/// <summary>Deletes the role definition at the specified index in the collection.</summary>
	/// <param name="indexer"></param>
	public void Delete(int indexer)
	{
		Delete(this[indexer]);
	}

	/// <summary>Deletes the role definition with the specified display name from the collection.</summary>
	/// <param name="roleName">A string that contains the display name of the role definition to be deleted.</param>
	public void Delete(string roleName)
	{
		Delete(this[roleName]);
	}

	/// <summary>Deletes the role definition with the specified ID from the collection.</summary>
	/// <param name="id"></param>
	public void DeleteById(int id)
	{
		Delete(GetById(id));
	}

	/// <summary>Gets the role definition with the specified ID from the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</returns>
	/// <param name="id"></param>
	[ClientCallableMethod(CacheReturnValue = true, ReturnObjectIdentity = true, OperationType = OperationType.Read)]
	public SPRoleDefinition GetById(int id)
	{
		SPRoleDefinition byIdNoThrow = GetByIdNoThrow(id);
		if (byIdNoThrow == null)
		{
			throw new ArgumentException();
		}
		return byIdNoThrow;
	}

	/// <summary>Returns the role definition of the specified type from the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> object that represents the role definition.</returns>
	/// <param name="roleType">An <see cref="T:Microsoft.SharePoint.SPRoleType" /> value that specifies the role type.</param>
	[ClientCallableMethod(CacheReturnValue = true, ReturnObjectIdentity = true, OperationType = OperationType.Read)]
	public SPRoleDefinition GetByType(SPRoleType roleType)
	{
		SPRoleDefinition byTypeNoThrow = GetByTypeNoThrow(roleType);
		if (byTypeNoThrow == null)
		{
			throw new ArgumentException();
		}
		return byTypeNoThrow;
	}

	internal SPRoleDefinition GetByTypeNoThrow(SPRoleType roleType)
	{
		if (roleType != SPRoleType.None)
		{
			for (int i = 0; i < Count; i++)
			{
				if (roleType == this[i].Type)
				{
					return this[i];
				}
			}
		}
		return null;
	}

	/// <summary>Breaks the role definition inheritance and gives the current Web site its own copy of the role definitions.</summary>
	/// <param name="CopyRoleDefinitions">true to copy the role definitions of the parent Web site when breaking inheritance; false to use the default role definitions from the template.</param>
	/// <param name="KeepRoleAssignments">true to break role definition inheritance yet maintain role assignments; otherwise, false.</param>
	public void BreakInheritance(bool CopyRoleDefinitions, bool KeepRoleAssignments)
	{
		if (m_web.IsRootWeb)
		{
			throw new SPException(SPResource.GetString("CannotChangeRootwebPerm", m_web.Url));
		}
		if (!m_web.HasUniqueRoleDefinitions)
		{
			if (!CopyRoleDefinitions && KeepRoleAssignments)
			{
				throw new ArgumentException(SPResource.GetString("CannotCopyRoleAssignmentsWithoutRoleDefinitions"));
			}
			m_web.BreakRoleDefinitionsInheritance(CopyRoleDefinitions, KeepRoleAssignments);
			m_guidRoleDefinitionWebId = m_web.ID;
			ClearAllVars();
		}
	}
}
