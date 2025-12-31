using System;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Defines a single role definition, including a name, description, management properties, and a set of rights.</summary>
[ClientCallableType(Name = "RoleDefinition", ServerTypeId = "{aa7ecb4a-9c7e-4ad9-bd20-58a2775e5ad7}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", EntityKeyPropertyNames = "Id", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/web/roledefinitions({roledefinitionid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRoleDefinition
{
	private int m_iId = -1;

	private string m_strName;

	private string m_strDescription;

	private SPRoleType m_RoleType;

	private bool m_bHidden;

	private int m_iOrder = int.MaxValue;

	private SPBasePermissions m_PermissionMask;

	private SPWeb m_web;

	private int m_webgroupid = -1;

	private bool m_bPermMaskChanged;

	private SPRoleDefinitionCollection m_parentCollection;

	/// <summary>Gets the ID of the role definition within the collection.</summary>
	/// <returns>A 32-bit integer that identifies the role definition.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = 1073741824)]
	[ClientCallable]
	public int Id => m_iId;

	internal string CanonicalId => SPObjectFactory.GetRoleDefinitionCanonicalId(this);

	/// <summary>Gets or sets the name of the role definition.</summary>
	/// <returns>A string containing the name that is limited to 255 characters.</returns>
	[ClientCallableConstraint(FixedId = "InvalidChars", Type = ClientCallableConstraintType.Custom, Value = "MUST not contain any of the following characters: /\\[]:|<>+=;,?*'\"@", Sequence = 3)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255, Sequence = 2)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty, Sequence = 1)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Sequence = 0)]
	[ClientCallable]
	public string Name
	{
		get
		{
			string text = m_strName;
			if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
			{
				text = SPUtility.GetLocalizedString(text, null, (uint)CultureInfo.CurrentUICulture.LCID);
			}
			return text;
		}
		[ClientCallableExceptionConstraint(FixedId = "System.InvalidOperationException$0", ErrorType = typeof(InvalidOperationException), Condition = "Role definition is inherited from a parent site")]
		set
		{
			ThrowIfNotUnique();
			string text = value;
			if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
			{
				text = SPUtility.GetLocalizedString(value, null, (uint)CultureInfo.CurrentUICulture.LCID);
			}
			SPGlobal.FilterBlankSize(text, 255, "Name");
			m_strName = value;
		}
	}

	internal string NameInternal => m_strName;

	/// <summary>Gets or sets a description for the role definition.</summary>
	/// <returns>A string containing the description that is limited to 512 characters.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 512)]
	[ClientCallable]
	public string Description
	{
		get
		{
			string text = m_strDescription;
			if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
			{
				text = SPUtility.GetLocalizedString(text, null, (uint)CultureInfo.CurrentUICulture.LCID);
			}
			return text;
		}
		[ClientCallableExceptionConstraint(FixedId = "0", ErrorCode = 0, Condition = "You cannot customize permission levels in a web site with inherited permission levels.", ErrorType = typeof(InvalidOperationException))]
		set
		{
			ThrowIfNotUnique();
			string text = value;
			if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
			{
				text = SPUtility.GetLocalizedString(value, null, (uint)CultureInfo.CurrentUICulture.LCID);
			}
			SPGlobal.FilterSize(value, 512, "Description");
			m_strDescription = value;
		}
	}

	internal string DescriptionInternal => m_strDescription;

	/// <summary>Gets the type of the role definition.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRoleType" /> value that indicates the role type.</returns>
	[ClientCallable(Name = "RoleTypeKind")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxValue, Value = SPRoleType.Administrator)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = SPRoleType.None)]
	public SPRoleType Type => m_RoleType;

	/// <summary>Gets a Boolean value that indicates whether the role definition is displayed on the Add Users page.</summary>
	/// <returns>true if the role definition is displayed; otherwise, false.</returns>
	[ClientCallable]
	public bool Hidden => m_bHidden;

	/// <summary>Specifies the order in which permission levels are displayed on the Permission Levels page for a site collection.</summary>
	/// <returns>A 32-bit integer that specifies the order.</returns>
	[ClientCallable]
	public int Order
	{
		get
		{
			return m_iOrder;
		}
		[ClientCallableExceptionConstraint(FixedId = "0", ErrorCode = 0, Condition = "You cannot customize permission levels in a web site with inherited permission levels.", ErrorType = typeof(InvalidOperationException))]
		set
		{
			ThrowIfNotUnique();
			m_iOrder = value;
		}
	}

	/// <summary>Gets or sets the base permissions for a role definition.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the base permissions.</returns>
	public SPBasePermissions BasePermissions
	{
		get
		{
			return m_PermissionMask;
		}
		set
		{
			ThrowIfNotUnique();
			m_PermissionMask = value;
			m_bPermMaskChanged = true;
		}
	}

	[ClientCallable(Name = "BasePermissions")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	internal SPBasePermissions_Client BasePermissions_Client
	{
		get
		{
			return new SPBasePermissions_Client(BasePermissions);
		}
		[ClientCallableExceptionConstraint(FixedId = "0", ErrorCode = 0, Condition = "You cannot customize permission levels in a web site with inherited permission levels.", ErrorType = typeof(InvalidOperationException))]
		set
		{
			BasePermissions = value.BasePermissions;
		}
	}

	/// <summary>Gets the parent Web site for the role definition.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb ParentWeb => m_web;

	/// <summary>Gets the permissions for the role definition in XML format.</summary>
	/// <returns>A string that contains the permissions in XML format. For example, the XML property returns the following role definition for the Contribute permission level: Copy Code&lt;Role ID="1073741827" Name="Contribute" Description="Can view, add, update, and delete." Order="0" Hidden="False" Type="Contributor" BasePermissions="ViewListItems, AddListItems, EditListItems, DeleteListItems, OpenItems, ViewVersions, DeleteVersions, ManagePersonalViews, ViewFormPages, Open, ViewPages, CreateSSCSite, BrowseDirectories, BrowseUserInfo, AddDelPrivateWebParts, UpdatePersonalWebParts, UseClientIntegration, UseRemoteAPIs, CreateAlerts, EditMyUserInfo" /&gt;</returns>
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

	internal int LegacyWebGroupId => m_webgroupid;

	internal void GetXml(XmlTextWriter w)
	{
		w.WriteStartElement("Role");
		w.WriteAttributeString("ID", Id.ToString(CultureInfo.InvariantCulture));
		w.WriteAttributeString("Name", Name);
		w.WriteAttributeString("Description", Description);
		w.WriteAttributeString("Order", Order.ToString(CultureInfo.InvariantCulture));
		w.WriteAttributeString("Hidden", Hidden.ToString());
		w.WriteAttributeString("Type", Type.ToString());
		w.WriteAttributeString("BasePermissions", BasePermissions.ToString());
		w.WriteEndElement();
	}

	private void ThrowIfNotUnique()
	{
		if (m_web != null && !m_web.HasUniqueRoleDefinitions)
		{
			throw new InvalidOperationException(SPResource.GetString("CannotCustomizeRoleDefinitionOnInheritedWeb"));
		}
	}

	internal SPRoleDefinition(SPRoleDefinitionCollection parentCollection, SPWeb web, int id, string name, string description, bool hidden, int order, SPRoleType roleType, SPBasePermissions permissionMask, int webgroupid)
	{
		m_parentCollection = parentCollection;
		m_iId = id;
		m_strName = name;
		m_strDescription = description;
		m_RoleType = roleType;
		m_bHidden = hidden;
		m_iOrder = order;
		m_PermissionMask = permissionMask;
		m_web = web;
		m_webgroupid = webgroupid;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> class that has no permissions.</summary>
	public SPRoleDefinition()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRoleDefinition" /> class by copying the permissions of another role definition.</summary>
	/// <param name="def"></param>
	public SPRoleDefinition(SPRoleDefinition def)
	{
		m_strName = def.Name;
		m_strDescription = def.Description;
		m_bHidden = def.Hidden;
		m_PermissionMask = def.BasePermissions;
	}

	/// <summary>Updates the role definition with changes that have been made to its properties.</summary>
	[ClientCallableExceptionConstraint(FixedId = "System.InvalidOperationException$0", ErrorType = typeof(InvalidOperationException), Condition = "Role definition is inherited from a parent site")]
	[ClientCallable]
	public void Update()
	{
		if (m_web == null || m_parentCollection == null)
		{
			throw new ArgumentException(SPResource.GetString("CannotUpdateNewRoleDefinition"));
		}
		ThrowIfNotUnique();
		m_web.Request.UpdateRoleDef(m_web.Url, Id, NameInternal, DescriptionInternal, Order, (byte)Type, (ulong)BasePermissions, m_bPermMaskChanged);
		m_bPermMaskChanged = false;
	}

	[ClientCallableExceptionConstraint(FixedId = "SPException$COR_E_APPLICATION", ErrorType = typeof(SPException), Condition = "Role definition type is either Guest or Administrator")]
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	internal void Delete()
	{
		if (m_web == null || m_parentCollection == null)
		{
			throw new ArgumentException(SPResource.GetString("CannotUpdateNewRoleDefinition"));
		}
		m_parentCollection.Delete(this);
	}
}
