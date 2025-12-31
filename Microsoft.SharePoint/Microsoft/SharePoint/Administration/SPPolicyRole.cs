using System;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Defines the rights granted and denied to a single policy role.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPPolicyRole : SPAutoSerializingObject
{
	private const int MaxLengthName = 255;

	private const int MaxLengthDescription = 512;

	[Persisted]
	private string m_Name;

	[Persisted]
	private string m_Description;

	[Persisted]
	private SPBasePermissions m_DenyRightsMask;

	[Persisted]
	private SPBasePermissions m_GrantRightsMask;

	[Persisted]
	private Guid m_Id;

	[Persisted]
	private bool m_IsSiteAdmin;

	[Persisted]
	private bool m_IsSiteAuditor;

	[Persisted]
	private SPPolicyRoleType m_Type;

	private SPPolicyRoleCollection m_Parent;

	/// <summary>Gets the GUID of the policy role.</summary>
	/// <returns>A System.Guid that identifies the policy role.</returns>
	public Guid Id => m_Id;

	/// <summary>Gets or sets the name of the policy role.</summary>
	/// <returns>A string that contains the name of the policy role.</returns>
	public string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			if (!m_Parent.Parent.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (m_Name == null || !m_Name.Equals(value, StringComparison.CurrentCulture))
			{
				if (string.IsNullOrEmpty(value))
				{
					throw new SPException(SPResource.GetString("PolicyRoleNameEmpty", value));
				}
				if (value.Length > 255)
				{
					throw new SPException(SPResource.GetString("PropertyLengthExceeded", "Name", 255));
				}
				if (!value.Equals(Name, StringComparison.CurrentCultureIgnoreCase) && m_Parent[value] != null)
				{
					throw new SPException(SPResource.GetString("PolicyRoleNameExists", value));
				}
				m_Name = value;
				m_Parent.EventLogAdd(this, PolicyChangeType.Modify);
			}
		}
	}

	/// <summary>Gets or sets a description for the policy role.</summary>
	/// <returns>A string that contains a description for the policy role.</returns>
	public string Description
	{
		get
		{
			return m_Description;
		}
		set
		{
			if (!m_Parent.Parent.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (value == null)
			{
				value = string.Empty;
			}
			else if (value.Length > 512)
			{
				throw new SPException(SPResource.GetString("PropertyLengthExceeded", "Description", 512));
			}
			m_Description = value;
		}
	}

	/// <summary>Gets or sets the rights that are denied through the policy role.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that represents the rights that are denied.</returns>
	public SPBasePermissions DenyRightsMask
	{
		get
		{
			return m_DenyRightsMask;
		}
		set
		{
			if (!m_Parent.Parent.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (m_Parent == null || m_DenyRightsMask == value)
			{
				return;
			}
			m_DenyRightsMask = value;
			m_Parent.EventLogAdd(this, PolicyChangeType.Modify);
			foreach (SPPolicyCollection value2 in m_Parent.Parent.m_SecurityPolicies.Values)
			{
				foreach (SPPolicy item in value2)
				{
					item.PolicyRoleBindings.RecalculatePolicyRights();
				}
			}
		}
	}

	/// <summary>Gets or sets the rights that are granted through the policy role.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that represents the rights that are granted.</returns>
	public SPBasePermissions GrantRightsMask
	{
		get
		{
			return m_GrantRightsMask;
		}
		set
		{
			if (!m_Parent.Parent.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (m_Parent == null || m_GrantRightsMask == value)
			{
				return;
			}
			m_GrantRightsMask = value;
			m_Parent.EventLogAdd(this, PolicyChangeType.Modify);
			foreach (SPPolicyCollection value2 in m_Parent.Parent.m_SecurityPolicies.Values)
			{
				foreach (SPPolicy item in value2)
				{
					item.PolicyRoleBindings.RecalculatePolicyRights();
				}
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the policy role grants site-collection administrator status.</summary>
	/// <returns>true to grant site-collection administrator status; otherwise, false.</returns>
	public bool IsSiteAdmin
	{
		get
		{
			return m_IsSiteAdmin;
		}
		set
		{
			if (!m_Parent.Parent.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IsSiteAdmin = value;
			if (m_IsSiteAdmin)
			{
				m_IsSiteAuditor = true;
			}
			m_Parent.EventLogAdd(this, PolicyChangeType.Modify);
			if (m_Parent.Parent.m_SecurityPolicies == null)
			{
				return;
			}
			foreach (SPPolicyCollection value2 in m_Parent.Parent.m_SecurityPolicies.Values)
			{
				foreach (SPPolicy item in value2)
				{
					item.PolicyRoleBindings.RecalculatePolicyRights();
				}
			}
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the policy role grants site-collection auditor status.</summary>
	/// <returns>true to grant site-collection auditor status; otherwise, false.</returns>
	public bool IsSiteAuditor
	{
		get
		{
			return m_IsSiteAuditor;
		}
		set
		{
			if (!m_Parent.Parent.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IsSiteAuditor = value;
			if (!m_IsSiteAuditor)
			{
				m_IsSiteAdmin = false;
			}
			m_Parent.EventLogAdd(this, PolicyChangeType.Modify);
			if (m_Parent.Parent.m_SecurityPolicies == null)
			{
				return;
			}
			foreach (SPPolicyCollection value2 in m_Parent.Parent.m_SecurityPolicies.Values)
			{
				foreach (SPPolicy item in value2)
				{
					item.PolicyRoleBindings.RecalculatePolicyRights();
				}
			}
		}
	}

	/// <summary>Gets the role type of the policy role.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRoleType" /> value that indicates the policy role type.</returns>
	public SPPolicyRoleType Type => m_Type;

	/// <summary>Gets an XML representation of the policy role.</summary>
	/// <returns>A string that contains an XML representation of the policy role, such as the following: Copy Code&lt;PolicyRole Name="Full Read" Description="Has full read-only access." DenyRightsMask="EmptyMask" GrantRightsMask="ViewListItems, OpenItems, ViewVersions, ViewFormPages, Open, ViewPages, ViewUsageData, BrowseDirectories, BrowseUserInfo, UseClientIntegration, UseRemoteAPIs, EnumeratePermissions" /&gt;</returns>
	public string Xml
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
			xmlTextWriter.WriteStartElement("PolicyRole");
			xmlTextWriter.WriteAttributeString("Name", Name);
			xmlTextWriter.WriteAttributeString("Description", Description);
			xmlTextWriter.WriteAttributeString("DenyRightsMask", DenyRightsMask.ToString());
			xmlTextWriter.WriteAttributeString("GrantRightsMask", GrantRightsMask.ToString());
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.Close();
			return stringBuilder.ToString();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> class with no rights denied or granted.</summary>
	public SPPolicyRole()
	{
	}

	internal SPPolicyRole(string name, string description, SPBasePermissions grantRightsMask, SPBasePermissions denyRightsMask, SPPolicyRoleCollection parent)
	{
		m_Parent = parent;
		Description = description;
		Name = name;
		m_GrantRightsMask = grantRightsMask;
		m_DenyRightsMask = denyRightsMask;
		m_Id = Guid.NewGuid();
		m_Type = SPPolicyRoleType.None;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return Id.GetHashCode();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object o)
	{
		if (o == null)
		{
			return false;
		}
		if (!(o is SPPolicyRole sPPolicyRole))
		{
			return false;
		}
		return Id == sPPolicyRole.Id;
	}

	internal void Initialize(SPPolicyRoleCollection parent)
	{
		m_Parent = parent;
	}

	internal void DefineType(SPPolicyRoleType type)
	{
		m_Type = type;
	}
}
