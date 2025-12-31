using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPPolicyRoleCollection : SPAutoSerializingObject, IEnumerable
{
	[Persisted]
	private List<SPPolicyRole> m_PolicyRoles;

	private SPWebApplication m_Parent;

	internal List<object> m_EventCache;

	/// <summary>Gets the number of policies in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of policies.</returns>
	public int Count => m_PolicyRoles.Count;

	internal SPWebApplication Parent => m_Parent;

	/// <summary>Gets the policy role object at the specified index in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> object that represents the policy role.</returns>
	/// <param name="index">A 32-bit integer that specifies the index in the collection.</param>
	public SPPolicyRole this[int index]
	{
		get
		{
			SPPolicyRole sPPolicyRole = m_PolicyRoles[index];
			sPPolicyRole.Initialize(this);
			return sPPolicyRole;
		}
	}

	/// <summary>Gets the policy role object with the specified name in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> object that represents the policy role.</returns>
	/// <param name="name">A string that contains the name of the policy role.</param>
	public SPPolicyRole this[string name]
	{
		get
		{
			SPPolicyRole sPPolicyRole = null;
			foreach (SPPolicyRole policyRole in m_PolicyRoles)
			{
				if (policyRole.Name.Equals(name, StringComparison.CurrentCultureIgnoreCase))
				{
					sPPolicyRole = policyRole;
					sPPolicyRole.Initialize(this);
					break;
				}
			}
			return sPPolicyRole;
		}
	}

	/// <summary>Gets an XML representation of the policy role collection.</summary>
	/// <returns>A string that contains an XML representation of the policy role collection, such as the following: Copy Code&lt;PolicyRoleCollection&gt;
	///   &lt;PolicyRole Name="Full Control" Description="Has full control." DenyRightsMask="EmptyMask" GrantRightsMask="FullMask" /&gt;
	///   &lt;PolicyRole Name="Full Read" Description="Has full read-only access." DenyRightsMask="EmptyMask" GrantRightsMask="ViewListItems, OpenItems, ViewVersions, ViewFormPages, Open, ViewPages, ViewUsageData, BrowseDirectories, BrowseUserInfo, UseClientIntegration, UseRemoteAPIs, EnumeratePermissions" /&gt;
	///   &lt;PolicyRole Name="Deny Write" Description="Has no write access." DenyRightsMask="4611685812065333150" GrantRightsMask="EmptyMask" /&gt;
	///   &lt;PolicyRole Name="Deny All" Description="Has no access." DenyRightsMask="FullMask" GrantRightsMask="EmptyMask" /&gt; &lt;/PolicyRoleCollection&gt;</returns>
	public string Xml
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
			xmlTextWriter.WriteStartElement("PolicyRoleCollection");
			xmlTextWriter.WriteWhitespace(Environment.NewLine);
			foreach (SPPolicyRole policyRole in m_PolicyRoles)
			{
				xmlTextWriter.WriteRaw(policyRole.Xml);
			}
			xmlTextWriter.WriteWhitespace(Environment.NewLine);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.Close();
			return stringBuilder.ToString();
		}
	}

	public SPPolicyRoleCollection()
	{
	}

	internal SPPolicyRoleCollection(SPWebApplication parent)
	{
		m_PolicyRoles = new List<SPPolicyRole>();
		m_Parent = parent;
	}

	/// <summary>Adds a policy role to the collection based on the specified policy role name and description.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> object that represents the new policy role.</returns>
	/// <param name="name">A string that contains the name of the policy role.</param>
	/// <param name="description">A string that contains a description for the policy role.</param>
	public SPPolicyRole Add(string name, string description)
	{
		return Add(name, description, SPBasePermissions.EmptyMask, SPBasePermissions.EmptyMask);
	}

	/// <summary>Adds a policy role to the collection based on the specified policy role name, description, granted rights, and denied rights.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> object that represents the new policy role.</returns>
	/// <param name="name">A string that contains the name of the policy role.</param>
	/// <param name="description">A string that contains a description of the policy role.</param>
	/// <param name="grantRightsMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the rights that are granted by the new policy role.</param>
	/// <param name="denyRightsMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the rights that are denied by the new policy role.</param>
	public SPPolicyRole Add(string name, string description, SPBasePermissions grantRightsMask, SPBasePermissions denyRightsMask)
	{
		if (!m_Parent.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPPolicyRole sPPolicyRole = new SPPolicyRole(name, description, grantRightsMask, denyRightsMask, this);
		m_PolicyRoles.Add(sPPolicyRole);
		EventLogAdd(sPPolicyRole, PolicyChangeType.Add);
		return sPPolicyRole;
	}

	/// <summary>Deletes the policy role at the specified index in the collection.</summary>
	/// <param name="index">A 32-bit integer that specifies the index of the policy role to delete.</param>
	public void Delete(int index)
	{
		if (!m_Parent.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPPolicyRole role = m_PolicyRoles[index];
		UnbindDeletedRole(role);
		EventLogAdd(role, PolicyChangeType.Delete);
		m_PolicyRoles.RemoveAt(index);
	}

	/// <summary>Deletes the policy role with the specified name.</summary>
	/// <param name="name">A string that contains the name of the policy role to delete.</param>
	public void Delete(string name)
	{
		if (!m_Parent.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPPolicyRole sPPolicyRole = this[name];
		if (sPPolicyRole == null)
		{
			throw new SPException(SPResource.GetString("PolicyRoleNotFound"));
		}
		UnbindDeletedRole(sPPolicyRole);
		EventLogAdd(sPPolicyRole, PolicyChangeType.Delete);
		if (sPPolicyRole != null)
		{
			m_PolicyRoles.Remove(sPPolicyRole);
		}
	}

	/// <summary>Deletes the policy role with the specified ID.</summary>
	/// <param name="id">A System.Guid that specifies the GUID of the policy role.</param>
	public void DeleteById(Guid id)
	{
		if (!m_Parent.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPPolicyRole byId = GetById(id);
		UnbindDeletedRole(byId);
		bool flag = false;
		foreach (SPPolicyRole policyRole in m_PolicyRoles)
		{
			if (policyRole.Id == id)
			{
				EventLogAdd(policyRole, PolicyChangeType.Delete);
				m_PolicyRoles.Remove(policyRole);
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			throw new SPException(SPResource.GetString("PolicyRoleNotFound"));
		}
	}

	/// <summary>Returns the policy role with the specifed GUID from the collection.</summary>
	/// <param name="id">A System.Guid that specifies the GUID of the policy role.</param>
	public SPPolicyRole GetById(Guid id)
	{
		SPPolicyRole sPPolicyRole = null;
		foreach (SPPolicyRole policyRole in m_PolicyRoles)
		{
			if (policyRole.Id == id)
			{
				sPPolicyRole = policyRole;
				sPPolicyRole.Initialize(this);
				break;
			}
		}
		return sPPolicyRole;
	}

	/// <summary>Returns an enumerator to iterate through the collection.</summary>
	/// <returns>A System.Collections.IEnumerator interface.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return m_PolicyRoles.GetEnumerator();
	}

	/// <summary>Returns a default policy role based on the specified policy role type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRole" /> object that represents the policy role.</returns>
	/// <param name="type">An <see cref="T:Microsoft.SharePoint.Administration.SPPolicyRoleType" /> value that specifies the role type.</param>
	public SPPolicyRole GetSpecialRole(SPPolicyRoleType type)
	{
		SPPolicyRole sPPolicyRole = null;
		if (type != SPPolicyRoleType.None)
		{
			foreach (SPPolicyRole policyRole in m_PolicyRoles)
			{
				if (policyRole.Type == type)
				{
					sPPolicyRole = policyRole;
					sPPolicyRole.Initialize(this);
					return sPPolicyRole;
				}
			}
			throw new ArgumentException();
		}
		throw new ArgumentException();
	}

	private void AddInternal(string name, string description, SPBasePermissions grantRightsMask, SPBasePermissions denyRightsMask, bool isSiteAuditor, bool isSiteAdmin, SPPolicyRoleType roleType, bool createOnly)
	{
		if (!createOnly)
		{
			foreach (SPPolicyRole policyRole in m_PolicyRoles)
			{
				if (policyRole.Name.Equals(name, StringComparison.CurrentCultureIgnoreCase))
				{
					if (policyRole.GrantRightsMask == grantRightsMask && policyRole.DenyRightsMask == denyRightsMask && policyRole.IsSiteAdmin == isSiteAdmin && policyRole.IsSiteAuditor == isSiteAuditor)
					{
						policyRole.DefineType(roleType);
						return;
					}
					name = name + " " + Guid.NewGuid().ToString();
					break;
				}
			}
		}
		SPPolicyRole sPPolicyRole = Add(name, description, grantRightsMask, denyRightsMask);
		sPPolicyRole.IsSiteAdmin = isSiteAdmin;
		sPPolicyRole.IsSiteAuditor = isSiteAuditor;
		sPPolicyRole.DefineType(roleType);
	}

	internal void EnsureOutOfTheBoxRoles(bool createOnly)
	{
		AddInternal(SPResource.GetString("PolicyRoleAdminister"), SPResource.GetString("PolicyRoleAdministerDesc"), SPBasePermissions.FullMask, SPBasePermissions.EmptyMask, isSiteAuditor: true, isSiteAdmin: true, SPPolicyRoleType.FullControl, createOnly);
		AddInternal(SPResource.GetString("PolicyRoleFullRead"), SPResource.GetString("PolicyRoleFullReadDesc"), SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.ViewUsageData | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.EnumeratePermissions, SPBasePermissions.EmptyMask, isSiteAuditor: true, isSiteAdmin: false, SPPolicyRoleType.FullRead, createOnly);
		AddInternal(SPResource.GetString("PolicyRoleDenyWrite"), SPResource.GetString("PolicyRoleDenyWriteDesc"), SPBasePermissions.EmptyMask, (SPBasePermissions)4611685812065333150uL, isSiteAuditor: false, isSiteAdmin: false, SPPolicyRoleType.DenyWrite, createOnly);
		AddInternal(SPResource.GetString("PolicyRoleDenyAll"), SPResource.GetString("PolicyRoleDenyAllDesc"), SPBasePermissions.EmptyMask, SPBasePermissions.FullMask, isSiteAuditor: false, isSiteAdmin: false, SPPolicyRoleType.DenyAll, createOnly);
	}

	internal void UnbindDeletedRole(SPPolicyRole role)
	{
		if (!m_Parent.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		if (role.Type != SPPolicyRoleType.None)
		{
			throw new SPException(SPResource.GetString("PolicyRoleReserved", role.Name));
		}
		m_Parent.Policies.UnbindRoleFromAllPolicies(role.Id);
		foreach (SPUrlZone value in Enum.GetValues(typeof(SPUrlZone)))
		{
			m_Parent.ZonePolicies(value).UnbindRoleFromAllPolicies(role.Id);
		}
	}

	internal void EventLogAdd(SPPolicyRole role, PolicyChangeType type)
	{
		if (!m_Parent.m_bDisablePolicyLogging)
		{
			if (m_EventCache == null)
			{
				m_EventCache = new List<object>();
			}
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(SPResource.GetString("EventLogWebApplication", m_Parent.Name));
			stringBuilder.AppendLine();
			switch (type)
			{
			case PolicyChangeType.Add:
				stringBuilder.Append(SPResource.GetString("PolicyRoleAddedEvent", role.Name));
				break;
			case PolicyChangeType.Delete:
				stringBuilder.Append(SPResource.GetString("PolicyRoleDeletedEvent", role.Name));
				break;
			case PolicyChangeType.Modify:
				stringBuilder.Append(SPResource.GetString("PolicyRoleModifiedEvent", role.Name));
				break;
			}
			stringBuilder.AppendLine();
			stringBuilder.AppendLine();
			if (role.IsSiteAdmin)
			{
				stringBuilder.AppendLine(SPResource.GetString("PolicyRoleIsSiteAdmin"));
			}
			if (role.IsSiteAuditor)
			{
				stringBuilder.AppendLine(SPResource.GetString("PolicyRoleIsSiteAuditor"));
			}
			if (role.IsSiteAdmin || role.IsSiteAuditor)
			{
				stringBuilder.AppendLine();
			}
			stringBuilder.Append(SPResource.GetString("PolicyRightsGrantedText", SPUtility.PermissionName(role.GrantRightsMask)));
			stringBuilder.AppendLine();
			stringBuilder.AppendLine();
			stringBuilder.Append(SPResource.GetString("PolicyRightsDeniedText", SPUtility.PermissionName(role.DenyRightsMask)));
			m_EventCache.Add(stringBuilder.ToString());
			m_EventCache.Add(type);
		}
	}

	internal void EventLogWrite()
	{
		if (m_EventCache == null)
		{
			return;
		}
		string @string = null;
		using (WindowsIdentity windowsIdentity = WindowsIdentity.GetCurrent())
		{
			@string = windowsIdentity.Name;
		}
		for (int i = 0; i < m_EventCache.Count; i += 2)
		{
			switch ((PolicyChangeType)m_EventCache[i + 1])
			{
			case PolicyChangeType.Add:
				ULSEvent.eventULS6756.Send(@string, m_EventCache[i].ToString());
				break;
			case PolicyChangeType.Delete:
				ULSEvent.eventULS6757.Send(@string, m_EventCache[i].ToString());
				break;
			case PolicyChangeType.Modify:
				ULSEvent.eventULS6758.Send(@string, m_EventCache[i].ToString());
				break;
			}
		}
		m_EventCache.Clear();
	}

	internal void Initialize(SPWebApplication parent)
	{
		m_Parent = parent;
		foreach (SPPolicyRole policyRole in m_PolicyRoles)
		{
			policyRole.Initialize(this);
		}
	}
}
