using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>A policy resource type used by a specified policy feature.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyResourceType
{
	private XmlNode m_xmlNode;

	/// <summary>Gets whether the policy resource is required before the policy feature can be activated.</summary>
	/// <returns>true if the policy feature requires a policy resource of this type to be present before the policy feature can be activated, false if it does not.</returns>
	public bool IsRequired => string.Equals(m_xmlNode.Attributes["required"].Value, bool.TrueString, StringComparison.OrdinalIgnoreCase);

	/// <summary>Gets the ID of the policy resource type.</summary>
	/// <returns>A string that represents the ID of the policy resource type.</returns>
	public string Id => m_xmlNode.Attributes["id"].Value;

	/// <summary>Gets the name of the policy resource type.</summary>
	/// <returns>A string that represents the name of the policy resource type.</returns>
	public string Name
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlNode.OwnerDocument.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlNode.SelectSingleNode("descendant::p:Name", xmlNamespaceManager).InnerText;
		}
	}

	internal PolicyResourceType(XmlNode xmlNode)
	{
		m_xmlNode = xmlNode;
	}
}
