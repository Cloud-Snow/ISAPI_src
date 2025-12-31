using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Threading;
using System.Xml;
using System.Xml.Schema;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>A policy feature installed on the SharePoint server farm.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyFeature
{
	private XmlDocument m_xmlDoc;

	private PolicyFeatureCollection m_container;

	private PolicyResourceCollection m_resourceCollection;

	private CultureInfo m_ci;

	private IPolicyFeature m_implFeature;

	/// <summary>The fully qualified name of the policy feature.</summary>
	/// <returns>A string that represents the fully qualified name of the policy feature.</returns>
	public string Id
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("p:PolicyFeature", xmlNamespaceManager).Attributes["id"].Value;
		}
	}

	/// <summary>Gets the policy feature group to which this policy feature belongs.</summary>
	/// <returns>A string that represents the policy feature group to which this policy feature belongs.</returns>
	public string Group
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("p:PolicyFeature", xmlNamespaceManager).Attributes["group"]?.Value;
		}
	}

	/// <summary>Gets the collection of policy resources for this policy feature.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyResourceCollection" /> that represents the collection of policy resources for this policy feature.</returns>
	public PolicyResourceCollection ResourceList
	{
		get
		{
			if (m_resourceCollection == null)
			{
				m_resourceCollection = new PolicyResourceCollection(Id);
			}
			return m_resourceCollection;
		}
	}

	/// <summary>Gets and sets whether the policy feature is hidden or visible.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeatureState" /> enumeration that is one of the following two values: <see cref="F:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeatureState.Hidden" /> or <see cref="F:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeatureState.Visible" />.</returns>
	public PolicyFeatureState State
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			XmlAttribute xmlAttribute = m_xmlDoc.SelectSingleNode("p:PolicyFeature", xmlNamespaceManager).Attributes["state"];
			if (xmlAttribute == null)
			{
				return PolicyFeatureState.Visible;
			}
			return (PolicyFeatureState)Enum.Parse(typeof(PolicyFeatureState), xmlAttribute.Value);
		}
		set
		{
			if (State != value)
			{
				XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
				xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
				XmlAttribute xmlAttribute = m_xmlDoc.SelectSingleNode("p:PolicyFeature", xmlNamespaceManager).Attributes["state"];
				if (xmlAttribute == null)
				{
					xmlAttribute = m_xmlDoc.CreateAttribute("state");
					m_xmlDoc.DocumentElement.Attributes.Append(xmlAttribute);
				}
				xmlAttribute.Value = value.ToString();
				m_container.UpdateItem(Id, m_xmlDoc.OuterXml);
			}
		}
	}

	internal string LocalizationResources
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:LocalizationResources", xmlNamespaceManager)?.InnerText;
		}
	}

	/// <summary>Gets the name to display in the Microsoft Office SharePoint Server 2007 interface for this information policy feature.</summary>
	/// <returns>A string that represents the policy feature name.</returns>
	public string Name
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			string innerText = m_xmlDoc.SelectSingleNode("descendant::p:Name", xmlNamespaceManager).InnerText;
			return GetLocalizedValue(innerText);
		}
	}

	/// <summary>Gets the collection of any resource types employed by this policy feature.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyResourceTypeCollection" /> that represents the collection of any resource types employed by this policy feature.</returns>
	public PolicyResourceTypeCollection ResourceTypes
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return new PolicyResourceTypeCollection(m_xmlDoc.SelectNodes("descendant::p:ResourceTypes/descendant::p:ResourceType", xmlNamespaceManager));
		}
	}

	/// <summary>Gets the short description of the policy feature and of the service it provides.</summary>
	/// <returns>A string that represents the short description of the policy feature.</returns>
	public string Description
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			XmlNode xmlNode = m_xmlDoc.SelectSingleNode("descendant::p:Description", xmlNamespaceManager);
			if (xmlNode == null)
			{
				return null;
			}
			return GetLocalizedValue(xmlNode.InnerText);
		}
	}

	/// <summary>Gets the name of the creator of the policy feature, as it will be displayed in the Microsoft Office SharePoint Server 2007 user interface.</summary>
	/// <returns>A string that represents the name of the creator of the policy feature.</returns>
	public string Publisher
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			XmlNode xmlNode = m_xmlDoc.SelectSingleNode("descendant::p:Publisher", xmlNamespaceManager);
			if (xmlNode == null)
			{
				return null;
			}
			return GetLocalizedValue(xmlNode.InnerText);
		}
	}

	/// <summary>Gets the strong name of the policy feature assembly.</summary>
	/// <returns>A string representing the strong name of the policy feature assembly.</returns>
	public string AssemblyName
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:AssemblyName", xmlNamespaceManager)?.InnerText;
		}
	}

	/// <summary>Gets the name of the class within the policy feature assembly that implements the <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.IPolicyFeature" /> interface.</summary>
	/// <returns>A string that represents the name of the class.</returns>
	public string ClassName
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:ClassName", xmlNamespaceManager)?.InnerText;
		}
	}

	/// <summary>Gets the URL to a Web control used to edit policy instance-level settings.</summary>
	/// <returns>A string that represents the URL to a Web control used to edit policy instance-level settings.</returns>
	public string ConfigPage
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:ConfigPage", xmlNamespaceManager)?.InnerText;
		}
	}

	/// <summary>Gets the instructions for using the <see cref="P:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeature.ConfigPage" /> Web control.</summary>
	/// <returns>A string that represents the instructions for using the Web control.</returns>
	public string ConfigPageInstructions
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			XmlNode xmlNode = m_xmlDoc.SelectSingleNode("descendant::p:ConfigPageInstructions", xmlNamespaceManager);
			if (xmlNode == null)
			{
				return null;
			}
			return GetLocalizedValue(xmlNode.InnerText);
		}
	}

	/// <summary>Gets the default values for any policy instance-level settings for this policy feature.</summary>
	/// <returns>A string that represents the default values for any policy instance-level settings for this policy feature.</returns>
	public string DefaultCustomData
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:DefaultCustomData", xmlNamespaceManager)?.InnerXml;
		}
	}

	/// <summary>Gets the URL to a Web control used to edit server farm-level settings for this policy feature.</summary>
	/// <returns>A string that represents the URL to a Web control used to edit server farm-level settings for this policy feature.</returns>
	public string GlobalConfigPage
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:GlobalConfigPage", xmlNamespaceManager)?.InnerText;
		}
		set
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			XmlNode xmlNode = m_xmlDoc.SelectSingleNode("descendant::p:GlobalConfigPage", xmlNamespaceManager);
			if (xmlNode == null)
			{
				xmlNode = m_xmlDoc.CreateNode(XmlNodeType.Element, "p", "GlobalConfigPage", "urn:schemas-microsoft-com:office:server:policy");
				m_xmlDoc.DocumentElement.AppendChild(xmlNode);
			}
			xmlNode.InnerXml = (string.IsNullOrEmpty(value) ? string.Empty : value);
		}
	}

	/// <summary>Gets or sets the default settings for any server farm-level settings for this policy feature.</summary>
	/// <returns>A string that represents the default settings for any server farm-level settings for this policy feature.</returns>
	public string GlobalCustomData
	{
		get
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			return m_xmlDoc.SelectSingleNode("descendant::p:GlobalCustomData", xmlNamespaceManager)?.InnerXml;
		}
		set
		{
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			XmlNode xmlNode = m_xmlDoc.SelectSingleNode("descendant::p:GlobalCustomData", xmlNamespaceManager);
			if (xmlNode == null)
			{
				xmlNode = m_xmlDoc.CreateNode(XmlNodeType.Element, "p", "GlobalCustomData", "urn:schemas-microsoft-com:office:server:policy");
				m_xmlDoc.DocumentElement.AppendChild(xmlNode);
			}
			xmlNode.InnerXml = (string.IsNullOrEmpty(value) ? string.Empty : value);
		}
	}

	internal IPolicyFeature Implementation
	{
		get
		{
			if (m_implFeature == null)
			{
				try
				{
					m_implFeature = Utility.CreateInstanceOfType<IPolicyFeature>(AssemblyName, ClassName, fThrowOnError: true, fCacheInstances: true);
				}
				catch (Exception ex)
				{
					ULSEvent.eventDlcPolFeatureClassNA_ss.Send("Expiration", ex.ToString());
				}
			}
			return m_implFeature;
		}
	}

	internal PolicyFeature(PolicyFeatureCollection featureList, string xmlDefinition)
	{
		m_ci = Thread.CurrentThread.CurrentUICulture;
		m_container = featureList;
		m_xmlDoc = new XmlDocument();
		using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(xmlDefinition));
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		m_xmlDoc.Load(xmlTextReader);
	}

	internal string GetLocalizedValue(string value)
	{
		if (LocalizationResources != null)
		{
			return SPUtility.GetLocalizedString(value, LocalizationResources, (uint)m_ci.LCID);
		}
		return value;
	}

	/// <summary>Validates the specified XML information policy feature definition.</summary>
	/// <param name="xmlManifest">The XML information policy feature definition to validate.</param>
	public static void ValidateManifest(string xmlManifest)
	{
		ValidateManifest(xmlManifest, out var _);
	}

	internal static void ValidateManifest(string xmlManifest, out string strID)
	{
		if (string.IsNullOrEmpty(xmlManifest))
		{
			throw new ArgumentNullException("xmlManifest");
		}
		strID = null;
		StringReader input = new StringReader("<xsd:schema xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:p='urn:schemas-microsoft-com:office:server:policy' elementFormDefault='qualified' targetNamespace='urn:schemas-microsoft-com:office:server:policy'><xsd:element name='PolicyFeature' type='p:policyFeature' /><xsd:complexType name='policyFeature'><xsd:sequence><xsd:element name='LocalizationResources' type='xsd:string' minOccurs='0' /><xsd:element name='Name'><xsd:simpleType><xsd:restriction base='xsd:normalizedString'><xsd:whiteSpace value='collapse' /><xsd:pattern value='[^\\s](.)*' /></xsd:restriction></xsd:simpleType></xsd:element><xsd:element name='Description' type='xsd:string' minOccurs='0' /><xsd:element name='Publisher' type='xsd:string' minOccurs='0' /><xsd:element name='ConfigPage' type='xsd:string' minOccurs='0' /><xsd:element name='ConfigPageInstructions' type='xsd:string' minOccurs='0' /><xsd:element name='DefaultCustomData' type='p:customData' minOccurs='0' /><xsd:element name='GlobalConfigPage' type='xsd:string' minOccurs='0' /><xsd:element name='GlobalCustomData' type='p:customData'  minOccurs='0' /><xsd:element name='AssemblyName' type='xsd:string' minOccurs='0' /><xsd:element name='ClassName'><xsd:simpleType><xsd:restriction base='xsd:string'><xsd:pattern value='([^\\s])+' /></xsd:restriction></xsd:simpleType></xsd:element><xsd:element name='ResourceTypes' type='p:resourceTypes' minOccurs='0' /></xsd:sequence><xsd:attribute name='id' type='xsd:string' use='required' /><xsd:attribute name='group' type='xsd:string' /></xsd:complexType><xsd:complexType name='customData'><xsd:sequence><xsd:any processContents='skip' minOccurs='0' maxOccurs='unbounded' /></xsd:sequence></xsd:complexType><xsd:complexType name='resourceTypes'><xsd:sequence><xsd:element name='ResourceType' type='p:resourceType' minOccurs='0' maxOccurs='unbounded' /></xsd:sequence></xsd:complexType><xsd:complexType name='resourceType'><xsd:sequence><xsd:element name='Name' type='xsd:string' /></xsd:sequence><xsd:attribute name='id' type='xsd:string' use='required' /><xsd:attribute name='required' type='xsd:boolean' use='required' /></xsd:complexType></xsd:schema>");
		XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		XmlSchema schema = XmlSchema.Read(xmlTextReader, null);
		XmlSchemaSet xmlSchemaSet = new XmlSchemaSet();
		xmlSchemaSet.Add(schema);
		xmlSchemaSet.Compile();
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.Schemas = xmlSchemaSet;
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		xmlReaderSettings.ValidationFlags = XmlSchemaValidationFlags.ReportValidationWarnings;
		StringReader input2 = new StringReader(xmlManifest);
		XmlTextReader xmlTextReader2 = new XmlTextReader(input2);
		xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
		XmlReader xmlReader = XmlReader.Create(xmlTextReader2, xmlReaderSettings);
		try
		{
			XmlDocument xmlDocument = new XmlDocument();
			xmlDocument.Load(xmlReader);
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
			xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
			xmlNamespaceManager.AddNamespace("", "urn:schemas-microsoft-com:office:server:policy");
			XmlNode xmlNode = xmlDocument.SelectSingleNode("p:PolicyFeature", xmlNamespaceManager);
			if (xmlNode == null)
			{
				throw new XmlSchemaValidationException("Namespace required");
			}
			strID = xmlNode.Attributes["id"].Value;
		}
		catch
		{
			xmlTextReader.Close();
			xmlReader.Close();
			throw;
		}
		xmlTextReader.Close();
		xmlReader.Close();
	}

	/// <summary>Validates the resources used by this <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeature" />.</summary>
	public void ValidateResources()
	{
		foreach (PolicyResourceType resourceType in ResourceTypes)
		{
			if (!resourceType.IsRequired)
			{
				continue;
			}
			bool flag = false;
			foreach (PolicyResource resource in ResourceList)
			{
				if (resource.Type == resourceType.Id)
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				throw new InvalidOperationException("Required Policy Resources are not installed.");
			}
		}
	}

	/// <summary>Validates this <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeature" />.</summary>
	public void Validate()
	{
		if (Implementation == null)
		{
			throw new InvalidOperationException("IPolicyFeature interface not implemented.");
		}
		ValidateResources();
	}

	internal string ToXML()
	{
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(m_xmlDoc.NameTable);
		xmlNamespaceManager.AddNamespace("p", "urn:schemas-microsoft-com:office:server:policy");
		return m_xmlDoc.SelectSingleNode("p:PolicyFeature", xmlNamespaceManager).OuterXml;
	}

	/// <summary>Writes the changes made to the policy feature back to the SharePoint content database.</summary>
	public void Update()
	{
		Implementation.OnGlobalCustomDataChange(this);
		m_container.UpdateItem(Id, m_xmlDoc.OuterXml);
	}

	internal static IPolicyFeature GetPolicyFeatureImplementation(string featureId, out PolicyFeature feature)
	{
		PolicyFeatureCollection featureList = PolicyCatalog.FeatureList;
		feature = featureList[featureId];
		if (feature == null)
		{
			return null;
		}
		return feature.Implementation;
	}
}
