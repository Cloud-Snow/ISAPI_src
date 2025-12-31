using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a document template used in a document library.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPDocTemplate
{
	private SPDocTemplateCollection m_DocTemplates;

	private XmlNode m_node;

	private string m_strName;

	private int m_iType;

	private bool m_bDefault;

	private string m_strDescription;

	internal SPDocTemplateCollection DocTemplates => m_DocTemplates;

	/// <summary>Gets the description of the document template.  </summary>
	/// <returns>A string that contains the description.</returns>
	public string Description
	{
		get
		{
			if (m_strDescription == null)
			{
				m_strDescription = SPGlobal.GetNamedStringItem(m_node, "Description");
			}
			return m_strDescription;
		}
	}

	/// <summary>Gets the name of the document template. </summary>
	/// <returns>A string that contains the name of the template.</returns>
	public string Name
	{
		get
		{
			if (m_strName == null)
			{
				m_strName = SPGlobal.GetNamedStringItem(m_node, "DisplayName");
			}
			return m_strName;
		}
	}

	/// <summary>Gets the type of the document template. </summary>
	/// <returns>A 32-bit integer that indicates the type of template.</returns>
	public int Type
	{
		get
		{
			if (m_iType == -1)
			{
				m_iType = Convert.ToInt32(SPGlobal.GetNamedStringItem(m_node, "Type"));
			}
			return m_iType;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the document template is the default template used when creating document libraries. </summary>
	/// <returns>true if the document template is the default template; otherwise, false.</returns>
	public bool DefaultTemplate
	{
		get
		{
			if (!m_bDefault)
			{
				m_bDefault = SPGlobal.GetNamedBoolItem(m_node, "Default");
			}
			return m_bDefault;
		}
	}

	/// <summary>Gets the XML schema that defines the document template. </summary>
	/// <returns>A string that contains the XML schema.</returns>
	public string SchemaXml => m_node.OuterXml;

	internal SPDocTemplate(SPDocTemplateCollection templates, int iIndex)
	{
		m_DocTemplates = templates;
		m_node = m_DocTemplates.XmlDoc.DocumentElement.ChildNodes.Item(iIndex);
		m_iType = -1;
	}
}
