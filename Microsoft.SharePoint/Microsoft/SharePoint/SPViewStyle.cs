using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a style for a view. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPViewStyle
{
	private SPViewStyleCollection m_ViewStyles;

	private XmlNode m_node;

	private string m_strName;

	private int m_iID;

	private string m_strScript;

	private SPBaseType m_spBaseType;

	private bool m_bHasBaseType;

	private SPListTemplateType m_spBaseTemplateType;

	private bool m_bHasTemplateType;

	internal SPViewStyleCollection ViewStyles => m_ViewStyles;

	/// <summary>Gets the collection of view fields for the style. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewFieldCollection" /> object that represents the view fields.</returns>
	public SPViewFieldCollection ViewFields => new SPViewFieldCollection(this, m_node);

	/// <summary>Gets the name of the view style. </summary>
	/// <returns>A string that contains the name.</returns>
	public string Title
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

	/// <summary>Gets the ID for the view style. </summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public int ID
	{
		get
		{
			if (m_iID == 0)
			{
				m_iID = Convert.ToInt32(SPGlobal.GetNamedStringItem(m_node, "ID"));
			}
			return m_iID;
		}
	}

	/// <summary>Gets a section of script from the view style. </summary>
	/// <returns>A string that contains the script.</returns>
	public string Script
	{
		get
		{
			if (m_strScript == null)
			{
				XmlNodeList childNodes = m_node.ChildNodes;
				for (int i = 0; i < childNodes.Count; i++)
				{
					if (childNodes.Item(i).Name == "Script")
					{
						m_strScript = childNodes.Item(i).InnerXml;
					}
				}
			}
			return m_strScript;
		}
	}

	/// <summary>Gets the base list type on which the view style is based. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBaseType" /> value that specifies the base list type.</returns>
	public SPBaseType BaseType => m_spBaseType;

	/// <summary>Gets a Boolean value that indicates whether the style is based on one of the built-in base types for lists. </summary>
	/// <returns>true if the style is based on one of the built-in base types; otherwise, false.</returns>
	public bool HasBaseType => m_bHasBaseType;

	/// <summary>Gets the list definition type on which the view style is based. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that specifies the type.</returns>
	public SPListTemplateType BaseTemplate => m_spBaseTemplateType;

	/// <summary>Gets a Boolean value that indicates whether the style is based on one of the built-in list definition types. </summary>
	/// <returns>true if the style is based on one of the built-in list definition types; otherwise, false.</returns>
	public bool HasTemplateType => m_bHasTemplateType;

	internal SPViewStyle(SPViewStyleCollection viewstyles, int iIndex)
	{
		m_ViewStyles = viewstyles;
		m_node = m_ViewStyles.XmlDoc.DocumentElement.ChildNodes.Item(iIndex);
		string namedStringItem = SPGlobal.GetNamedStringItem(m_node, "BaseType");
		if (namedStringItem != null)
		{
			m_bHasBaseType = true;
			m_spBaseType = (SPBaseType)Convert.ToInt32(namedStringItem);
		}
		string namedStringItem2 = SPGlobal.GetNamedStringItem(m_node, "Type");
		if (namedStringItem2 != null)
		{
			m_bHasTemplateType = true;
			m_spBaseTemplateType = (SPListTemplateType)Convert.ToInt32(namedStringItem2);
		}
	}
}
