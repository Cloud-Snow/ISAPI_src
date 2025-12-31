using System;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of document templates.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPDocTemplateCollection : SPBaseCollection
{
	private SPWeb m_Web;

	private int m_iCount;

	private XmlDocument m_xdTemplates;

	internal override bool IsDirty => false;

	/// <summary>Gets the parent Web site of the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb Web => m_Web;

	internal XmlDocument XmlDoc => m_xdTemplates;

	/// <summary>Gets the number of document templates in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of templates.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_iCount;
		}
	}

	/// <summary>Gets the XML schema that defines the collection. </summary>
	/// <returns>A string that contains the XML schema.</returns>
	public string SchemaXml => m_xdTemplates.DocumentElement.OuterXml;

	/// <summary>Gets the document template object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPDocTemplateCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPDocTemplate" /> object that represents the document template.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public SPDocTemplate this[int iIndex]
	{
		get
		{
			if (iIndex < 0 || iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return new SPDocTemplate(this, iIndex);
		}
	}

	internal SPDocTemplateCollection(SPWeb web)
	{
		m_Web = web;
		InitTemplates();
	}

	private void InitTemplates()
	{
		SPStringCallback sPStringCallback = new SPStringCallback();
		m_Web.Request.GetSchemaXML(m_Web.Url, null, 5u, bOnlyViewAttributes: false, bExtendedFieldsProperties: false, bNeedInitAll: true, sPStringCallback);
		string stringResult = sPStringCallback.StringResult;
		m_xdTemplates = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(stringResult)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			m_xdTemplates.Load(xmlTextReader);
		}
		XmlElement documentElement = m_xdTemplates.DocumentElement;
		XmlNodeList childNodes = documentElement.ChildNodes;
		m_iCount = childNodes.Count;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		InitTemplates();
	}
}
