using System;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Describes a query performed across multiple lists, which may be located in multiple Web sites in the same Web site collection.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPSiteDataQuery
{
	private uint m_uiRowLimit = 2147483647u;

	private string m_strQuery = string.Empty;

	private string m_strWebs = string.Empty;

	private string m_strLists = string.Empty;

	private string m_strViewFields = string.Empty;

	private string m_strViewXml;

	private SPQueryThrottleOption m_queryThrottleMode;

	/// <summary>Gets or sets the inner XML that defines the query.</summary>
	/// <returns>A string that contains the inner XML that defines the query.</returns>
	public string Query
	{
		get
		{
			return m_strQuery;
		}
		set
		{
			m_strQuery = value;
			m_strViewXml = null;
		}
	}

	/// <summary>Gets or sets the inner XML that describes the view fields used in the query.</summary>
	/// <returns>A string containing the inner XML that specifies the view fields.</returns>
	public string ViewFields
	{
		get
		{
			return m_strViewFields;
		}
		set
		{
			m_strViewFields = value;
			m_strViewXml = null;
		}
	}

	/// <summary>Gets or sets the inner XML that specifies which Web sites to include in the query as specified by the <paramref name="Scope" /> attribute on the Webs tag in the query. By default, the query considers the current Web site, that is, the Web site from which the <see cref="M:Microsoft.SharePoint.SPWeb.GetSiteData(Microsoft.SharePoint.SPSiteDataQuery)" /> method was invoked.</summary>
	/// <returns>A string containing the inner XML that specifies the Web sites to include.</returns>
	public string Webs
	{
		get
		{
			return m_strWebs;
		}
		set
		{
			m_strWebs = value;
			m_strViewXml = null;
		}
	}

	/// <summary>Gets or sets the inner XML that specifies which lists to include in the query.</summary>
	/// <returns>An XML string that contains either an integer ID that specifies the list type, or GUIDs that specify the IDs of lists.</returns>
	public string Lists
	{
		get
		{
			return m_strLists;
		}
		set
		{
			m_strLists = value;
			m_strViewXml = null;
		}
	}

	/// <summary>Gets or sets a limit for the number of items in the query that are returned per page.</summary>
	/// <returns>A 32-bit unsigned integer that specifies a limit for the number of items returned.</returns>
	public uint RowLimit
	{
		get
		{
			return m_uiRowLimit;
		}
		set
		{
			m_uiRowLimit = value;
			m_strViewXml = null;
		}
	}

	public SPQueryThrottleOption QueryThrottleMode
	{
		get
		{
			return m_queryThrottleMode;
		}
		set
		{
			m_queryThrottleMode = value;
		}
	}

	internal string ViewXml
	{
		get
		{
			if (m_strViewXml == null)
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("<View>");
				stringBuilder.Append("<Query>");
				if (Query != null)
				{
					ValidateXmlProperty(Query, "Query", "Where", "OrderBy", null);
					stringBuilder.Append(Query);
				}
				stringBuilder.Append("</Query>");
				stringBuilder.Append("<ViewFields>");
				if (ViewFields != null)
				{
					ValidateXmlProperty(ViewFields, "ViewFields", "FieldRef", "ProjectProperty", "ListProperty");
					stringBuilder.Append(ViewFields);
				}
				stringBuilder.Append("</ViewFields>");
				if (m_uiRowLimit < int.MaxValue)
				{
					stringBuilder.Append("<RowLimit>");
					stringBuilder.Append(m_uiRowLimit);
					stringBuilder.Append("</RowLimit>");
				}
				stringBuilder.Append("</View>");
				m_strViewXml = stringBuilder.ToString();
			}
			return m_strViewXml;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSiteDataQuery" /> class.</summary>
	public SPSiteDataQuery()
	{
	}

	private static void ValidateXmlProperty(string strXml, string strPropertyName, string strTag, string strTag2, string strTag3)
	{
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		xmlReaderSettings.ConformanceLevel = ConformanceLevel.Fragment;
		XmlTextReader xmlTextReader = new XmlTextReader(strXml, XmlNodeType.Element, null);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		XmlReader xmlReader = XmlReader.Create(xmlTextReader, xmlReaderSettings);
		try
		{
			while (ReadRootXmlElement(xmlReader))
			{
				if (xmlReader.NodeType != XmlNodeType.Element || (strTag != null && xmlReader.Name != strTag && (strTag2 == null || xmlReader.Name != strTag2) && (strTag3 == null || xmlReader.Name != strTag3)))
				{
					ReportInvalidProperty(null, strPropertyName);
				}
			}
		}
		catch (XmlException ex)
		{
			ReportInvalidProperty(ex, strPropertyName);
		}
		finally
		{
			xmlReader.Close();
		}
	}

	private static bool ReadRootXmlElement(XmlReader xmlReader)
	{
		if (xmlReader.ReadState == ReadState.Interactive && !xmlReader.IsEmptyElement)
		{
			xmlReader.Skip();
			return xmlReader.ReadState == ReadState.Interactive;
		}
		return xmlReader.Read();
	}

	private static void ReportInvalidProperty(Exception ex, string strProperty)
	{
		string strMessage = SPResource.GetString("GenericInvalidPropertyValue", strProperty);
		throw new SPException(strMessage, ex);
	}
}
