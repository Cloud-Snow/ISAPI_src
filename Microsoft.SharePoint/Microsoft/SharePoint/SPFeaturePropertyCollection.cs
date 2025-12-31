using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPFeatureProperty" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPFeaturePropertyCollection : IEnumerable
{
	private bool m_fDirty;

	private Dictionary<string, SPFeatureProperty> m_dictProps;

	private SPFeature m_feat;

	/// <summary>Gets the number of Feature properties in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of Feature properties.</returns>
	public int Count => m_dictProps.Count;

	internal SPFeature Feature
	{
		get
		{
			return m_feat;
		}
		set
		{
			m_feat = value;
		}
	}

	/// <summary>Gets the Feature property object at the specified index in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFeatureProperty" /> object that represents the Feature property.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public object this[int index]
	{
		get
		{
			IEnumerator enumerator = GetEnumerator();
			for (int i = 0; i <= index; i++)
			{
				enumerator.MoveNext();
			}
			return enumerator.Current;
		}
	}

	/// <summary>Gets the Feature property object with the specified name from the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFeatureProperty" /> object that represents the Feature property.</returns>
	/// <param name="propertyName">A string that contains the name of the property.</param>
	public SPFeatureProperty this[string propertyName]
	{
		get
		{
			if (m_dictProps.ContainsKey(propertyName))
			{
				return m_dictProps[propertyName];
			}
			return null;
		}
	}

	/// <summary>Returns an enumerator that iterates through the Feature properties in the collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return m_dictProps.Values.GetEnumerator();
	}

	/// <summary>Updates the database with changes made to the collection of Feature properties.</summary>
	public void Update()
	{
		if (m_feat == null)
		{
			throw new InvalidOperationException(SPResource.GetString("CannotUpdateFeatureDefProps"));
		}
		if (m_fDirty)
		{
			m_feat.CommitProperties();
			m_fDirty = false;
		}
	}

	/// <summary>Deletes the collection of Feature properties.</summary>
	public void Delete()
	{
		throw new InvalidOperationException(SPResource.GetString("MethodNotSupported", "Delete"));
	}

	/// <summary>Adds the specified Feature property object to the collection.</summary>
	/// <param name="property">An <see cref="T:Microsoft.SharePoint.SPFeatureProperty" /> object that represents the Feature property.</param>
	public void Add(SPFeatureProperty property)
	{
		m_dictProps.Add(property.Name, property);
		m_fDirty = true;
	}

	/// <summary>Removes the Feature property with the specified name from the collection.</summary>
	/// <param name="name">A string that contains the name of the Feature property.</param>
	public void Remove(string name)
	{
		m_dictProps.Remove(name);
		m_fDirty = true;
	}

	internal void MarkDirty()
	{
		m_fDirty = true;
	}

	internal static string BuildPropertiesXmlFromCollection(SPFeaturePropertyCollection props)
	{
		string result = null;
		if (props != null && props.Count > 0)
		{
			result = "<Properties>";
			foreach (SPFeatureProperty prop in props)
			{
				result += "<Property ";
				result += "Key=\"";
				result += SPHttpUtility.HtmlEncode(prop.Name);
				result += "\" Value=\"";
				if (prop.Value != null)
				{
					result += SPHttpUtility.HtmlEncode(prop.Value);
				}
				result += "\" />";
			}
			result += "</Properties>";
		}
		return result;
	}

	internal SPFeaturePropertyCollection(SPFeature feat)
	{
		m_feat = feat;
		m_dictProps = new Dictionary<string, SPFeatureProperty>();
	}

	internal void BuildPropertyCollectionFromXml(string sProperties)
	{
		if (!string.IsNullOrEmpty(sProperties))
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(sProperties)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlNode documentElement = xmlDocument.DocumentElement;
			BuildPropertyCollectionFromXmlNode(documentElement);
		}
	}

	internal void BuildPropertyCollectionFromXmlNode(XmlNode xnProperties)
	{
		string xpath = "*[name()='Property']";
		XmlNodeList xmlNodeList = xnProperties.SelectNodes(xpath);
		foreach (XmlNode item in xmlNodeList)
		{
			XmlAttributeCollection attributes = item.Attributes;
			XmlAttribute xmlAttribute = attributes["Key"];
			XmlAttribute xmlAttribute2 = attributes["Value"];
			SPFeatureProperty property = new SPFeatureProperty(this, xmlAttribute.Value, xmlAttribute2?.Value);
			Add(property);
		}
	}

	internal static SPFeaturePropertyCollection DetermineActivationProperties(SPFeatureDefinition featdef, SPFeaturePropertyCollection propsCustom)
	{
		SPFeaturePropertyCollection sPFeaturePropertyCollection = new SPFeaturePropertyCollection(null);
		if (featdef.Properties != null)
		{
			foreach (SPFeatureProperty property in featdef.Properties)
			{
				sPFeaturePropertyCollection.Add(property);
			}
		}
		if (propsCustom != null)
		{
			foreach (SPFeatureProperty item in propsCustom)
			{
				SPFeatureProperty sPFeatureProperty2 = sPFeaturePropertyCollection[item.Name];
				if (sPFeatureProperty2 == null)
				{
					sPFeaturePropertyCollection.Add(item);
				}
				else
				{
					sPFeatureProperty2.Value = item.Value;
				}
			}
		}
		return sPFeaturePropertyCollection;
	}
}
