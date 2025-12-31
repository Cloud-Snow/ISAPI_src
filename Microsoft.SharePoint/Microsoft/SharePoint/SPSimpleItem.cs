using System;
using System.Collections;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Provides the methods to add, modify, or delete an <see cref="SPSimpleItem" /> object and the fields that are associated with that object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPSimpleItem : SPItem
{
	private object[] m_rgFieldValue;

	private string requestUniqueId;

	/// <summary>Gets or sets a collection item, based on a specified index value.</summary>
	/// <param name="index"></param>
	public override object this[int index]
	{
		get
		{
			return m_rgFieldValue[index];
		}
		set
		{
			if (value is string)
			{
				SPField sPField = Fields[index];
				if (sPField.Type == SPFieldType.User && SPUtility.StsBinaryCompareIndexOf((string)value, ";#") < 0)
				{
					m_rgFieldValue[index] = value;
				}
				else
				{
					m_rgFieldValue[index] = sPField.GetFieldValue((string)value);
				}
			}
			else
			{
				m_rgFieldValue[index] = value;
			}
		}
	}

	/// <summary>Returns an item from the <see cref="SPSimpleItem" /> collection, by using the string name of the associated field.</summary>
	/// <param name="fieldName">Name of the associated field.</param>
	public override object this[string fieldName]
	{
		get
		{
			int num = IndexOfFieldName(fieldName);
			if (num < 0)
			{
				return null;
			}
			return this[num];
		}
		set
		{
			int num = IndexOfFieldName(fieldName);
			if (num >= 0)
			{
				this[num] = value;
			}
		}
	}

	internal string RequestUniqueId
	{
		get
		{
			if (string.IsNullOrEmpty(requestUniqueId))
			{
				requestUniqueId = Guid.NewGuid().ToString();
			}
			return requestUniqueId;
		}
	}

	/// <summary>Gets the XML data that is associated with the specified item.</summary>
	public virtual string Xml
	{
		get
		{
			NameValuePair[] array = new NameValuePair[Fields.Count];
			for (int i = 0; i < Fields.Count; i++)
			{
				SPField sPField = Fields[i];
				array[i] = new NameValuePair();
				array[i].Name = sPField.InternalName;
				if (this[i] == null || sPField.FieldValueType.IsPrimitive || sPField.FieldValueType == typeof(string) || sPField.FieldValueType == typeof(DateTime))
				{
					array[i].Value = this[i];
				}
				else
				{
					array[i].Value = this[i].ToString();
				}
			}
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(NameValuePair[]));
			XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
			xmlWriterSettings.OmitXmlDeclaration = true;
			xmlWriterSettings.Indent = false;
			xmlWriterSettings.NewLineHandling = NewLineHandling.None;
			xmlWriterSettings.NewLineOnAttributes = false;
			StringBuilder stringBuilder = new StringBuilder(256);
			XmlWriter xmlWriter = XmlWriter.Create(stringBuilder, xmlWriterSettings);
			XmlSerializerNamespaces xmlSerializerNamespaces = new XmlSerializerNamespaces();
			xmlSerializerNamespaces.Add("", "");
			xmlSerializer.Serialize(xmlWriter, array, xmlSerializerNamespaces);
			xmlWriter.Close();
			return stringBuilder.ToString();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="SPFieldCollection" /> class and the XML data for the <see cref="SPSimpleItem" /> object.</summary>
	/// <param name="fieldCollection">The <see cref="SPFieldCollection" /> object that is associated with the <see cref="SPSimpleItem" /> object.</param>
	/// <param name="itemData">A pointer to XML data that is associated with the fields for the <see cref="SPSimpleItem" /> object.</param>
	public SPSimpleItem(SPFieldCollection fieldCollection, object[] itemData)
	{
		m_Fields = fieldCollection;
		m_rgFieldValue = itemData;
	}

	/// <summary>Initializes a new instance of the <see cref="SPFieldCollection" /> class that is associated with the <see cref="SPSimpleItem" /> object.</summary>
	/// <param name="fieldCollection">The <see cref="SPFieldCollection" /> object that is associated with the <see cref="SPSimpleItem" /> object.</param>
	/// <param name="xmlData">The XML data values that are associated with the <see cref="SPFieldCollection" /> fields for the specified <see cref="SPSimpleItem" /> object.</param>
	public SPSimpleItem(SPFieldCollection fieldCollection, string xmlData)
	{
		m_Fields = fieldCollection;
		m_rgFieldValue = new object[m_Fields.Count];
		DeserializeXmlData(xmlData);
	}

	/// <summary>Deletes the specified item, its field collection, and associated field data.</summary>
	public override void Delete()
	{
	}

	/// <summary>Updates the specified item, its field collection, and associated field data.</summary>
	public override void Update()
	{
	}

	/// <summary>Creates an indexed table for efficient lookup of the specified item.</summary>
	public Hashtable ToHashtable()
	{
		if (Fields == null)
		{
			return null;
		}
		int num = 0;
		Hashtable hashtable = new Hashtable();
		foreach (SPField field in Fields)
		{
			hashtable[field.InternalName] = this[num++];
		}
		return hashtable;
	}

	private void DeserializeXmlData(string xmlData)
	{
		if (xmlData == null)
		{
			return;
		}
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(NameValuePair[]));
		StringReader stringReader = new StringReader(xmlData);
		NameValuePair[] array = (NameValuePair[])xmlSerializer.Deserialize(stringReader);
		stringReader.Dispose();
		for (int i = 0; i < array.Length; i++)
		{
			string name = array[i].Name;
			object value = array[i].Value;
			int num = IndexOfFieldName(name);
			if (num >= 0)
			{
				SPField sPField = m_Fields[num];
				if (value == null || sPField.FieldValueType.IsPrimitive || sPField.FieldValueType == typeof(string) || sPField.FieldValueType == typeof(DateTime))
				{
					m_rgFieldValue[num] = value;
				}
				else
				{
					m_rgFieldValue[num] = sPField.GetFieldValue((string)value);
				}
			}
		}
	}

	private int IndexOfFieldName(string fieldName)
	{
		if (m_Fields == null)
		{
			return -1;
		}
		for (int i = 0; i < m_Fields.Count; i++)
		{
			if (m_Fields[i].InternalName == fieldName)
			{
				return i;
			}
		}
		for (int j = 0; j < m_Fields.Count; j++)
		{
			if (m_Fields[j].Title == fieldName)
			{
				return j;
			}
		}
		return -1;
	}
}
