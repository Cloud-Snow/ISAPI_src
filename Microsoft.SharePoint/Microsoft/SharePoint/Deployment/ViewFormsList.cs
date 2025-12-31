using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;

namespace Microsoft.SharePoint.Deployment;

internal class ViewFormsList
{
	internal const string g_ViewFormsFile = "ViewFormsList.xml";

	private FileInfo m_ViewFormsFile;

	private Dictionary<Guid, WebPartType> m_ViewFormsList;

	public ViewFormsList(string tempLocation)
	{
		m_ViewFormsList = new Dictionary<Guid, WebPartType>();
		m_ViewFormsFile = new FileInfo(DataFileManager.SafePathCombine(tempLocation, "ViewFormsList.xml"));
	}

	public bool IsForms(Guid id)
	{
		if (m_ViewFormsList.ContainsKey(id))
		{
			return m_ViewFormsList[id] == WebPartType.Forms;
		}
		return false;
	}

	public bool IsViewOrForms(Guid id)
	{
		return m_ViewFormsList.ContainsKey(id);
	}

	public void AddViewOrForms(Guid id, WebPartType type)
	{
		if (type != WebPartType.File && !m_ViewFormsList.ContainsKey(id))
		{
			m_ViewFormsList.Add(id, type);
		}
	}

	public void Serialize()
	{
		FileStream fileStream = null;
		XmlTextWriter xmlTextWriter = null;
		if (m_ViewFormsList == null || m_ViewFormsList.Count == 0)
		{
			return;
		}
		if (!m_ViewFormsFile.Exists)
		{
			FileStream fileStream2 = m_ViewFormsFile.Create();
			fileStream2.Close();
		}
		try
		{
			fileStream = m_ViewFormsFile.Open(FileMode.Create, FileAccess.ReadWrite);
			xmlTextWriter = new XmlTextWriter(fileStream, Encoding.UTF8);
			xmlTextWriter.Formatting = Formatting.Indented;
			xmlTextWriter.Indentation = 4;
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("ViewFormsList", "urn:deployment-viewformlist-schema");
			IDictionaryEnumerator dictionaryEnumerator = m_ViewFormsList.GetEnumerator();
			while (dictionaryEnumerator.MoveNext())
			{
				xmlTextWriter.WriteStartElement("ViewForm");
				xmlTextWriter.WriteAttributeString("Id", dictionaryEnumerator.Key.ToString());
				xmlTextWriter.WriteAttributeString("Type", dictionaryEnumerator.Value.ToString());
				xmlTextWriter.WriteEndElement();
			}
		}
		finally
		{
			if (xmlTextWriter != null)
			{
				xmlTextWriter.WriteEndElement();
				xmlTextWriter.WriteEndDocument();
				xmlTextWriter.Close();
			}
			fileStream?.Close();
		}
	}

	public void Deserialize(bool useConstrainedXSDValidation)
	{
		if (!m_ViewFormsFile.Exists)
		{
			return;
		}
		FileStream fileStream = null;
		XmlReader xmlReader = null;
		try
		{
			fileStream = m_ViewFormsFile.OpenRead();
			xmlReader = SPImport.CreateXmlReader(fileStream, "urn:deployment-viewformlist-schema", "DeploymentViewFormsList.xsd", useConstrainedXSDValidation);
			while (xmlReader.Read())
			{
				if (xmlReader.IsStartElement("ViewForm"))
				{
					string attribute = xmlReader.GetAttribute("Id");
					string attribute2 = xmlReader.GetAttribute("Type");
					AddViewOrForms(new Guid(attribute), (WebPartType)Enum.Parse(typeof(WebPartType), attribute2));
				}
			}
		}
		finally
		{
			xmlReader?.Close();
			fileStream?.Close();
		}
	}
}
