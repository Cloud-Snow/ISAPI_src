using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> objects.</summary>
[ClientCallableType(ServerTypeId = "36D215C9-7F02-426F-9689-E08BEA511D74", ClientLibraryTargets = ClientLibraryTargets.NonRESTful, CollectionChildItemType = typeof(DefaultDocument))]
public class DefaultDocumentCollection : IEnumerable<DefaultDocument>, IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private IEnumerator m_htEnumerator;

		object IEnumerator.Current => ((KeyValuePair<int, DefaultDocument>)m_htEnumerator.Current).Value;

		internal Enumerator(SortedList<int, DefaultDocument> sl)
		{
			m_htEnumerator = sl.GetEnumerator();
		}

		bool IEnumerator.MoveNext()
		{
			return m_htEnumerator.MoveNext();
		}

		void IEnumerator.Reset()
		{
			m_htEnumerator.Reset();
		}
	}

	private string m_strXml = string.Empty;

	private bool m_bDirty;

	private SPContentType m_ct;

	private DocumentSetTemplate m_docsetT;

	private SortedList<int, DefaultDocument> m_slDefDocs;

	private DateTime m_LastModified = DateTime.MinValue;

	private bool m_AddSetName = true;

	private int iNextKey;

	/// <summary>Gets or sets a value that indicates whether or not custom XML-based documents identified in the associated content type definition should be added to the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> list.</summary>
	/// <returns>true to include the custom XML documents in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> list; otherwise, false.</returns>
	public bool AddSetName
	{
		get
		{
			return m_AddSetName;
		}
		set
		{
			m_AddSetName = value;
			m_bDirty = true;
		}
	}

	/// <summary>Gets the date and time that the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> object was last changed.</summary>
	/// <returns>The date and time that the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> object was last changed.</returns>
	public DateTime LastModified => m_LastModified;

	internal bool IsDirty => m_bDirty;

	/// <summary>The number of <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> objects represented in this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> list.</summary>
	/// <returns>An integer that specifies the number of <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> objects represented in this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> list.</returns>
	public int Count => m_slDefDocs.Count;

	internal DefaultDocumentCollection(DocumentSetTemplate docsetT, SPContentType ctDocSet)
	{
		m_slDefDocs = new SortedList<int, DefaultDocument>();
		m_ct = ctDocSet;
		m_docsetT = docsetT;
		m_strXml = ctDocSet.XmlDocuments["http://schemas.microsoft.com/office/documentsets/defaultdocuments"];
		FetchCollection();
	}

	private void FetchCollection()
	{
		if (string.IsNullOrEmpty(m_strXml))
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_strXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlElement documentElement = xmlDocument.DocumentElement;
		DateTime.TryParse(documentElement.Attributes["LastModified"].Value, CultureInfo.InvariantCulture, DateTimeStyles.None, out m_LastModified);
		if (!bool.TryParse(documentElement.Attributes["AddSetName"].Value, out m_AddSetName))
		{
			m_AddSetName = true;
		}
		foreach (XmlNode childNode in documentElement.ChildNodes)
		{
			string value = childNode.Attributes["idContentType"].Value;
			SPContentTypeId ctId = new SPContentTypeId(value);
			string value2 = childNode.Attributes["name"].Value;
			DefaultDocument value3 = new DefaultDocument(m_ct, value2, ctId);
			m_slDefDocs.Add(iNextKey++, value3);
		}
	}

	private bool FCanDefaultDocumentBeAdded(SPContentTypeId ctIdToBeAdded)
	{
		AllowedContentTypeCollection allowedContentTypes = m_docsetT.AllowedContentTypes;
		foreach (SPContentTypeId item in allowedContentTypes)
		{
			if (ctIdToBeAdded == item)
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Adds a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> object to this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> object.</summary>
	/// <returns>An instance of the new default document.</returns>
	/// <param name="name">The name of the document to be added.</param>
	/// <param name="ctId">A struct that uniquely identifies the content type of the document to be added.</param>
	/// <param name="content">An array that contains the document contents.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public DefaultDocument Add(string name, SPContentTypeId ctId, byte[] content)
	{
		DefaultDocument defaultDocument = new DefaultDocument(m_ct, name, ctId);
		name = defaultDocument.Name;
		if (!FCanDefaultDocumentBeAdded(ctId))
		{
			throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetTemplateException_CTNotOnTheAllowedList, CultureInfo.CurrentUICulture));
		}
		if (!m_slDefDocs.ContainsValue(defaultDocument))
		{
			SPFolder resourceFolder = m_ct.ResourceFolder;
			resourceFolder.Files.Add(name, content, overwrite: true);
			m_slDefDocs.Add(iNextKey++, defaultDocument);
			m_bDirty = true;
			return defaultDocument;
		}
		throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetTemplateException_DefaultDocumentWithTheSameName, CultureInfo.CurrentUICulture));
	}

	/// <summary>Changes the content type of the named default document to the specified content type.</summary>
	/// <returns>true if the operation succeeded; otherwise, false.</returns>
	/// <param name="name">The name of the default document to be altered.</param>
	/// <param name="contentTypeId">A struct that uniquely identifies the content type to apply to the named document.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool ChangeContentTypeForDocument(string name, SPContentTypeId contentTypeId)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		for (int i = 0; i < m_slDefDocs.Count; i++)
		{
			if (m_slDefDocs.Values[i].Name == name)
			{
				if (m_slDefDocs.Values[i].ContentTypeId == contentTypeId)
				{
					return false;
				}
				m_slDefDocs.Values[i].ContentTypeId = contentTypeId;
				m_bDirty = true;
				return true;
			}
		}
		throw new ArgumentOutOfRangeException("name");
	}

	/// <summary>Deletes a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> object from this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> object.</summary>
	/// <param name="name">The name of the document to be removed.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Remove(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		for (int i = 0; i < m_slDefDocs.Count; i++)
		{
			if (m_slDefDocs.Values[i].Name == name)
			{
				SPFolder resourceFolder = m_ct.ResourceFolder;
				try
				{
					SPFile sPFile = resourceFolder.Files[name];
					sPFile.Delete();
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(8914914u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.High, "DefaultDocumentCollection Remove can't find default document for a content type. Content type definition corrupted. Remove reference to file.");
				}
				catch (SPException ex2)
				{
					ULS.SendTraceTag(926366074u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DefaultDocumentCollection Remove {0} throws exception: {1}. Stacktrace: {2}.", name, ex2.Message, ex2.StackTrace);
					throw;
				}
				catch (Exception ex3)
				{
					ULS.ShipAssertTag(926376240u, ULSCat.msoulscat_DLC_DocumentSets, true, "DefaultDocumentCollection Remove {0} throws unexpected exception: {1}. Stacktrace: {2}.", name, ex3.Message, ex3.StackTrace);
					throw;
				}
				m_slDefDocs.RemoveAt(i);
				m_bDirty = true;
				break;
			}
		}
	}

	internal void Save()
	{
		string strXml = "<dd:DefaultDocuments xmlns:dd='http://schemas.microsoft.com/office/documentsets/defaultdocuments' />";
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, strXml);
		XmlElement documentElement = xmlDocument.DocumentElement;
		XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("LastModified");
		documentElement.Attributes.Append(xmlAttribute);
		m_LastModified = DateTime.UtcNow;
		xmlAttribute.Value = m_LastModified.ToString(CultureInfo.InvariantCulture);
		XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("AddSetName");
		documentElement.Attributes.Append(xmlAttribute2);
		xmlAttribute2.Value = AddSetName.ToString();
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				DefaultDocument defaultDocument = (DefaultDocument)enumerator.Current;
				XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, "DefaultDocument", null);
				documentElement.AppendChild(xmlNode);
				XmlAttribute xmlAttribute3 = xmlDocument.CreateAttribute("name");
				xmlNode.Attributes.Append(xmlAttribute3);
				xmlAttribute3.Value = defaultDocument.Path + defaultDocument.Name;
				XmlAttribute xmlAttribute4 = xmlDocument.CreateAttribute("idContentType");
				xmlNode.Attributes.Append(xmlAttribute4);
				xmlAttribute4.Value = defaultDocument.ContentTypeId.ToString();
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
		m_ct.XmlDocuments.Delete("http://schemas.microsoft.com/office/documentsets/defaultdocuments");
		m_ct.XmlDocuments.Add(xmlDocument);
	}

	/// <summary>Returns an enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> instance.</summary>
	/// <returns>An enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocumentCollection" /> instance.</returns>
	public IEnumerator GetEnumerator()
	{
		return new Enumerator(m_slDefDocs);
	}

	IEnumerator<DefaultDocument> IEnumerable<DefaultDocument>.GetEnumerator()
	{
		return GetEnumerator() as IEnumerator<DefaultDocument>;
	}
}
