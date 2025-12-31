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

/// <summary>Stores a list of the content types that can be included in an associated <see cref="T:Microsoft.Office.DocumentManagement.DocumentSet" /> object.</summary>
[ClientCallableType(ServerTypeId = "60664BB3-3D6D-49C5-9573-1D524EE82E34", ClientLibraryTargets = ClientLibraryTargets.NonRESTful, CollectionChildItemType = typeof(SPContentTypeId))]
public class AllowedContentTypeCollection : IEnumerable<SPContentTypeId>, IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private IEnumerator m_htEnumerator;

		object IEnumerator.Current => ((KeyValuePair<int, SPContentTypeId>)m_htEnumerator.Current).Value;

		internal Enumerator(SortedList<int, SPContentTypeId> sl)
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

	private bool m_bInited;

	private DateTime m_LastModified = DateTime.MinValue;

	private SPContentType m_ct;

	private DocumentSetTemplate m_docsetT;

	private SortedList<int, SPContentTypeId> m_slCTs;

	private int iNextKey;

	/// <summary>Gets the date and time that the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.AllowedContentTypeCollection" /> object was last changed.</summary>
	/// <returns>The date and time that the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.AllowedContentTypeCollection" /> object was last changed.</returns>
	public DateTime LastModified
	{
		get
		{
			if (!string.IsNullOrEmpty(m_strXml))
			{
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_strXml)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				XmlElement documentElement = xmlDocument.DocumentElement;
				DateTime.TryParse(documentElement.Attributes["LastModified"].Value, CultureInfo.InvariantCulture, DateTimeStyles.None, out m_LastModified);
			}
			return m_LastModified;
		}
	}

	internal bool IsDirty => m_bDirty;

	/// <summary>Gets the number of content types that can be used with an associated <see cref="T:Microsoft.Office.DocumentManagement.DocumentSet" /> object.</summary>
	/// <returns>An integer that specifies the number of content types that can be used with an associated <see cref="T:Microsoft.Office.DocumentManagement.DocumentSet" /> object.</returns>
	public int Count
	{
		get
		{
			if (!m_bInited)
			{
				FetchCollection();
			}
			return m_slCTs.Count;
		}
	}

	internal AllowedContentTypeCollection(DocumentSetTemplate docsetT, SPContentType ctDocSet)
	{
		m_slCTs = new SortedList<int, SPContentTypeId>();
		m_ct = ctDocSet;
		m_docsetT = docsetT;
		m_strXml = ctDocSet.XmlDocuments["http://schemas.microsoft.com/office/documentsets/allowedcontenttypes"];
	}

	private void FetchCollection()
	{
		if (!string.IsNullOrEmpty(m_strXml))
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_strXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlElement documentElement = xmlDocument.DocumentElement;
			DateTime.TryParse(documentElement.Attributes["LastModified"].Value, CultureInfo.InvariantCulture, DateTimeStyles.None, out m_LastModified);
			foreach (XmlNode childNode in documentElement.ChildNodes)
			{
				string value = childNode.Attributes["id"].Value;
				SPContentTypeId sPContentTypeId = new SPContentTypeId(value);
				bool flag = false;
				if (m_ct.ParentWeb.AvailableContentTypes[sPContentTypeId] != null)
				{
					flag = true;
				}
				if (!flag && m_ct.ParentList != null)
				{
					foreach (SPContentType contentType in m_ct.ParentList.ContentTypes)
					{
						if (contentType.Id == sPContentTypeId)
						{
							flag = true;
							break;
						}
					}
				}
				if (flag && !m_slCTs.ContainsValue(sPContentTypeId))
				{
					m_slCTs.Add(iNextKey++, sPContentTypeId);
				}
			}
		}
		m_bInited = true;
	}

	internal void Save(bool bPushDown)
	{
		string strXml = "<act:AllowedContentTypes xmlns:act='http://schemas.microsoft.com/office/documentsets/allowedcontenttypes' />";
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, strXml);
		XmlElement documentElement = xmlDocument.DocumentElement;
		XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("LastModified");
		documentElement.Attributes.Append(xmlAttribute);
		m_LastModified = DateTime.UtcNow;
		xmlAttribute.Value = m_LastModified.ToString(CultureInfo.InvariantCulture);
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				SPContentTypeId sPContentTypeId = (SPContentTypeId)enumerator.Current;
				XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, "AllowedContentType", null);
				documentElement.AppendChild(xmlNode);
				XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("id");
				xmlNode.Attributes.Append(xmlAttribute2);
				xmlAttribute2.Value = sPContentTypeId.ToString();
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
		m_ct.XmlDocuments.Delete("http://schemas.microsoft.com/office/documentsets/allowedcontenttypes");
		m_ct.XmlDocuments.Add(xmlDocument);
		string workItemPayload = null;
		Guid parentListId;
		if (m_ct.ParentList != null)
		{
			parentListId = m_ct.ParentList.ID;
		}
		else
		{
			parentListId = Guid.Empty;
		}
		string text = (bPushDown ? bool.TrueString : bool.FalseString);
		workItemPayload = string.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}:{3}", "CT", text, m_ct.Id.ToString(), parentListId);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPWeb parentWeb = m_ct.ParentWeb;
			SPSite sPSite = new SPSite(parentWeb.Site.ID);
			ULS.SendTraceTag(1835429428u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet TemplateUpdate for {0}: add work item", m_ct.Name);
			sPSite.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), DocumentSetTemplateUpdateJobDefinition.DocumentSetTemplateUpdateWorkItemGuid, parentWeb.ID, parentListId, 1, fSetWebId: false, Guid.Empty, Guid.Empty, parentWeb.CurrentUser.ID, null, workItemPayload, Guid.Empty);
			sPSite.Close();
		});
	}

	/// <summary>Adds a content type that can be used with an associated <see cref="T:Microsoft.Office.DocumentManagement.DocumentSet" /> object.</summary>
	/// <param name="ctId">A struct that uniquely identifies the content type to be added.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Add(SPContentTypeId ctId)
	{
		if (!m_bInited)
		{
			FetchCollection();
		}
		if (!m_slCTs.ContainsValue(ctId))
		{
			m_slCTs.Add(iNextKey++, ctId);
			m_bDirty = true;
		}
	}

	private bool FCanContentTypeBeRemoved(SPContentTypeId ctId)
	{
		DefaultDocumentCollection defaultDocuments = m_docsetT.DefaultDocuments;
		foreach (DefaultDocument item in defaultDocuments)
		{
			if (item.ContentTypeId == ctId)
			{
				return false;
			}
		}
		return true;
	}

	/// <summary>Deletes a content type that can be used with an associated <see cref="T:Microsoft.Office.DocumentManagement.DocumentSet" /> object.</summary>
	/// <param name="ctId">A struct that uniquely identifies the content type to be added.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Remove(SPContentTypeId ctId)
	{
		if (!m_bInited)
		{
			FetchCollection();
		}
		if (FCanContentTypeBeRemoved(ctId))
		{
			int num = m_slCTs.IndexOfValue(ctId);
			if (num >= 0)
			{
				m_slCTs.RemoveAt(num);
				m_bDirty = true;
			}
			return;
		}
		throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetTemplateException_DefaultDocumentWithTheCT, CultureInfo.CurrentUICulture));
	}

	/// <summary>Removes all content types from the collection.</summary>
	public void Clear()
	{
		if (!m_bInited)
		{
			FetchCollection();
		}
		m_slCTs.Clear();
		m_bDirty = true;
	}

	/// <summary>Returns an enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.AllowedContentTypeCollection" /> object.</summary>
	/// <returns>An enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.AllowedContentTypeCollection" /> instance.</returns>
	public IEnumerator GetEnumerator()
	{
		if (!m_bInited)
		{
			FetchCollection();
		}
		return new Enumerator(m_slCTs);
	}

	IEnumerator<SPContentTypeId> IEnumerable<SPContentTypeId>.GetEnumerator()
	{
		return GetEnumerator() as IEnumerator<SPContentTypeId>;
	}
}
