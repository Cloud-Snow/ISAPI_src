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

/// <summary>Specifies the list of metadata fields for the <see cref="T:Microsoft.SharePoint.SPContentType" /> object that is associated with the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
[ClientCallableType(ServerTypeId = "8F34CAB0-298C-42ED-BF09-46357C7E9B15", ClientLibraryTargets = ClientLibraryTargets.NonRESTful, CollectionChildItemType = typeof(SPField))]
public class SharedFieldCollection : IEnumerable<SPField>, IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private IEnumerator m_htEnumerator;

		object IEnumerator.Current => ((DictionaryEntry)m_htEnumerator.Current).Value;

		internal Enumerator(Hashtable ht)
		{
			m_htEnumerator = ht.GetEnumerator();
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

	private DateTime m_LastModified = DateTime.MinValue;

	private SPContentType m_ct;

	private Hashtable m_htFields;

	/// <summary>Gets the date and time that the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.SharedFieldCollection" /> object last changed.</summary>
	/// <returns> The date and time that the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.SharedFieldCollection" /> object last changed.</returns>
	public DateTime LastModified => m_LastModified;

	internal bool IsDirty => m_bDirty;

	/// <summary>Gets the number of shared fields in the collection.</summary>
	/// <returns>An integer that specifies number of shared fields in the collection.</returns>
	public int Count => m_htFields.Count;

	internal SharedFieldCollection(SPContentType ctDocSet)
	{
		m_htFields = new Hashtable();
		m_ct = ctDocSet;
		m_strXml = ctDocSet.XmlDocuments["http://schemas.microsoft.com/office/documentsets/sharedfields"];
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
		foreach (XmlNode childNode in documentElement.ChildNodes)
		{
			string value = childNode.Attributes["id"].Value;
			Guid id = new Guid(value);
			SPField sPField = null;
			try
			{
				sPField = m_ct.Fields[id];
			}
			catch (ArgumentException)
			{
				continue;
			}
			if (sPField != null)
			{
				Add(sPField);
			}
		}
	}

	internal void Save(bool bPushDown)
	{
		string strXml = "<sf:SharedFields xmlns:sf='http://schemas.microsoft.com/office/documentsets/sharedfields' />";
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
				SPField sPField = (SPField)enumerator.Current;
				XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, "SharedField", null);
				documentElement.AppendChild(xmlNode);
				XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("id");
				xmlNode.Attributes.Append(xmlAttribute2);
				xmlAttribute2.Value = sPField.Id.ToString();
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
		m_ct.XmlDocuments.Delete("http://schemas.microsoft.com/office/documentsets/sharedfields");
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
		workItemPayload = string.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}:{3}", "SF", text, m_ct.Id.ToString(), parentListId);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPWeb parentWeb = m_ct.ParentWeb;
			SPSite sPSite = new SPSite(parentWeb.Site.ID);
			ULS.SendTraceTag(1835429427u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet TemplateUpdate for {0}: add work item", m_ct.Name);
			sPSite.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), DocumentSetTemplateUpdateJobDefinition.DocumentSetTemplateUpdateWorkItemGuid, parentWeb.ID, parentListId, 1, fSetWebId: false, Guid.Empty, Guid.Empty, parentWeb.CurrentUser.ID, null, workItemPayload, Guid.Empty);
			sPSite.Close();
		});
	}

	/// <summary>Adds a metadata field to the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.SharedFieldCollection" /> object.</summary>
	/// <param name="fld">The field to be added.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Add(SPField fld)
	{
		if (fld == null)
		{
			throw new ArgumentNullException("fld");
		}
		if (!m_htFields.ContainsKey(fld.Id))
		{
			m_htFields.Add(fld.Id, fld);
			m_bDirty = true;
		}
	}

	/// <summary>Deletes the specified field from the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.SharedFieldCollection" /> list.</summary>
	/// <param name="fld">The field to be removed.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Remove(SPField fld)
	{
		if (fld == null)
		{
			throw new ArgumentNullException("fld");
		}
		if (m_htFields.ContainsKey(fld.Id))
		{
			m_htFields.Remove(fld.Id);
			m_bDirty = true;
		}
	}

	/// <summary>Returns an enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.SharedFieldCollection" /> instance.</summary>
	/// <returns>An enumerator that can be used to iterate through the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.SharedFieldCollection" /> instance.</returns>
	public IEnumerator GetEnumerator()
	{
		return new Enumerator(m_htFields);
	}

	IEnumerator<SPField> IEnumerable<SPField>.GetEnumerator()
	{
		return GetEnumerator() as IEnumerator<SPField>;
	}
}
