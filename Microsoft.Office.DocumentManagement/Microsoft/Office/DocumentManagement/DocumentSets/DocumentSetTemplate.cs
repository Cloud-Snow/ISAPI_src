using System;
using System.Globalization;
using System.IO;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents the template on which <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> objects are based.</summary>
[ClientCallableType(ServerTypeId = "1554AF8C-7213-418C-A4A8-B06E7603C68A", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
public class DocumentSetTemplate
{
	internal SPContentType m_ct;

	private SharedFieldCollection m_collectionSF;

	private AllowedContentTypeCollection m_collectionACT;

	private DefaultDocumentCollection m_collectionDD;

	private WelcomePageFieldCollection m_collectionWPF;

	private bool m_bWelcomePageViewChanged;

	/// <summary>Gets the identifier (ID) of the <see cref="T:Microsoft.SharePoint.SPContentType" /> that is associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetTemplate" /> object.</summary>
	/// <returns>The ID of the <see cref="T:Microsoft.SharePoint.SPContentType" /> that is associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetTemplate" /> object.</returns>
	public static SPContentTypeId Id => DlcContentTypeIds.DocumentSet;

	/// <summary>Gets the collection of metadata fields that are synchronized to all documents associated with document sets based on this template.</summary>
	/// <returns>The collection of metadata fields that are synchronized to all documents associated with document sets based on this template.</returns>
	[ClientCallableProperty(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public SharedFieldCollection SharedFields
	{
		get
		{
			if (m_collectionSF == null)
			{
				m_collectionSF = new SharedFieldCollection(m_ct);
			}
			return m_collectionSF;
		}
	}

	/// <summary>Sets which content types are permitted for use in document sets based on this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetTemplate" /> object.</summary>
	/// <returns>A collection that contains the allowed content types.</returns>
	[ClientCallableProperty(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public AllowedContentTypeCollection AllowedContentTypes
	{
		get
		{
			if (m_collectionACT == null)
			{
				m_collectionACT = new AllowedContentTypeCollection(this, m_ct);
			}
			return m_collectionACT;
		}
	}

	/// <summary>Gets a collection of the default documents to include in a new document set based on this template.</summary>
	/// <returns>
	/// A collection of the default documents to include in a new document set based on this template.</returns>
	[ClientCallableProperty(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public DefaultDocumentCollection DefaultDocuments
	{
		get
		{
			if (m_collectionDD == null)
			{
				m_collectionDD = new DefaultDocumentCollection(this, m_ct);
			}
			return m_collectionDD;
		}
	}

	/// <summary>Gets the list of metadata fields which are shown on the Welcome page for document sets based on this template.</summary>
	/// <returns>The list of metadata fields which are shown on the Welcome page for document sets based on this template.</returns>
	[ClientCallableProperty(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public WelcomePageFieldCollection WelcomePageFields
	{
		get
		{
			if (m_collectionWPF == null)
			{
				m_collectionWPF = new WelcomePageFieldCollection(m_ct);
			}
			return m_collectionWPF;
		}
	}

	public SPView WelcomePageView
	{
		get
		{
			if (m_ct.ParentList == null)
			{
				return null;
			}
			string text = m_ct.XmlDocuments["http://schemas.microsoft.com/office/documentsets/welcomepageview"];
			if (string.IsNullOrEmpty(text))
			{
				return null;
			}
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlElement documentElement = xmlDocument.DocumentElement;
			string text2 = ((documentElement.Attributes["ViewId"] != null) ? documentElement.Attributes["ViewId"].Value : null);
			if (string.IsNullOrEmpty(text2))
			{
				return null;
			}
			try
			{
				Guid guid = new Guid(text2);
				return m_ct.ParentList.Views[guid];
			}
			catch
			{
				return null;
			}
		}
		set
		{
			if (value != null)
			{
				string strXml = "<wpv:WelcomePageView xmlns:wpv='http://schemas.microsoft.com/office/documentsets/welcomepageview' />";
				XmlDocument xmlDocument = new XmlDocument();
				CommonUtility.LoadXmlString(xmlDocument, strXml);
				XmlElement documentElement = xmlDocument.DocumentElement;
				XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("ViewId");
				documentElement.Attributes.Append(xmlAttribute);
				xmlAttribute.Value = value.ID.ToString();
				m_ct.XmlDocuments.Delete("http://schemas.microsoft.com/office/documentsets/welcomepageview");
				m_ct.XmlDocuments.Add(xmlDocument);
				m_bWelcomePageViewChanged = true;
			}
		}
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static SPContentTypeId GetContentTypeId()
	{
		return DlcContentTypeIds.DocumentSet;
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetTemplate" /> object.</summary>
	/// <param name="ct">The document set content type for which to retrieve the template.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static DocumentSetTemplate GetDocumentSetTemplate(SPContentType ct)
	{
		return new DocumentSetTemplate(ct);
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static bool IsChildOfDocumentSetContentType(SPContentType ct)
	{
		bool result = false;
		if (ct != null)
		{
			result = ct.Id.IsChildOf(DlcContentTypeIds.DocumentSet);
		}
		return result;
	}

	private DocumentSetTemplate(SPContentType ct)
	{
		m_ct = ct;
	}

	internal static void UpdateSyndicatedCt(SPSite site, SPContentTypeId ctid, bool updateChildren)
	{
		SPWeb web = site.OpenWeb();
		string workItemPayload = null;
		Guid parentListId = Guid.Empty;
		string text = (updateChildren ? bool.TrueString : bool.FalseString);
		workItemPayload = string.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}:{3}", "ALL", text, ctid.ToString(), parentListId);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPSite sPSite = new SPSite(site.ID);
			ULS.SendTraceTag(1835429429u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet TemplateUpdate for {0}: add work item", ctid);
			sPSite.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), DocumentSetTemplateUpdateJobDefinition.DocumentSetTemplateUpdateWorkItemGuid, web.ID, parentListId, 1, fSetWebId: false, Guid.Empty, Guid.Empty, web.CurrentUser.ID, null, workItemPayload, Guid.Empty);
			sPSite.Close();
		});
	}

	internal void ProvisionLists()
	{
		if (m_ct.ParentList != null)
		{
			return;
		}
		ULS.SendTraceTag(1630694253u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSetTemplate ProvisionLists on Update for {0}: start", m_ct.Id.ToString());
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPWeb parentWeb = m_ct.ParentWeb;
				SPSite sPSite = new SPSite(parentWeb.Site.ID);
				ULS.SendTraceTag(1630694254u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSetTemplate ProvisionLists for {0} on {1}: add work item", m_ct.Id.ToString(), parentWeb.Url);
				sPSite.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), DocumentSetMetadataSyncJobDefinition.DocumentSetMetadataSyncWorkItemGuid, parentWeb.ID, parentWeb.ID, -1, fSetWebId: false, Guid.Empty, Guid.Empty, parentWeb.CurrentUser.ID, null, m_ct.Id.ToString(), Guid.Empty);
				sPSite.Close();
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1630694255u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSetTemplate ProvisionLists for {0} on {1} : throws exception: {2}. Stacktrace: {3}.", m_ct.Id.ToString(), m_ct.ParentWeb.Url, ex.Message, ex.StackTrace);
			throw;
		}
		ULS.SendTraceTag(1630694256u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSetTemplate ProvisionLists on Update for {0}: end", m_ct.Id.ToString());
	}

	/// <summary>Updates the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetTemplate" /> object.</summary>
	/// <param name="bPushDown">true to push updates down to the content types based on this template; otherwise, false.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Update(bool bPushDown)
	{
		bool flag = m_ct.ParentList == null;
		bool flag2 = false;
		if (AllowedContentTypes.IsDirty)
		{
			AllowedContentTypes.Save(bPushDown);
			flag2 = true;
		}
		if (SharedFields.IsDirty)
		{
			SharedFields.Save(bPushDown);
			flag2 = true;
		}
		if (DefaultDocuments.IsDirty)
		{
			DefaultDocuments.Save();
			flag2 = true;
		}
		if (WelcomePageFields.IsDirty)
		{
			WelcomePageFields.Save();
			flag2 = true;
		}
		if (flag2 | m_bWelcomePageViewChanged)
		{
			m_ct.Update(flag && bPushDown, throwOnSealedOrReadOnly: false);
			if (flag && bPushDown)
			{
				ProvisionLists();
			}
		}
		else if (flag && bPushDown)
		{
			m_ct.Update(updateChildren: true, throwOnSealedOrReadOnly: false);
		}
	}

	internal static string GetWelcomePageName(SPContentTypeId ctId)
	{
		string result = DocumentSetCommonConstants.WelcomePageNames[DlcContentTypeIds.DocumentSet];
		if (DocumentSetCommonConstants.WelcomePageNames.ContainsKey(ctId))
		{
			result = DocumentSetCommonConstants.WelcomePageNames[ctId];
		}
		else if (ctId.IsChildOf(DlcContentTypeIds.VideoSet))
		{
			result = DocumentSetCommonConstants.WelcomePageNames[DlcContentTypeIds.VideoSet];
		}
		return result;
	}
}
