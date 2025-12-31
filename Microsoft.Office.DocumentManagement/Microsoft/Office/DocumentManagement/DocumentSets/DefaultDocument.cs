using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents a document that will be provisioned automatically for every <see cref="T:Microsoft.Office.DocumentManagementDocumentSet" /> object that is based on the associated content type.</summary>
[ClientCallableType(ServerTypeId = "3857FB61-5135-4F22-91AE-F5DD7BF7A3A9", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
public class DefaultDocument
{
	private SPContentType m_ctDocSet;

	private string m_name;

	private SPContentTypeId m_contentTypeId;

	/// <summary>Gets the name of this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> object.</summary>
	/// <returns>The name of this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> object.</returns>
	[ClientCallableProperty(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string Name
	{
		get
		{
			int num = m_name.LastIndexOf('/');
			return m_name.Substring(num + 1);
		}
	}

	internal string Path
	{
		get
		{
			int num = m_name.LastIndexOf('/');
			return m_name.Substring(0, num + 1);
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DefaultDocument" /> object.</returns>
	[ClientCallableProperty(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public SPContentTypeId ContentTypeId
	{
		get
		{
			return m_contentTypeId;
		}
		set
		{
			m_contentTypeId = value;
		}
	}

	public SPFile File => ContentIterator.GetFileInFolder(m_ctDocSet.ResourceFolder, m_name);

	internal DefaultDocument(SPContentType ctDocSet, string name, SPContentTypeId ctId)
	{
		m_ctDocSet = ctDocSet;
		m_name = name;
		m_contentTypeId = ctId;
	}
}
