namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents metadata that is associated with a specific major or minor version of the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object and the files contained in the set.
/// </summary>
public struct DocumentSetVersionItem
{
	private int m_InternalId;

	private string m_Title;

	private string m_VersionLabel;

	private string m_ItemUrl;

	private string m_LinkToDocumentUrl;

	private bool m_IsItemFound;

	/// <summary>Gets and sets the internal identifier (ID) of the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</summary>
	/// <returns>The internal ID of the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</returns>
	public int InternalId
	{
		get
		{
			return m_InternalId;
		}
		set
		{
			m_InternalId = value;
		}
	}

	/// <summary>Gets or sets the title of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object associated with the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</summary>
	/// <returns>The title of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object associated with the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</returns>
	public string Title
	{
		get
		{
			return m_Title;
		}
		set
		{
			m_Title = value;
		}
	}

	/// <summary>Gets or sets the version label associated with the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</summary>
	/// <returns>The version label associated with the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</returns>
	public string VersionLabel
	{
		get
		{
			return m_VersionLabel;
		}
		set
		{
			m_VersionLabel = value;
		}
	}

	/// <summary>Gets and sets the URL for the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</summary>
	/// <returns>The URL for the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object.</returns>
	public string ItemUrl
	{
		get
		{
			return m_ItemUrl;
		}
		set
		{
			m_ItemUrl = value;
		}
	}

	/// <summary>Gets and sets the URL that is used to link the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object to a document.</summary>
	/// <returns>The URL that is used to link the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object to a document.</returns>
	public string LinkToDocumentUrl
	{
		get
		{
			return m_LinkToDocumentUrl;
		}
		set
		{
			m_LinkToDocumentUrl = value;
		}
	}

	/// <summary>Gets and sets a value that indicates whether the current <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionItem" /> object is found.</summary>
	/// <returns>true if the item is found; otherwise, false.</returns>
	public bool IsItemFound
	{
		get
		{
			return m_IsItemFound;
		}
		set
		{
			m_IsItemFound = value;
		}
	}
}
